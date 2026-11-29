using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版附加能力：Web 控制台控制广播 + 开机自启动（哨兵文件方案）。
    /// 控制广播把翻页/点击/起停放映同时投递到放映大屏与演讲者视图上的全部覆盖层，
    /// 与 VSTO 版 BroadcastControlToOverlays 行为一致。
    /// </summary>
    public partial class MainForm
    {
        private ToolStripMenuItem _autostartItem;
        private ToolStripMenuItem _webView2Item;

        private void AddExtrasMenuItems(ContextMenuStrip menu)
        {
            menu.Items.Add(AppL10n.T("开启/关闭 Web 控制台", "Toggle Web console"), null,
                (s, e) => ToggleWebConsole());

            _webView2Item = new ToolStripMenuItem("WebView2 ...", null,
                (s, e) => OpenWebView2Config());
            menu.Items.Add(_webView2Item);
            UpdateWebView2Status();
            _autostartItem = new ToolStripMenuItem(AppL10n.T("开机自启动", "Start with Windows"))
            {
                CheckOnClick = true,
                Checked = PortableAutoStart.IsEnabled()
            };
            _autostartItem.CheckedChanged += (s, e) =>
            {
                try
                {
                    if (_autostartItem.Checked) PortableAutoStart.Enable();
                    else PortableAutoStart.Disable();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(AppL10n.T("设置开机自启动失败：", "Failed to configure autostart: ") + ex.Message,
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                // Disable() 不删注册表，仅写哨兵，因此状态必须按哨兵重新计算。
                _autostartItem.Checked = PortableAutoStart.IsEnabled();
            };
            menu.Items.Add(_autostartItem);
        }

        /// <summary>订阅运行时结果通知：放映一次后托盘菜单立即反映生效/回退。</summary>
        internal void HookWebView2Reports()
        {
            WebView2RuntimeSettings.ReportChanged += () => UpdateWebView2Status();
            UpdateWebView2Status();
        }

        public void UpdateWebView2Status()
        {
            try
            {
                string text = WebView2RuntimeSettings
                    .Describe(AppL10n.CurrentLanguage == "zh")
                    .Replace("\r", " ").Replace("\n", " ");
                Action apply = () =>
                {
                    if (_webView2Item != null && !_webView2Item.IsDisposed)
                        _webView2Item.Text = text;
                };
                if (IsHandleCreated && InvokeRequired) BeginInvoke(apply);
                else apply();
            }
            catch { }
        }

        /// <summary>打开同目录配置文件（不存在时先写模板）；改动仅在重启便携版后生效。</summary>
        public void OpenWebView2Config()
        {
            try
            {
                WebView2RuntimeSettings.EnsureConfigFile();
                Process.Start(new ProcessStartInfo("notepad.exe", WebView2RuntimeSettings.ConfigPath)
                {
                    UseShellExecute = true
                });
                MessageBox.Show(this, AppL10n.T(
                    "已打开配置文件。保存后请退出并重新启动便携版；下次放映时托盘菜单会显示生效或回退结果。\n",
                    "Config file opened. Restart the portable edition after saving; the tray menu will show the result after the next show.\n")
                    + WebView2RuntimeSettings.ConfigPath,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[WebView2配置] 打开失败: " + ex.Message);
                MessageBox.Show(this,
                    AppL10n.T("打开配置文件失败：", "Failed to open config: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void ToggleWebConsole()
        {
            try
            {
                WebControl.ToggleWebConsole();
                if (WebControl.IsConsoleEnabled())
                {
                    string url = WebControl.GetConsoleUrl();
                    PortableTrace.WriteLine("[控制台] 已启用: " + url);
                    MessageBox.Show(AppL10n.T("Web 控制台已启用：\n{0}", "Web console enabled:\n{0}", url),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else PortableTrace.WriteLine("[控制台] 已关闭");
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[控制台] 切换失败: " + ex.Message);
                MessageBox.Show(AppL10n.T("Web 控制台切换失败：", "Failed to toggle web console: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BroadcastControlToOverlays(string command, int screenX, int screenY)
        {
            if (string.IsNullOrEmpty(command)) return;
            foreach (var dict in new[] { _audienceOverlays, _presenterOverlays })
            {
                foreach (var form in dict.Values)
                {
                    try
                    {
                        if (form == null || form.IsDisposed) continue;
                        Action send = () => form.PostControlEvent(command, screenX, screenY);
                        if (form.InvokeRequired) form.BeginInvoke(send);
                        else send();
                    }
                    catch (Exception ex) { PortableTrace.WriteLine("[控制同步] 投递失败: " + ex.Message); }
                }
            }
        }
    }

    internal partial class PortableControlForm
    {
        private void AddExtrasButtons()
        {
            AddButton(AppL10n.T("开启/关闭 Web 控制台", "Toggle Web console"), 192,
                () => _host.ToggleWebConsole());

            var auto = new CheckBox
            {
                Text = AppL10n.T("开机自启动（取消时生成“删除我恢复自启动”哨兵文件，不改动注册表）",
                    "Start with Windows (disabling creates the '删除我恢复自启动' sentinel, registry untouched)"),
                Left = 18, Top = 232, Width = 470, Height = 18,
                Checked = PortableAutoStart.IsEnabled(),
                UseVisualStyleBackColor = true
            };
            auto.CheckedChanged += (s, e) =>
            {
                try
                {
                    if (auto.Checked) PortableAutoStart.Enable();
                    else PortableAutoStart.Disable();
                }
                catch (Exception ex) { PortableTrace.WriteLine("[自启动] 面板设置失败: " + ex.Message); }
                auto.Checked = PortableAutoStart.IsEnabled();
            };
            AddExtraControl(auto);
        }
    }
}
