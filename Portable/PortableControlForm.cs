using System;
using System.Drawing;
using System.Windows.Forms;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版控制面板：托盘双击打开。提供与 VSTO 任务窗格同等的编辑入口，
    /// 后续步骤会在此面板追加 Web 控制台开关与开机自启动开关。
    /// </summary>
    internal partial class PortableControlForm : Form
    {
        private readonly MainForm _host;
        private readonly Label _status = new Label();

        public PortableControlForm(MainForm host)
        {
            _host = host;
            Text = AppL10n.T("PPTAddin 便携版 - 控制面板", "PPTAddin Portable - Control panel");
            Size = new Size(520, 400);
            MinimumSize = Size;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowInTaskbar = false;

            _status.Left = 18; _status.Top = 16; _status.Width = 470; _status.Height = 54;
            _status.Text = AppL10n.T("状态：正在检测 PowerPoint / WPS...", "Status: detecting PowerPoint / WPS...");
            Controls.Add(_status);

            AddButton(AppL10n.T("新建内置HTML占位符", "Insert inline HTML placeholder"), 72,
                () => _host.AddWebViewCode());
            AddButton(AppL10n.T("编辑网页代码（网址/HTML全文）", "Edit web code (URL / full HTML)"), 112,
                () => _host.EditSelectedWebViewCode());
            AddButton(AppL10n.T("添加网址占位符", "Add URL placeholder"), 152,
                () => _host.PromptAddUrlPlaceholder());
            AddButton(AppL10n.T("关闭（继续在托盘运行）", "Close (keep running in tray)"), 332,
                Close);
            AddExtrasButtons();

            var hint = new Label
            {
                Left = 18, Top = 252, Width = 470, Height = 96,
                Text = AppL10n.T(
                    "说明：便携版不需要 VSTO 注册，直接读取当前放映页的 WebViewContainer_ 占位符。\n" +
                    "占位符标签格式与 VSTO 插件完全一致，同一份 PPT 可在两种模式下通用。\n" +
                    "若 VSTO 插件正在运行，便携版会自动暂停实时网页，避免双层生效。",
                    "Notes: the portable edition needs no VSTO registration. It reads WebViewContainer_ shapes " +
                    "from the current slide. Tag format is identical to the VSTO edition, so the same PPT works " +
                    "in both modes. When the VSTO add-in runs, portable overlays are suspended automatically.")
            };
            Controls.Add(hint);
            RefreshStatus();
        }

        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            RefreshStatus();
        }

        private void AddButton(string text, int top, Action action)
        {
            var button = new Button
            {
                Text = text,
                Left = 18,
                Top = top,
                Width = 470,
                Height = 32,
                UseVisualStyleBackColor = true
            };
            button.Click += (s, e) =>
            {
                try { action(); } catch (Exception ex) { PortableTrace.WriteLine("[便携版] 面板操作失败: " + ex.Message); }
            };
            Controls.Add(button);
        }

        public void RefreshStatus()
        {
            try
            {
                string vsto = VstoSignal.IsVstoRunning()
                    ? AppL10n.T("VSTO 插件运行中（便携版已暂停）", "VSTO add-in running (portable paused)")
                    : AppL10n.T("VSTO 插件未运行", "VSTO add-in not running");
                string runtime = WebView2RuntimeSettings
                    .Describe(AppL10n.CurrentLanguage == "zh")
                    .Replace("\r", " ").Replace("\n", " ");
                _status.Text = AppL10n.T("状态：{0}\nWebView2：{1}", "Status: {0}\nWebView2: {1}", vsto, runtime);
            }
            catch { }
        }
    }
}
