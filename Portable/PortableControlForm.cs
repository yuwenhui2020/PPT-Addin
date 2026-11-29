using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PPTAddinCommon;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版控制面板：托盘双击打开。iOS 风格分组卡片，宽度自适应。
    /// </summary>
    internal partial class PortableControlForm : Form
    {
        // 控制面板是便携版唯一主界面：托盘双击、托盘菜单等所有入口共用同一实例。
        private static PortableControlForm _instance;
        internal static PortableControlForm Instance
        {
            get { return _instance != null && !_instance.IsDisposed ? _instance : null; }
        }

        // Win32 前置辅助：先临时置顶再取消置顶，使窗口出现在其他窗口之前，
        // 但不会像 TopMost 那样一直压在最上层。
        private const uint SW_RESTORE = 9;
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOACTIVATE = 0x0010;
        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private static readonly IntPtr HWND_NOTOPMOST = new IntPtr(-2);

        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, uint nCmdShow);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd,
            IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint uFlags);

        private readonly MainForm _host;
        private readonly Label _status = new Label();
        private readonly IosCard _statusCard = new IosCard();
        private readonly IosCard _editCard = new IosCard();
        private readonly IosCard _extraCard = new IosCard();
        private readonly IosCard _hintCard = new IosCard();
        private readonly Dictionary<IosCard, Label> _titles = new Dictionary<IosCard, Label>();
        private readonly Label _hint;
        private readonly System.Windows.Forms.Timer _layoutTimer =
            new System.Windows.Forms.Timer { Interval = 40 };

        public PortableControlForm(MainForm host)
        {
            _host = host;
            _instance = this;
            AppIcon.ApplyTo(this);
            Text = AppL10n.T("PPTAddin 便携版 - 控制面板", "PPTAddin Portable - Control panel");
            Size = new Size(560, 640);
            MinimumSize = new Size(380, 420);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            ShowInTaskbar = false;
            BackColor = IosTheme.Background;
            Font = IosTheme.UiFont();
            AutoScroll = true;

            RegisterCard(_statusCard, AppL10n.T("运行状态", "Status"));
            RegisterCard(_editCard, AppL10n.T("网页占位符", "Web placeholders"));
            RegisterCard(_extraCard, AppL10n.T("工具与设置", "Tools & settings"));
            RegisterCard(_hintCard, AppL10n.T("说明", "Notes"));

            _status.AutoSize = false;
            _status.BackColor = Color.Transparent;
            _status.Font = IosTheme.UiFont(10F);
            _status.ForeColor = IosTheme.Text;
            _statusCard.Controls.Add(_status);

            AddEditButton(AppL10n.T("插入网页全文（HTML/CSS/JS）", "Insert full web page (HTML/CSS/JS)"),
                () => _host.AddWebViewCode(), true);
            AddEditButton(AppL10n.T("编辑网页代码（网址/HTML全文）", "Edit web code (URL / full HTML)"),
                () => _host.EditSelectedWebViewCode(), false);
            AddEditButton(AppL10n.T("添加网址占位符", "Add URL placeholder"),
                () => _host.PromptAddUrlPlaceholder(), false);

            AddExtrasButtons();
            AddButton(AppL10n.T("关闭（继续在托盘运行）", "Close (keep running in tray)"), 0, Close);

            _hint = new Label
            {
                Text = AppL10n.T(
                    "便携版不需要 VSTO 注册，直接读取当前放映页的 WebViewContainer_ 占位符。\n" +
                    "占位符标签格式与 VSTO 插件完全一致，同一份 PPT 可在两种模式下通用。\n" +
                    "若 VSTO 插件正在运行，便携版会自动暂停实时网页，避免双层生效。",
                    "The portable edition needs no VSTO registration. It reads WebViewContainer_ shapes " +
                    "from the current slide. Tag format is identical to the VSTO edition, so the same PPT works " +
                    "in both modes. When the VSTO add-in runs, portable overlays are suspended automatically."),
                AutoSize = false,
                BackColor = Color.Transparent,
                Font = IosTheme.UiFont(9F),
                ForeColor = IosTheme.Secondary
            };
            _hintCard.Controls.Add(_hint);

            // 拖动窗口边界时 Resize 高频触发，合并为一次延迟重排；
            // 文字测量与 SetBounds 只在定时器到期时执行，减少重绘次数。
            _layoutTimer.Tick += (s, e) =>
            {
                _layoutTimer.Stop();
                if (!IsDisposed) LayoutCards();
            };
            Resize += (s, e) =>
            {
                if (IsDisposed) return;
                _layoutTimer.Stop();
                _layoutTimer.Start();
            };
            LayoutCards();
            RefreshStatus();
        }

        /// <summary>
        /// 重复唤起时只恢复并前置既有主界面，不新建窗口；临时 TopMost 切换只影响这一次 stacking，
        /// 调用结束后窗口仍是普通层级，不会一直置顶。
        /// </summary>
        internal void ActivateMainWindow()
        {
            try
            {
                if (IsDisposed) return;
                if (!Visible) Show();
                if (WindowState == FormWindowState.Minimized) ShowWindow(Handle, SW_RESTORE);
                uint flags = SWP_NOSIZE | SWP_NOMOVE | SWP_NOACTIVATE;
                SetWindowPos(Handle, HWND_TOPMOST, 0, 0, 0, 0, flags);
                SetWindowPos(Handle, HWND_NOTOPMOST, 0, 0, 0, 0, flags);
                SetForegroundWindow(Handle);
                BringToFront();
                RefreshStatus();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 主界面前置失败: " + ex.Message); }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (ReferenceEquals(_instance, this)) _instance = null;
            try { _layoutTimer.Stop(); _layoutTimer.Dispose(); } catch { }
            base.OnFormClosed(e);
        }

        private void RegisterCard(IosCard card, string title)
        {
            var label = new Label
            {
                Text = title,
                AutoSize = false,
                BackColor = Color.Transparent,
                Font = IosTheme.UiFont(10F, FontStyle.Bold),
                ForeColor = IosTheme.Text,
                Height = 20
            };
            card.Controls.Add(label);
            _titles[card] = label;
            Controls.Add(card);
        }

        private void AddEditButton(string text, Action action, bool primary)
        {
            var button = new IosButton(primary) { Text = text };
            button.Click += (s, e) =>
            {
                try { action(); } catch (Exception ex) { PortableTrace.WriteLine("[便携版] 面板操作失败: " + ex.Message); }
            };
            _editCard.Controls.Add(button);
        }

        /// <summary>供 MainForm.Extras.cs 追加工具按钮；top 参数保留兼容，实际按卡片顺序自动排布。</summary>
        private void AddButton(string text, int top, Action action)
        {
            var button = new IosButton(false) { Text = text };
            button.Click += (s, e) =>
            {
                try { action(); } catch (Exception ex) { PortableTrace.WriteLine("[便携版] 面板操作失败: " + ex.Message); }
            };
            _extraCard.Controls.Add(button);
            if (IsHandleCreated) LayoutCards();
        }

        internal void AddExtraControl(Control control)
        {
            if (control == null) return;
            var check = control as CheckBox;
            if (check != null)
            {
                check.BackColor = Color.Transparent;
                check.Font = IosTheme.UiFont(9F);
                check.ForeColor = IosTheme.Text;
            }
            _extraCard.Controls.Add(control);
            if (IsHandleCreated) LayoutCards();
        }

        private void LayoutCards()
        {
            SuspendLayout();
            try
            {
                int cardW = Math.Max(240, ClientSize.Width - 28);
                int y = 12;
                var cards = new[] { _statusCard, _editCard, _extraCard, _hintCard };
                foreach (var card in cards)
                {
                    card.Location = new Point(14, y);
                    card.Width = cardW;

                    int innerW = Math.Max(80, cardW - card.Padding.Left - card.Padding.Right);
                    Label title;
                    _titles.TryGetValue(card, out title);
                    if (title != null) title.SetBounds(card.Padding.Left, card.Padding.Top, innerW, 20);
                    int cy = card.Padding.Top + 26;

                    foreach (Control child in card.Controls)
                    {
                        if (child == title) continue;
                        int h;
                        var button = child as IosButton;
                        var check = child as CheckBox;
                        if (button != null)
                            h = IosLayout.MeasureButtonHeight(button.Text, button.Font, innerW, 32);
                        else if (check != null)
                            h = IosLayout.MeasureLabelHeight(check.Text, check.Font, innerW, 20) + 4;
                        else
                            h = IosLayout.MeasureLabelHeight(child.Text, child.Font, innerW, 20);
                        child.SetBounds(card.Padding.Left, cy, innerW, h);
                        cy += h + 8;
                    }
                    card.Height = Math.Max(70, cy + card.Padding.Bottom - 8);
                    y = card.Bottom + 12;
                }
            }
            finally
            {
                // 所有 SetBounds 在挂起期间完成，最后一次性提交，减少拖动时的重绘次数。
                ResumeLayout(true);
            }
        }

        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            RefreshStatus();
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
                string next = AppL10n.T("状态：{0}\nWebView2：{1}", "Status: {0}\nWebView2: {1}", vsto, runtime);
                if (_status.Text != next) _status.Text = next;
                if (IsHandleCreated) LayoutCards();
            }
            catch { }
        }
    }
}
