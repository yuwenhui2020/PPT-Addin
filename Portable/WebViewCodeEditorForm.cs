using System;
using System.Drawing;
using System.Windows.Forms;
using PPTAddinCommon;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版网页占位符编辑器。与 VSTO 版一致：代码非空即优先显示内置网页，
    /// 清空代码回退网址；该开关固定启用且不再展示。
    /// </summary>
    internal class WebViewCodeEditorForm : Form
    {
        private readonly TextBox _txtUrl = new TextBox();
        private readonly RichTextBox _txtCode = new RichTextBox();
        private readonly CheckBox _chkUseHtml = new CheckBox();
        private readonly IosButton _btnTemplate = new IosButton(false);
        private readonly IosButton _btnOk = new IosButton(true);
        private readonly IosButton _btnCancel = new IosButton(false);
        private readonly Label _lblUrl = new Label();
        private readonly Label _lblCode = new Label();
        private readonly IosCard _top = new IosCard();
        private readonly IosCard _bottom = new IosCard();

        public string Url { get { return _txtUrl.Text.Trim(); } }
        public string Html { get { return _txtCode.Text; } }
        public bool UseHtml { get { return !string.IsNullOrWhiteSpace(_txtCode.Text); } }

        public WebViewCodeEditorForm(string url, string html, bool useHtml, IntPtr hostHwnd)
        {
            AppIcon.ApplyTo(this);
            Text = AppL10n.T("编辑网页占位符", "Edit Web Placeholder");
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(680, 480);
            Size = new Size(960, 680);
            ShowInTaskbar = false;
            BackColor = IosTheme.Background;
            Font = IosTheme.UiFont();
            CenterOnMonitor(hostHwnd);

            ApplyLanguage();

            // 先 Fill、再 Bottom、最后 Top，防止顶部面板覆盖代码框首行。
            _txtCode.Multiline = true;
            _txtCode.WordWrap = false;
            _txtCode.HideSelection = false;
            _txtCode.ScrollBars = RichTextBoxScrollBars.Both;
            _txtCode.Font = new Font("Consolas", 10F);
            _txtCode.BorderStyle = BorderStyle.None;
            _txtCode.BackColor = Color.White;
            _txtCode.Dock = DockStyle.Fill;
            Controls.Add(_txtCode);

            _bottom.Dock = DockStyle.Bottom;
            _bottom.Height = 74;
            _bottom.Padding = new Padding(14, 10, 14, 12);
            Controls.Add(_bottom);

            _top.Dock = DockStyle.Top;
            _top.Padding = new Padding(14, 10, 14, 10);
            Controls.Add(_top);

            _lblUrl.AutoSize = false;
            _lblUrl.BackColor = Color.Transparent;
            _lblUrl.ForeColor = IosTheme.Secondary;
            _lblUrl.Font = IosTheme.UiFont(9F);
            _top.Controls.Add(_lblUrl);

            _txtUrl.BorderStyle = BorderStyle.FixedSingle;
            _txtUrl.BackColor = Color.White;
            _txtUrl.Font = IosTheme.UiFont(10F);
            _top.Controls.Add(_txtUrl);

            _lblCode.AutoSize = false;
            _lblCode.BackColor = Color.Transparent;
            _lblCode.ForeColor = IosTheme.Text;
            _lblCode.Font = IosTheme.UiFont(9F, FontStyle.Bold);
            _top.Controls.Add(_lblCode);

            _btnTemplate.Click += BtnTemplate_Click;
            _btnOk.DialogResult = DialogResult.OK;
            _btnOk.Click += BtnOk_Click;
            _btnCancel.DialogResult = DialogResult.Cancel;
            _bottom.Controls.Add(_btnTemplate);
            _bottom.Controls.Add(_btnCancel);
            _bottom.Controls.Add(_btnOk);
            CancelButton = _btnCancel;
            AcceptButton = _btnOk;

            LayoutControls();

            _txtUrl.Text = url ?? string.Empty;
            _txtCode.Text = html ?? string.Empty;
            try { _txtCode.SelectionStart = 0; _txtCode.ScrollToCaret(); } catch { }
            _chkUseHtml.Checked = true;
            _chkUseHtml.Visible = false;
        }

        private void LayoutControls()
        {
            int innerW = Math.Max(120, _top.ClientSize.Width - _top.Padding.Left - _top.Padding.Right);
            int x = _top.Padding.Left;
            int y = _top.Padding.Top;

            int urlH = IosLayout.MeasureLabelHeight(_lblUrl.Text, _lblUrl.Font, innerW, 18);
            _lblUrl.SetBounds(x, y, innerW, urlH);
            y += urlH + 4;
            _txtUrl.SetBounds(x, y, innerW, 24);
            y += 34;
            int codeH = IosLayout.MeasureLabelHeight(_lblCode.Text, _lblCode.Font, innerW, 20);
            _lblCode.SetBounds(x, y, innerW, codeH);
            _top.Height = y + codeH + _top.Padding.Bottom;

            int right = _bottom.ClientSize.Width - _bottom.Padding.Right;
            int by = _bottom.Padding.Top;
            _btnTemplate.SetBounds(_bottom.Padding.Left, by, 140, 30);
            _btnCancel.SetBounds(right - 100, by, 100, 30);
            _btnOk.SetBounds(right - 208, by, 100, 30);
            _bottom.Height = by + 30 + _bottom.Padding.Bottom;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_top != null && _top.IsHandleCreated) LayoutControls();
        }

        private void ApplyLanguage()
        {
            _lblUrl.Text = AppL10n.T("网址（代码为空时直接显示；非空时作为相对资源基准）：",
                "URL (shown when code is empty; otherwise used as the base for relative resources):");
            _lblCode.Text = AppL10n.T("完整网页代码（HTML/CSS/JS 全文，直接内置到占位符并随 PPT 保存）：",
                "Full web page source (HTML/CSS/JS, embedded in the placeholder and saved with the PPT):");
            _btnTemplate.Text = AppL10n.T("插入模板", "Insert template");
            _btnOk.Text = AppL10n.T("保存", "Save");
            _btnCancel.Text = AppL10n.T("取消", "Cancel");
        }

        private void BtnTemplate_Click(object sender, EventArgs e)
        {
            const string template = "<!DOCTYPE html>\n" +
                                    "<html>\n<head>\n<meta charset=\"utf-8\">\n" +
                                    "<title>网页占位符</title>\n" +
                                    "<style>body{font-family:sans-serif;margin:24px}</style>\n" +
                                    "</head>\n<body>\n<h1>Hello WebView</h1>\n" +
                                    "<p>在这里编写完整的 HTML / CSS / JavaScript。</p>\n" +
                                    "</body>\n</html>";
            if (string.IsNullOrWhiteSpace(_txtCode.Text)) _txtCode.Text = template;
            else _txtCode.AppendText(Environment.NewLine + template);
            _chkUseHtml.Checked = true;
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_txtCode.Text) && string.IsNullOrWhiteSpace(_txtUrl.Text))
            {
                MessageBox.Show(this, AppL10n.T("请填写网址，或填写内置网页代码。",
                        "Enter a URL or embedded HTML code."),
                    AppL10n.T("提示", "Notice"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                DialogResult = DialogResult.None;
            }
        }

        /// <summary>把编辑窗口居中到 PowerPoint 活动窗口所在显示器，兼容多 DPI/多屏。</summary>
        private void CenterOnMonitor(IntPtr hostHwnd)
        {
            Screen target = null;
            if (hostHwnd != IntPtr.Zero)
            {
                try { target = Screen.FromHandle(hostHwnd); }
                catch { target = null; }
            }
            if (target == null) target = Screen.PrimaryScreen;
            var area = target.WorkingArea;
            int x = area.Left + Math.Max(0, (area.Width - Width) / 2);
            int y = area.Top + Math.Max(0, (area.Height - Height) / 2);
            if (Width < area.Width) x = Math.Min(x, area.Right - Width);
            if (Height < area.Height) y = Math.Min(y, area.Bottom - Height);
            Location = new Point(x, y);
        }
    }
}
