using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    /// <summary>
    /// 网页占位符编辑器：同时编辑“网址”和“内置完整 HTML 源码”。
    /// 纯代码构建界面（无 Designer/resx），减少多语言与 DPI 下的资源绑定风险。
    /// </summary>
    internal class WebViewCodeEditorForm : Form
    {
        private readonly TextBox _txtUrl = new TextBox();
        private readonly RichTextBox _txtCode = new RichTextBox();
        private readonly CheckBox _chkUseHtml = new CheckBox();
        private readonly Button _btnTemplate = new Button();
        private readonly Button _btnOk = new Button();
        private readonly Button _btnCancel = new Button();
        private readonly Label _lblUrl = new Label();
        private readonly Label _lblCode = new Label();

        public string Url { get { return _txtUrl.Text.Trim(); } }
        public string Html { get { return _txtCode.Text; } }
        public bool UseHtml { get { return _chkUseHtml.Checked && !string.IsNullOrWhiteSpace(_txtCode.Text); } }

        public WebViewCodeEditorForm(string url, string html, bool useHtml, IntPtr hostHwnd)
        {
            Text = AddinL10n.T("编辑网页占位符", "Edit Web Placeholder");
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(560, 380);
            Size = new Size(880, 640);
            ShowInTaskbar = false;
            CenterOnMonitor(hostHwnd);

            _lblUrl.AutoSize = true;
            _lblUrl.Location = new Point(14, 14);
            Controls.Add(_lblUrl);

            _txtUrl.Location = new Point(14, 34);
            _txtUrl.Size = new Size(Width - 40, 23);
            _txtUrl.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Controls.Add(_txtUrl);

            _lblCode.AutoSize = true;
            _lblCode.Location = new Point(14, 68);
            Controls.Add(_lblCode);

            _txtCode.Location = new Point(14, 90);
            _txtCode.Size = new Size(Width - 40, Height - 210);
            _txtCode.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _txtCode.Multiline = true;
            _txtCode.WordWrap = false;
            _txtCode.HideSelection = false;
            _txtCode.ScrollBars = RichTextBoxScrollBars.Both;
            _txtCode.Font = new Font("Consolas", 10F);
            Controls.Add(_txtCode);

            _chkUseHtml.Location = new Point(14, Height - 106);
            _chkUseHtml.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _chkUseHtml.AutoSize = true;
            Controls.Add(_chkUseHtml);

            _btnTemplate.Location = new Point(14, Height - 74);
            _btnTemplate.Size = new Size(130, 30);
            _btnTemplate.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _btnTemplate.Click += BtnTemplate_Click;
            Controls.Add(_btnTemplate);

            _btnOk.Location = new Point(Width - 230, Height - 74);
            _btnOk.Size = new Size(100, 30);
            _btnOk.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _btnOk.DialogResult = DialogResult.OK;
            _btnOk.Click += BtnOk_Click;
            Controls.Add(_btnOk);

            _btnCancel.Location = new Point(Width - 118, Height - 74);
            _btnCancel.Size = new Size(100, 30);
            _btnCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _btnCancel.DialogResult = DialogResult.Cancel;
            Controls.Add(_btnCancel);

            CancelButton = _btnCancel;
            AcceptButton = _btnOk;

            ApplyLanguage();
            _txtUrl.Text = url ?? string.Empty;
            _txtCode.Text = html ?? string.Empty;
            _chkUseHtml.Checked = useHtml || !string.IsNullOrWhiteSpace(html);
        }

        private void ApplyLanguage()
        {
            _lblUrl.Text = AddinL10n.T("网址（未启用内置 HTML 时使用，或作为代码中的相对资源基准）：",
                "URL (used when inline HTML is off, or as the base for relative resources):");
            _lblCode.Text = AddinL10n.T("完整网页代码（HTML/CSS/JS 全文，直接内置到本占位符并随 PPT 保存）：",
                "Full web page source (HTML/CSS/JS, embedded in this placeholder and saved with the PPT):");
            _chkUseHtml.Text = AddinL10n.T("优先显示内置网页代码（清空此项则回退到网址）",
                "Render embedded HTML first (clear to fall back to URL)");
            _btnTemplate.Text = AddinL10n.T("插入模板", "Insert template");
            _btnOk.Text = AddinL10n.T("保存", "Save");
            _btnCancel.Text = AddinL10n.T("取消", "Cancel");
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
            if (UseHtml && string.IsNullOrWhiteSpace(_txtCode.Text))
            {
                MessageBox.Show(AddinL10n.T("已勾选“优先显示内置网页代码”，但没有填写代码。",
                    "Inline HTML is enabled but no code was entered."),
                    AddinL10n.T("提示", "Notice"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                DialogResult = DialogResult.None;
                return;
            }
            if (!UseHtml && string.IsNullOrWhiteSpace(_txtUrl.Text))
            {
                MessageBox.Show(AddinL10n.T("请填写网址，或勾选并填写内置网页代码。",
                    "Enter a URL, or enable and enter inline HTML code."),
                    AddinL10n.T("提示", "Notice"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
