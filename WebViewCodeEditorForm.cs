using System;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    /// <summary>
    /// 网页占位符编辑器：同时编辑“网址”和“内置完整 HTML 源码”。
    /// 纯代码构建界面（无 Designer/resx），减少多语言与 DPI 下的资源绑定风险。
    /// 内置 HTML 可引用 CDN 脚本或 PPT 同目录的本地资源（http://pptaddin.local/...）。
    /// </summary>
    internal class WebViewCodeEditorForm : Form
    {
        private readonly TextBox _txtUrl = new TextBox();
        private readonly RichTextBox _txtCode = new RichTextBox();
        private readonly CheckBox _chkUseHtml = new CheckBox();
        private readonly Button _btnTemplate = new Button();
        private readonly Button _btnCdn = new Button();
        private readonly Button _btnLocalResource = new Button();
        private readonly Button _btnLoadFile = new Button();
        private readonly Button _btnOk = new Button();
        private readonly Button _btnCancel = new Button();
        private readonly Label _lblUrl = new Label();
        private readonly Label _lblCode = new Label();
        private readonly Label _lblHint = new Label();

        public string Url { get { return _txtUrl.Text.Trim(); } }
        public string Html { get { return _txtCode.Text; } }
        public bool UseHtml { get { return _chkUseHtml.Checked && !string.IsNullOrWhiteSpace(_txtCode.Text); } }

        public WebViewCodeEditorForm(string url, string html, bool useHtml, IntPtr hostHwnd)
        {
            Text = AddinL10n.T("编辑网页占位符", "Edit Web Placeholder");
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(680, 480);
            Size = new Size(960, 680);
            ShowInTaskbar = false;
            CenterOnMonitor(hostHwnd);

            var top = new Panel { Dock = DockStyle.Top, Height = 104 };
            Controls.Add(top);

            _lblUrl.AutoSize = true;
            _lblUrl.Location = new Point(14, 8);
            top.Controls.Add(_lblUrl);

            _txtUrl.Location = new Point(14, 28);
            _txtUrl.Size = new Size(top.Width - 40, 23);
            _txtUrl.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            top.Controls.Add(_txtUrl);

            _lblCode.AutoSize = true;
            _lblCode.Location = new Point(14, 62);
            top.Controls.Add(_lblCode);

            _txtCode.Dock = DockStyle.Fill;
            _txtCode.Multiline = true;
            _txtCode.WordWrap = false;
            _txtCode.HideSelection = false;
            _txtCode.ScrollBars = RichTextBoxScrollBars.Both;
            _txtCode.Font = new Font("Consolas", 10F);
            Controls.Add(_txtCode);

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 104 };
            Controls.Add(bottom);

            _chkUseHtml.Location = new Point(14, 8);
            _chkUseHtml.AutoSize = true;
            bottom.Controls.Add(_chkUseHtml);

            _lblHint.Location = new Point(14, 34);
            _lblHint.Size = new Size(bottom.Width - 40, 26);
            _lblHint.ForeColor = Color.FromArgb(70, 100, 140);
            bottom.Controls.Add(_lblHint);

            _btnTemplate.Location = new Point(14, 66);
            _btnTemplate.Size = new Size(120, 28);
            _btnTemplate.Click += BtnTemplate_Click;
            bottom.Controls.Add(_btnTemplate);

            _btnCdn.Location = new Point(142, 66);
            _btnCdn.Size = new Size(120, 28);
            _btnCdn.Click += BtnCdn_Click;
            bottom.Controls.Add(_btnCdn);

            _btnLocalResource.Location = new Point(270, 66);
            _btnLocalResource.Size = new Size(130, 28);
            _btnLocalResource.Click += BtnLocalResource_Click;
            bottom.Controls.Add(_btnLocalResource);

            _btnLoadFile.Location = new Point(408, 66);
            _btnLoadFile.Size = new Size(130, 28);
            _btnLoadFile.Click += BtnLoadFile_Click;
            bottom.Controls.Add(_btnLoadFile);

            _btnOk.Location = new Point(bottom.Width - 230, 66);
            _btnOk.Size = new Size(100, 28);
            _btnOk.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _btnOk.DialogResult = DialogResult.OK;
            _btnOk.Click += BtnOk_Click;
            bottom.Controls.Add(_btnOk);

            _btnCancel.Location = new Point(bottom.Width - 118, 66);
            _btnCancel.Size = new Size(100, 28);
            _btnCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _btnCancel.DialogResult = DialogResult.Cancel;
            bottom.Controls.Add(_btnCancel);

            CancelButton = _btnCancel;
            AcceptButton = _btnOk;

            ApplyLanguage();
            _txtUrl.Text = url ?? string.Empty;
            _txtCode.Text = html ?? string.Empty;
            _chkUseHtml.Checked = useHtml || !string.IsNullOrWhiteSpace(html);
        }

        private void ApplyLanguage()
        {
            _lblUrl.Text = AddinL10n.T("网址（内置 HTML 关闭时直接显示；开启时作为相对资源基准）：",
                "URL (shown directly when inline HTML is off; otherwise used as the base for relative resources):");
            _lblCode.Text = AddinL10n.T("完整网页代码（HTML/CSS/JS 直接内置到占位符，随 PPT 保存）：",
                "Full web page source (HTML/CSS/JS embedded in the placeholder and saved with the PPT):");
            _chkUseHtml.Text = AddinL10n.T("优先显示内置网页代码（清空此项则正常显示上面的网址）",
                "Render embedded HTML first (clear to display the URL normally)");
            _lblHint.Text = AddinL10n.T(
                "提示：CDN 脚本直接写完整 https 地址；PPT 同目录资源用 http://pptaddin.local/文件名，可显著减小 PPT 体积。",
                "Tip: use full https URLs for CDN scripts; use http://pptaddin.local/<file> for resources next to the PPT to keep the file small.");
            _btnTemplate.Text = AddinL10n.T("插入模板", "Insert template");
            _btnCdn.Text = AddinL10n.T("插入 CDN 脚本", "Insert CDN script");
            _btnLocalResource.Text = AddinL10n.T("插入本地资源", "Insert local resource");
            _btnLoadFile.Text = AddinL10n.T("载入本地 HTML", "Load local HTML");
            _btnOk.Text = AddinL10n.T("保存", "Save");
            _btnCancel.Text = AddinL10n.T("取消", "Cancel");
        }

        private void InsertSnippet(string text)
        {
            _txtCode.Focus();
            int pos = _txtCode.SelectionStart;
            _txtCode.Text = _txtCode.Text.Insert(pos, text);
            _txtCode.SelectionStart = pos + text.Length;
            _chkUseHtml.Checked = true;
        }

        private void BtnTemplate_Click(object sender, EventArgs e)
        {
            const string template = "<!DOCTYPE html>\n" +
                                    "<html>\n<head>\n<meta charset=\"utf-8\">\n" +
                                    "<title>网页占位符</title>\n" +
                                    "<style>body{font-family:sans-serif;margin:24px}</style>\n" +
                                    "</head>\n<body>\n<h1>Hello WebView</h1>\n" +
                                    "<p>在这里编写完整的 HTML / CSS / JavaScript。可引用 CDN 脚本或本地资源。</p>\n" +
                                    "</body>\n</html>";
            if (string.IsNullOrWhiteSpace(_txtCode.Text)) _txtCode.Text = template;
            else _txtCode.AppendText(Environment.NewLine + template);
            _chkUseHtml.Checked = true;
        }

        private void BtnCdn_Click(object sender, EventArgs e)
        {
            var menu = new ContextMenuStrip();
            menu.Items.Add(AddinL10n.T("jQuery 3.7.1", "jQuery 3.7.1"), null,
                (s, _) => InsertSnippet("<script src=\"https://cdn.jsdelivr.net/npm/jquery@3.7.1/dist/jquery.min.js\"></script>\n"));
            menu.Items.Add(AddinL10n.T("Chart.js 4.4.1（图表）", "Chart.js 4.4.1 (charts)"), null,
                (s, _) => InsertSnippet("<script src=\"https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js\"></script>\n"));
            menu.Items.Add(AddinL10n.T("ECharts 5.5.0（图表）", "ECharts 5.5.0 (charts)"), null,
                (s, _) => InsertSnippet("<script src=\"https://cdn.jsdelivr.net/npm/echarts@5.5.0/dist/echarts.min.js\"></script>\n"));
            menu.Items.Add(AddinL10n.T("Bootstrap 5.3.3 CSS", "Bootstrap 5.3.3 CSS"), null,
                (s, _) => InsertSnippet("<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css\">\n"));
            menu.Items.Add(AddinL10n.T("Bootstrap 5.3.3 JS", "Bootstrap 5.3.3 JS"), null,
                (s, _) => InsertSnippet("<script src=\"https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js\"></script>\n"));
            menu.Show(_btnCdn, new Point(0, _btnCdn.Height));
        }

        private string GetPptDirectory()
        {
            try
            {
                string path = OfficeComRetry.Run(
                    () => Globals.ThisAddIn.Application.ActivePresentation == null
                        ? null : Globals.ThisAddIn.Application.ActivePresentation.Path,
                    "ActivePresentation.Path");
                return string.IsNullOrEmpty(path) ? null : Path.GetFullPath(path);
            }
            catch { return null; }
        }

        private void BtnLocalResource_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Filter = AddinL10n.T(
                    "网页资源|*.js;*.css;*.html;*.htm;*.png;*.jpg;*.jpeg;*.gif;*.svg;*.json;*.woff2|所有文件|*.*",
                    "Web resources|*.js;*.css;*.html;*.htm;*.png;*.jpg;*.jpeg;*.gif;*.svg;*.json;*.woff2|All files|*.*");
                dialog.RestoreDirectory = true;
                if (dialog.ShowDialog() != DialogResult.OK) return;

                string full = Path.GetFullPath(dialog.FileName);
                string pptDir = GetPptDirectory();
                string mapped = null;
                if (!string.IsNullOrEmpty(pptDir) &&
                    full.StartsWith(pptDir + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                {
                    mapped = "http://pptaddin.local/" + full.Substring(pptDir.Length + 1)
                        .Replace(Path.DirectorySeparatorChar, '/');
                }
                else if (!string.IsNullOrEmpty(pptDir) &&
                         MessageBox.Show(
                             AddinL10n.T("该资源不在 PPT 同目录。是否复制一份到 PPT 目录，以便随 PPT 一起分发？",
                                 "The resource is not next to the PPT. Copy it into the PPT folder for distribution?"),
                             AddinL10n.T("本地资源", "Local resource"),
                             MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    string target = Path.Combine(pptDir, Path.GetFileName(full));
                    File.Copy(full, target, true);
                    mapped = "http://pptaddin.local/" + Path.GetFileName(full);
                }

                string url = mapped ?? new Uri(full).AbsoluteUri;
                string ext = Path.GetExtension(full).ToLowerInvariant();
                string snippet;
                if (ext == ".js")
                    snippet = "<script src=\"" + url + "\"></script>\n";
                else if (ext == ".css")
                    snippet = "<link rel=\"stylesheet\" href=\"" + url + "\">\n";
                else
                    snippet = url + "\n";
                InsertSnippet(snippet);

                if (mapped == null)
                    MessageBox.Show(
                        AddinL10n.T("PPT 尚未保存或资源不在同目录，已插入绝对路径。建议保存 PPT 并把资源放到同目录。",
                            "PPT is unsaved or the resource is outside its folder; an absolute path was inserted. Save the PPT and keep resources beside it."),
                        AddinL10n.T("提示", "Notice"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void BtnLoadFile_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Filter = AddinL10n.T("网页文件|*.html;*.htm;*.xhtml|所有文件|*.*",
                    "Web pages|*.html;*.htm;*.xhtml|All files|*.*");
                dialog.RestoreDirectory = true;
                if (dialog.ShowDialog() != DialogResult.OK) return;

                try
                {
                    string full = Path.GetFullPath(dialog.FileName);
                    _txtCode.Text = File.ReadAllText(full, Encoding.UTF8);
                    _chkUseHtml.Checked = true;
                    if (string.IsNullOrWhiteSpace(_txtUrl.Text))
                        _txtUrl.Text = new Uri(full).AbsoluteUri;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, AddinL10n.T("载入失败", "Load failed"),
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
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
