using System;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using PPTAddinCommon;

namespace PowerPointAddIn
{
    /// <summary>
    /// 网页占位符编辑器：同时编辑“网址”和“内置完整 HTML 源码”。
    /// 内置 HTML 可引用 CDN 脚本或 PPT 同目录的本地资源（http://pptaddin.local/...）。
    /// 按用户约定：只要代码非空就优先显示内置网页代码，无需展示该开关；
    /// 清空代码则自然回退到上面的网址。
    /// </summary>
    internal class WebViewCodeEditorForm : Form
    {
        private readonly TextBox _txtUrl = new TextBox();
        private readonly RichTextBox _txtCode = new RichTextBox();
        private readonly CheckBox _chkUseHtml = new CheckBox();
        private readonly IosButton _btnTemplate = new IosButton(false);
        private readonly IosButton _btnCdn = new IosButton(false);
        private readonly IosButton _btnLocalResource = new IosButton(false);
        private readonly IosButton _btnLoadFile = new IosButton(false);
        private readonly IosButton _btnOk = new IosButton(true);
        private readonly IosButton _btnCancel = new IosButton(false);
        private readonly Label _lblUrl = new Label();
        private readonly Label _lblCode = new Label();
        private readonly Label _lblHint = new Label();
        private readonly IosCard _top = new IosCard();
        private readonly IosCard _bottom = new IosCard();

        public string Url { get { return _txtUrl.Text.Trim(); } }
        public string Html { get { return _txtCode.Text; } }
        public bool UseHtml { get { return !string.IsNullOrWhiteSpace(_txtCode.Text); } }

        public WebViewCodeEditorForm(string url, string html, bool useHtml, IntPtr hostHwnd)
        {
            AppIcon.ApplyTo(this);
            Text = AddinL10n.T("编辑网页占位符", "Edit Web Placeholder");
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(680, 480);
            Size = new Size(960, 680);
            ShowInTaskbar = false;
            BackColor = IosTheme.Background;
            Font = IosTheme.UiFont();
            CenterOnMonitor(hostHwnd);

            ApplyLanguage();

            // 关键修复：先添加 Fill，再 Bottom，最后 Top。WinForms 按 z-order 反向
            // 处理 Dock，若 Top 先添加会覆盖代码框顶部，导致前几行被挡且滚不上去。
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
            _bottom.Height = 110;
            _bottom.Padding = new Padding(14, 8, 14, 10);
            Controls.Add(_bottom);

            _top.Dock = DockStyle.Top;
            _top.Padding = new Padding(14, 10, 14, 10);
            Controls.Add(_top);

            BuildTop();
            BuildBottom();

            _txtUrl.Text = url ?? string.Empty;
            _txtCode.Text = html ?? string.Empty;
            try { _txtCode.SelectionStart = 0; _txtCode.ScrollToCaret(); } catch { }

            // 该选项按需求固定启用且不再显示：代码非空即用内置网页代码。
            _chkUseHtml.Checked = true;
            _chkUseHtml.Visible = false;
        }

        private void BuildTop()
        {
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

            LayoutTop();
        }

        private void LayoutTop()
        {
            int innerW = Math.Max(120, _top.ClientSize.Width - _top.Padding.Left - _top.Padding.Right);
            int x = _top.Padding.Left;
            int y = _top.Padding.Top;

            int urlH = IosLayout.MeasureLabelHeight(_lblUrl.Text, _lblUrl.Font, innerW, 18);
            _lblUrl.SetBounds(x, y, innerW, urlH);
            y += urlH + 4;

            _txtUrl.SetBounds(x, y, innerW, 24);
            y += 24 + 10;

            int codeH = IosLayout.MeasureLabelHeight(_lblCode.Text, _lblCode.Font, innerW, 20);
            _lblCode.SetBounds(x, y, innerW, codeH);
            y += codeH;

            _top.Height = y + _top.Padding.Bottom;
        }

        private void BuildBottom()
        {
            _lblHint.AutoSize = false;
            _lblHint.BackColor = Color.Transparent;
            _lblHint.ForeColor = IosTheme.Secondary;
            _lblHint.Font = IosTheme.UiFont(9F);
            _bottom.Controls.Add(_lblHint);

            _btnTemplate.Click += BtnTemplate_Click;
            _btnCdn.Click += BtnCdn_Click;
            _btnLocalResource.Click += BtnLocalResource_Click;
            _btnLoadFile.Click += BtnLoadFile_Click;
            _btnOk.DialogResult = DialogResult.OK;
            _btnOk.Click += BtnOk_Click;
            _btnCancel.DialogResult = DialogResult.Cancel;
            foreach (var b in new Control[] { _btnTemplate, _btnCdn, _btnLocalResource, _btnLoadFile, _btnOk, _btnCancel })
                _bottom.Controls.Add(b);

            CancelButton = _btnCancel;
            AcceptButton = _btnOk;
            LayoutBottom();
        }

        private void LayoutBottom()
        {
            int x = _bottom.Padding.Left;
            int right = _bottom.ClientSize.Width - _bottom.Padding.Right;
            int w = Math.Max(40, right - x);

            _lblHint.SetBounds(x, _bottom.Padding.Top, w, 34);

            int y = _bottom.Padding.Top + 40;
            int btnH = 30;
            int gap = 8;
            int smallW = Math.Max(90, (w - gap * 5) / 6);

            _btnTemplate.SetBounds(x, y, smallW, btnH);
            _btnCdn.SetBounds(x + (smallW + gap), y, smallW, btnH);
            _btnLocalResource.SetBounds(x + (smallW + gap) * 2, y, smallW, btnH);
            _btnLoadFile.SetBounds(x + (smallW + gap) * 3, y, smallW, btnH);
            _btnCancel.SetBounds(right - 100, y, 100, btnH);
            _btnOk.SetBounds(right - 208, y, 100, btnH);

            _bottom.Height = y + btnH + _bottom.Padding.Bottom;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_top != null && _top.IsHandleCreated) LayoutTop();
            if (_bottom != null && _bottom.IsHandleCreated) LayoutBottom();
        }

        private void ApplyLanguage()
        {
            _lblUrl.Text = AddinL10n.T("网址（代码为空时直接显示；非空时作为相对资源基准）：",
                "URL (shown when code is empty; otherwise used as the base for relative resources):");
            _lblCode.Text = AddinL10n.T("完整网页代码（HTML/CSS/JS 直接内置到占位符，随 PPT 保存）：",
                "Full web page source (HTML/CSS/JS embedded in the placeholder and saved with the PPT):");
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
            menu.BackColor = IosTheme.Card;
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
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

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
                         MessageBox.Show(this,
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
                    MessageBox.Show(this,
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
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    string full = Path.GetFullPath(dialog.FileName);
                    _txtCode.Text = File.ReadAllText(full, Encoding.UTF8);
                    _txtCode.SelectionStart = 0;
                    _txtCode.ScrollToCaret();
                    if (string.IsNullOrWhiteSpace(_txtUrl.Text))
                        _txtUrl.Text = new Uri(full).AbsoluteUri;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, AddinL10n.T("载入失败", "Load failed"),
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_txtCode.Text) && string.IsNullOrWhiteSpace(_txtUrl.Text))
            {
                MessageBox.Show(this, AddinL10n.T("请填写网址，或填写内置网页代码。",
                        "Enter a URL or embedded HTML code."),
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
