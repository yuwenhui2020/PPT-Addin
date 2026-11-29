using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Mso = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版编辑能力：与 VSTO 插件 ThisAddIn.AddWebViewCode / EditSelectedWebViewCode 完全对齐。
    /// 便携版没有任务窗格，因此把入口放到托盘菜单与控制面板，但占位符标签格式、尺寸标签、
    /// 相对 URL 转换与内置 HTML 压缩存储全部复用同一套代码，保证两端互通。
    /// </summary>
    public partial class MainForm
    {
        private void AddEditMenuItems(ContextMenuStrip menu)
        {
            menu.Items.Add(AppL10n.T("新建内置HTML占位符", "Insert inline HTML placeholder"), null,
                (s, e) => AddWebViewCode());
            menu.Items.Add(AppL10n.T("编辑网页代码（网址/HTML全文）", "Edit web code (URL / full HTML)"), null,
                (s, e) => EditSelectedWebViewCode());
            menu.Items.Add(AppL10n.T("添加网址占位符", "Add URL placeholder"), null,
                (s, e) => PromptAddUrlPlaceholder());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(AppL10n.T("打开控制面板", "Open control panel"), null,
                (s, e) => OpenControlForm());
            menu.Items.Add(new ToolStripSeparator());
        }

        /// <summary>
        /// 所有入口（托盘双击、托盘菜单）共用一个主界面；已打开时只恢复并前置，
        /// 不重复创建窗口，也不会留下多个控制面板。
        /// </summary>
        internal void OpenControlForm()
        {
            try
            {
                var form = PortableControlForm.Instance;
                if (form == null)
                {
                    form = new PortableControlForm(this);
                    form.Show();
                }
                form.ActivateMainWindow();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 打开控制面板失败: " + ex.Message); }
        }

        private PowerPoint.Slide GetActiveSlide(out IntPtr hostHwnd)
        {
            hostHwnd = IntPtr.Zero;
            if (_pptApp == null) return null;
            try
            {
                if (_inSlideShow && OfficeComRetry.Run(() => _pptApp.SlideShowWindows.Count, "SlideShowWindows.Count") > 0)
                {
                    var window = OfficeComRetry.Run(() => _pptApp.SlideShowWindows[1], "SlideShowWindows[1]");
                    try { hostHwnd = new IntPtr(window.HWND); } catch { }
                    return OfficeComRetry.Run(() => window.View.Slide, "SlideShowWindow.View.Slide");
                }
                var active = OfficeComRetry.Run(() => _pptApp.ActiveWindow, "Application.ActiveWindow");
                if (active == null) return null;
                try { hostHwnd = new IntPtr(active.HWND); } catch { }
                return OfficeComRetry.Run(() => active.View.Slide, "ActiveWindow.View.Slide");
            }
            catch { return null; }
        }

        /// <summary>直接新建带完整 HTML 源码的占位符（无需先填网址）。</summary>
        public void AddWebViewCode()
        {
            try
            {
                IntPtr hwnd;
                PowerPoint.Slide slide = GetActiveSlide(out hwnd);
                if (slide == null)
                {
                    MessageBox.Show(AppL10n.T("请先打开一个演示文稿。", "Open a presentation first."),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                using (var editor = new WebViewCodeEditorForm(string.Empty, string.Empty, false, hwnd))
                {
                    if (editor.ShowDialog() != DialogResult.OK) return;
                    if (!editor.UseHtml && string.IsNullOrWhiteSpace(editor.Url))
                    {
                        MessageBox.Show(AppL10n.T("请填写网址，或勾选并填写内置网页代码。",
                            "Enter a URL, or enable and enter inline HTML code."),
                            "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    string hash = editor.UseHtml ? PlaceholderHtmlStore.Fingerprint(editor.Html) : null;
                    var shape = CreateWebViewPlaceholder(slide, editor.Url,
                        editor.UseHtml ? editor.Html : null, hash, 400, 300);
                    if (shape != null)
                        MessageBox.Show(AppL10n.T("已创建网页占位符。保存 PPT 后内容会随文件一起保存。",
                            "Web placeholder created. Content is saved inside the PPT when you save it."),
                            "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] 新建HTML占位符失败: " + ex.Message);
                MessageBox.Show(AppL10n.T("新建网页占位符失败：", "Failed to create web placeholder: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>通过网址创建占位符（与原任务窗格“添加网页”等价）。</summary>
        public void PromptAddUrlPlaceholder()
        {
            try
            {
                IntPtr hwnd;
                PowerPoint.Slide slide = GetActiveSlide(out hwnd);
                if (slide == null)
                {
                    MessageBox.Show(AppL10n.T("请先打开一个演示文稿。", "Open a presentation first."),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                using (var dialog = new UrlPlaceholderForm())
                {
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    CreateWebViewPlaceholder(slide, dialog.Url, null, null, dialog.WidthPx, dialog.HeightPx);
                }
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] 添加网址占位符失败: " + ex.Message);
                MessageBox.Show(AppL10n.T("添加网页占位符失败：", "Failed to add web placeholder: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private PowerPoint.Shape CreateWebViewPlaceholder(PowerPoint.Slide slide, string url,
            string html, string htmlHash, int width, int height)
        {
            try
            {
                var shapes = OfficeComRetry.Run(() => slide.Shapes, "Slide.Shapes");
                var shape = OfficeComRetry.Run(
                    () => shapes.AddShape(Mso.MsoAutoShapeType.msoShapeRectangle, 0, 0, width, height),
                    "Shapes.AddShape");
                OfficeComRetry.Run(() => { shape.Name = "WebViewContainer_" + Guid.NewGuid().ToString(); }, "Shape.Name");

                PlaceholderHtmlStore.SetUrl(shape, MakeRelativeWebViewUrl(url) ?? url);
                PlaceholderHtmlStore.WriteHtml(shape, html);
                PlaceholderHtmlStore.SetTag(shape, "WebViewWidth", width.ToString());
                PlaceholderHtmlStore.SetTag(shape, "WebViewHeight", height.ToString());

                OfficeComRetry.Run(() =>
                {
                    shape.Fill.ForeColor.RGB = Color.LightGray.ToArgb() & 0xFFFFFF;
                    shape.Fill.Visible = Mso.MsoTriState.msoTrue;
                    shape.Line.ForeColor.RGB = Color.DarkGray.ToArgb() & 0xFFFFFF;
                    shape.Line.Visible = Mso.MsoTriState.msoFalse;
                    shape.Line.Weight = 1.00f;
                }, "Shape formatting");

                if (_inSlideShow)
                {
                    int key = OfficeComRetry.Run(() => slide.SlideID, "Slide.SlideID");
                    DisposeOverlay(key, _audienceOverlays);
                    DisposeOverlay(key, _presenterOverlays);
                    ShowWebViewForCurrentSlide();
                }
                return shape;
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] 创建占位符失败: " + ex.Message);
                MessageBox.Show(AppL10n.T("添加网页占位符失败：", "Failed to add web placeholder: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
        }

        /// <summary>编辑选中的占位符；未选中时取当前页第一个占位符。</summary>
        public void EditSelectedWebViewCode()
        {
            try
            {
                IntPtr hwnd;
                PowerPoint.Slide slide = GetActiveSlide(out hwnd);
                if (slide == null)
                {
                    MessageBox.Show(AppL10n.T("请先打开一个演示文稿。", "Open a presentation first."),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                PowerPoint.Shape target = null;
                try
                {
                    var selection = _pptApp.ActiveWindow.Selection;
                    if (selection != null &&
                        selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes &&
                        selection.ShapeRange.Count == 1)
                    {
                        var candidate = selection.ShapeRange[1];
                        if (IsWebViewPlaceholder(candidate)) target = candidate;
                    }
                }
                catch { }

                if (target == null)
                {
                    foreach (PowerPoint.Shape shape in slide.Shapes)
                    {
                        if (IsWebViewPlaceholder(shape)) { target = shape; break; }
                    }
                }

                if (target == null)
                {
                    MessageBox.Show(AppL10n.T("当前幻灯片没有网页占位符。请先新建一个，或选中已有占位符。",
                        "No web placeholder on this slide. Add one first, or select an existing placeholder."),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string url = PlaceholderHtmlStore.GetUrl(target) ?? string.Empty;
                string html = PlaceholderHtmlStore.ReadHtml(target) ?? string.Empty;
                bool useHtml = PlaceholderHtmlStore.HasHtml(target);

                using (var editor = new WebViewCodeEditorForm(url, html, useHtml, hwnd))
                {
                    if (editor.ShowDialog() != DialogResult.OK) return;

                    PlaceholderHtmlStore.SetUrl(target, MakeRelativeWebViewUrl(editor.Url) ?? editor.Url);
                    PlaceholderHtmlStore.WriteHtml(target, editor.UseHtml ? editor.Html : null);
                    PlaceholderHtmlStore.SetTag(target, "WebViewWidth", ((int)target.Width).ToString());
                    PlaceholderHtmlStore.SetTag(target, "WebViewHeight", ((int)target.Height).ToString());
                    try { PortableHost.PresentationFolder = slide.Parent.Path; } catch { }

                    if (_inSlideShow)
                    {
                        int key = slide.SlideID;
                        DisposeOverlay(key, _audienceOverlays);
                        DisposeOverlay(key, _presenterOverlays);
                        ShowWebViewForCurrentSlide();
                    }

                    MessageBox.Show(AppL10n.T("已保存网页占位符。保存 PPT 后，内置网页代码会随文件一起保存。",
                        "Web placeholder saved. The embedded HTML is stored inside the PPT after you save it."),
                        "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] 编辑占位符失败: " + ex.Message);
                MessageBox.Show(AppL10n.T("编辑网页占位符失败：", "Failed to edit web placeholder: ") + ex.Message,
                    "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>把 PPT 同目录下的网页绝对路径转成 relative:// 存储，移动 PPT 时仍可定位。</summary>
        public string MakeRelativeWebViewUrl(string absoluteFileUrl)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(absoluteFileUrl)) return absoluteFileUrl;
                string htmlPath = new Uri(absoluteFileUrl).LocalPath;
                string pptDir = _pptApp != null && _pptApp.ActivePresentation != null
                    ? _pptApp.ActivePresentation.Path : null;
                if (string.IsNullOrEmpty(pptDir)) return null;
                if (!htmlPath.StartsWith(pptDir, StringComparison.OrdinalIgnoreCase)) return null;
                string fileName = Path.GetFileName(htmlPath);
                return string.IsNullOrEmpty(fileName) ? null : RelativePathPrefix + fileName;
            }
            catch { return null; }
        }

        /// <summary>网址占位符的简单输入窗口（纯代码构建，避免多语言资源绑定）。</summary>
        private sealed class UrlPlaceholderForm : Form
        {
            private readonly TextBox _url = new TextBox();
            private readonly NumericUpDown _width = new NumericUpDown();
            private readonly NumericUpDown _height = new NumericUpDown();

            public string Url { get { return _url.Text.Trim(); } }
            public int WidthPx { get { return (int)_width.Value; } }
            public int HeightPx { get { return (int)_height.Value; } }

            public UrlPlaceholderForm()
            {
                PPTAddinCommon.AppIcon.ApplyTo(this);
                Text = AppL10n.T("添加网页占位符", "Add web placeholder");
                Size = new Size(560, 200);
                MinimumSize = Size;
                StartPosition = FormStartPosition.CenterScreen;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                ShowInTaskbar = false;

                Controls.Add(new Label { Text = AppL10n.T("网址：", "URL:"), Left = 16, Top = 18, Width = 60 });
                _url.Left = 80; _url.Top = 15; _url.Width = 450;
                Controls.Add(_url);

                Controls.Add(new Label { Text = AppL10n.T("宽度(px)：", "Width (px):"), Left = 16, Top = 58, Width = 80 });
                _width.Left = 100; _width.Top = 55; _width.Width = 100;
                _width.Minimum = 50; _width.Maximum = 4096; _width.Value = 400;
                Controls.Add(_width);

                Controls.Add(new Label { Text = AppL10n.T("高度(px)：", "Height (px):"), Left = 230, Top = 58, Width = 80 });
                _height.Left = 314; _height.Top = 55; _height.Width = 100;
                _height.Minimum = 50; _height.Maximum = 4096; _height.Value = 300;
                Controls.Add(_height);

                var ok = new Button { Text = AppL10n.T("添加", "Add"), Left = 355, Top = 110, Width = 90, DialogResult = DialogResult.OK };
                ok.Click += (s, e) =>
                {
                    if (string.IsNullOrWhiteSpace(Url))
                    {
                        MessageBox.Show(AppL10n.T("请填写网址。", "Enter a URL."), "PPTAddin Portable",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        DialogResult = DialogResult.None;
                    }
                };
                var cancel = new Button { Text = AppL10n.T("取消", "Cancel"), Left = 455, Top = 110, Width = 90, DialogResult = DialogResult.Cancel };
                Controls.Add(ok); Controls.Add(cancel);
                AcceptButton = ok; CancelButton = cancel;
            }
        }
    }
}
