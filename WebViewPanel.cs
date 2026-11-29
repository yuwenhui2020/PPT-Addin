using QRCoder;
using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    public partial class WebViewPanel : UserControl
    {
        public event Action<string, int, int> AddWebViewRequested;

        private bool _consoleEnabled = false;
        private string _consoleUrl = "";

        private readonly Button _btnEditCode;
        private readonly Button _btnAddCode;
        private readonly Button _btnWebView2Settings;
        private readonly Button _btnDonate;
        private readonly Label _lblRuntimeStatus;

        private readonly Label[] _sectionHeaders = new Label[3];
        private readonly Panel[] _sectionLines = new Panel[3];

        private readonly Font _titleFontWide = new Font("宋体", 15F, FontStyle.Bold);
        private readonly Font _titleFontNarrow = new Font("宋体", 12F, FontStyle.Bold);
        private static readonly Font SectionFont = new Font("微软雅黑", 9F, FontStyle.Bold);
        private static readonly Font LinkFont = new Font("微软雅黑", 9F, FontStyle.Underline);

        private readonly System.Windows.Forms.Timer _resizeTimer = new System.Windows.Forms.Timer();
        private int _lastLayoutWidth = -1;

        public WebViewPanel()
        {
            InitializeComponent();

            // VSTO 侧栏恢复经典 WinForms 样式：系统控件配色、普通按钮与分组标题，
            // 不使用便携版的 iOS 卡片 / 圆角 / 主题色组件。
            BackColor = SystemColors.Control;
            Font = new Font("微软雅黑", 9F);
            AutoScroll = true;
            DoubleBuffered = true;

            label5.Text = AddinL10n.T("添加网页", "Add web page");
            label1.Text = AddinL10n.T("请输入链接", "Enter URL");
            btnAdd.Text = AddinL10n.T("添加网页", "Add web page");
            btnBrowse.Text = AddinL10n.T("选择文件", "Choose file");
            chkRelativePath.Text = AddinL10n.T("此为相对路径", "Use relative path");
            label6.Text = AddinL10n.T("初始化WEB控制台点我", "Initialize web console");
            label7.Text = AddinL10n.T("添加二维码？", "Add QR code?");
            label8.Text = AddinL10n.T("添加符号？", "Add symbol?");
            label9.Text = AddinL10n.T("有bug？", "Bug?");

            label4.Text = AddinL10n.T(
                "输入网址点【添加网页】，或直接用下方按钮插入完整 HTML 页面。",
                "Enter a URL and click Add Web Page, or insert a full HTML page below.");

            // 经典侧栏由代码精确定位，清除设计器的 Right Anchor，避免拖动宽度时
            // SetBounds 的结果被 Anchor 二次改写。
            foreach (Control c in Controls)
                c.Anchor = AnchorStyles.Top | AnchorStyles.Left;

            label5.AutoSize = false;
            foreach (var l in new[] { label1, label4, label6, label7, label8, label9, lblConsoleStatus })
            {
                l.AutoSize = false;
                l.BackColor = Color.Transparent;
            }
            foreach (var l in new[] { label6, label7, label8, label9 })
            {
                l.Font = LinkFont;
                l.ForeColor = SystemColors.HotTrack;
                l.AutoEllipsis = true;
            }
            lblConsoleStatus.AutoEllipsis = false;

            for (int i = 0; i < _sectionHeaders.Length; i++)
            {
                var header = new Label
                {
                    AutoSize = false,
                    AutoEllipsis = true,
                    Font = SectionFont,
                    ForeColor = SystemColors.ControlText
                };
                var line = new Panel
                {
                    Height = 1,
                    BackColor = SystemColors.ControlDark,
                    Enabled = false
                };
                _sectionHeaders[i] = header;
                _sectionLines[i] = line;
                Controls.Add(line);
                Controls.Add(header);
            }
            UpdateSectionCaptions();

            _btnAddCode = NewButton(false);
            _btnAddCode.Click += (s, e) => Globals.ThisAddIn.AddWebViewCode();
            Controls.Add(_btnAddCode);

            _btnEditCode = NewButton(false);
            _btnEditCode.Click += (s, e) => Globals.ThisAddIn.EditSelectedWebViewCode();
            Controls.Add(_btnEditCode);

            _btnWebView2Settings = NewButton(false);
            _btnWebView2Settings.Click += (s, e) =>
            {
                using (var form = new WebView2SettingsForm())
                    form.ShowDialog(this);
                RefreshRuntimeStatus();
            };
            Controls.Add(_btnWebView2Settings);

            _btnDonate = NewButton(false);
            _btnDonate.Text = AddinL10n.T("打赏作者", "Donate Author");
            _btnDonate.Click += (s, e) =>
            {
                using (var form = new DonateForm())
                    form.ShowDialog(this);
            };
            Controls.Add(_btnDonate);

            _lblRuntimeStatus = new Label
            {
                AutoSize = false,
                BackColor = Color.Transparent,
                ForeColor = SystemColors.ControlText
            };
            Controls.Add(_lblRuntimeStatus);

            if (components == null) components = new System.ComponentModel.Container();
            components.Add(_resizeTimer);

            // 拖动侧栏宽度时合并重排，宽度未变则忽略，减少拖动过程中的重绘开销。
            _resizeTimer.Interval = 40;
            _resizeTimer.Tick += (s, e) =>
            {
                _resizeTimer.Stop();
                if (!IsDisposed) RelayoutPanel();
            };
            Resize += (s, e) =>
            {
                if (IsDisposed || ClientSize.Width == _lastLayoutWidth) return;
                _resizeTimer.Stop();
                _resizeTimer.Start();
            };

            UpdateEditButtonText();
            UpdateConsoleStatus();
            RefreshRuntimeStatus();
            RelayoutPanel();
        }

        private static Button NewButton(bool primary)
        {
            return new Button
            {
                Anchor = AnchorStyles.Top | AnchorStyles.Left,
                UseVisualStyleBackColor = true,
                TextAlign = primary ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft
            };
        }

        /// <summary>
        /// 按当前侧栏宽度重排为经典 WinForms 布局。所有控件只改 Bounds，不反复创建；
        /// 窄侧栏自动把链接、输入框和按钮改为上下排列，确保任何宽度都不重叠、不出界。
        /// </summary>
        private void RelayoutPanel()
        {
            SuspendLayout();
            try
            {
                _lastLayoutWidth = ClientSize.Width;
                int scrollW = SystemInformation.VerticalScrollBarWidth;
                int availW = Math.Max(120, ClientSize.Width - scrollW);
                int margin = 10;
                int contentW = Math.Max(80, availW - margin * 2);
                bool narrow = contentW < 185;

                int y = 8;
                label5.Font = narrow ? _titleFontNarrow : _titleFontWide;

                int w7 = Math.Min(contentW, Math.Max(40, TextWidth(label7.Text, label7.Font) + 8));
                int w8 = Math.Min(contentW, Math.Max(40, TextWidth(label8.Text, label8.Font) + 8));
                int titleW = Math.Min(contentW, Math.Max(60, TextWidth(label5.Text, label5.Font) + 8));
                label5.SetBounds(margin, y, titleW, 28);

                int sectionY;
                if (contentW - titleW - 8 >= Math.Max(w7, w8))
                {
                    label7.SetBounds(margin + contentW - w7, y + 2, w7, 18);
                    label8.SetBounds(margin + contentW - w8, y + 22, w8, 18);
                    sectionY = y + 48;
                }
                else
                {
                    label7.SetBounds(margin, y + 30, w7, 18);
                    label8.SetBounds(margin, y + 50, w8, 18);
                    sectionY = y + 74;
                }

                // ---- 分组 1：网址 / 本地文件 ----
                int cy = BeginSection(0, AddinL10n.T("网页地址 / 本地文件", "Web address / local file"),
                    sectionY, contentW, margin);

                label1.SetBounds(margin, cy, contentW, 18);
                cy += 22;

                if (narrow)
                {
                    txtUrl.SetBounds(margin, cy, contentW, 23);
                    cy += 27;
                    btnBrowse.SetBounds(margin, cy, contentW, 26);
                    cy += 30;
                }
                else
                {
                    int browseW = Math.Min(72, Math.Max(56, contentW / 3));
                    int urlW = Math.Max(60, contentW - browseW - 8);
                    txtUrl.SetBounds(margin, cy, urlW, 23);
                    btnBrowse.SetBounds(margin + contentW - browseW, cy, browseW, 23);
                    cy += 28;
                }

                chkRelativePath.SetBounds(margin, cy, contentW, 20);
                cy += 24;
                btnAdd.SetBounds(margin, cy, contentW, MeasureTextHeight(btnAdd.Text, btnAdd.Font, contentW, 28));
                cy += btnAdd.Height + 8;

                // ---- 分组 2：网页全文 ----
                cy = BeginSection(1, AddinL10n.T("网页全文", "Full web page"), cy, contentW, margin);

                int descH = MeasureTextHeight(label4.Text, label4.Font, contentW, 34);
                label4.SetBounds(margin, cy, contentW, descH);
                cy += descH + 8;

                _btnAddCode.SetBounds(margin, cy, contentW,
                    MeasureTextHeight(_btnAddCode.Text, _btnAddCode.Font, contentW, 30));
                cy += _btnAddCode.Height + 8;
                _btnEditCode.SetBounds(margin, cy, contentW,
                    MeasureTextHeight(_btnEditCode.Text, _btnEditCode.Font, contentW, 30));
                cy += _btnEditCode.Height + 8;

                // ---- 分组 3：运行时 / 控制台 ----
                cy = BeginSection(2, AddinL10n.T("运行时与控制台", "Runtime & console"), cy, contentW, margin);

                int bugW = Math.Min(contentW, Math.Max(44, TextWidth(label9.Text, label9.Font) + 8));
                int statusLinkW = contentW - bugW - 8;
                if (statusLinkW < TextWidth(label6.Text, label6.Font) + 4)
                {
                    int h6 = MeasureTextHeight(label6.Text, label6.Font, contentW, 18);
                    label6.SetBounds(margin, cy, contentW, h6);
                    cy += h6 + 4;
                    label9.SetBounds(margin + contentW - bugW, cy, bugW, 18);
                    cy += 22;
                }
                else
                {
                    label6.SetBounds(margin, cy, statusLinkW, 18);
                    label9.SetBounds(margin + contentW - bugW, cy, bugW, 18);
                    cy += 22;
                }

                _btnWebView2Settings.SetBounds(margin, cy, contentW,
                    MeasureTextHeight(_btnWebView2Settings.Text, _btnWebView2Settings.Font, contentW, 30));
                cy += _btnWebView2Settings.Height + 8;

                int runtimeH = MeasureTextHeight(_lblRuntimeStatus.Text, _lblRuntimeStatus.Font, contentW, 18);
                _lblRuntimeStatus.SetBounds(margin, cy, contentW, runtimeH);
                cy += runtimeH + 8;

                btnToggleConsole.SetBounds(margin, cy, contentW,
                    MeasureTextHeight(btnToggleConsole.Text, btnToggleConsole.Font, contentW, 28));
                cy += btnToggleConsole.Height + 8;

                int consoleH = MeasureTextHeight(lblConsoleStatus.Text, lblConsoleStatus.Font, contentW, 20);
                lblConsoleStatus.SetBounds(margin, cy, contentW, consoleH);
                cy += consoleH + 8;

                if (qrCodePictureBox.Visible)
                {
                    int qrH = Math.Min(220, Math.Max(140, contentW));
                    qrCodePictureBox.SetBounds(margin, cy, contentW, qrH);
                    cy += qrH + 8;
                }

                // 打赏入口固定在最下方，任何侧栏宽度都可见。
                _btnDonate.SetBounds(margin, cy + 4, contentW, 28);
                cy += 40;

                // 旧版遗留的宽高输入框已不再使用，隐藏而非销毁。
                foreach (var c in new Control[] { label2, label3, numWidth, numHeight })
                    c.Visible = false;

                AutoScrollMinSize = new Size(0, cy + 8);
            }
            finally
            {
                // 一次性提交所有 SetBounds，代替每个控件各自触发布局。
                ResumeLayout(true);
            }
        }

        private int BeginSection(int index, string text, int top, int width, int left)
        {
            var header = _sectionHeaders[index];
            var line = _sectionLines[index];
            if (header.Text != text) header.Text = text;
            header.SetBounds(left, top, width, 20);
            line.SetBounds(left, top + 20, width, 1);
            return top + 27;
        }

        private void UpdateSectionCaptions()
        {
            _sectionHeaders[0].Text = AddinL10n.T("网页地址 / 本地文件", "Web address / local file");
            _sectionHeaders[1].Text = AddinL10n.T("网页全文", "Full web page");
            _sectionHeaders[2].Text = AddinL10n.T("运行时与控制台", "Runtime & console");
        }

        private static int TextWidth(string text, Font font)
        {
            if (string.IsNullOrEmpty(text) || font == null) return 0;
            try { return TextRenderer.MeasureText(text, font).Width; }
            catch { return 0; }
        }

        private static int MeasureTextHeight(string text, Font font, int width, int minHeight)
        {
            if (string.IsNullOrEmpty(text) || font == null) return minHeight;
            try
            {
                Size proposed = new Size(Math.Max(20, width), int.MaxValue);
                Size measured = TextRenderer.MeasureText(text, font, proposed,
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);
                return Math.Max(minHeight, measured.Height + 4);
            }
            catch { return minHeight; }
        }

        private void UpdateEditButtonText()
        {
            if (_btnEditCode != null && !_btnEditCode.IsDisposed)
                _btnEditCode.Text = AddinL10n.T("编辑网页代码（网址/HTML全文）", "Edit web code (URL / full HTML)");
            if (_btnAddCode != null && !_btnAddCode.IsDisposed)
                _btnAddCode.Text = AddinL10n.T("插入网页全文（HTML/CSS/JS）", "Insert full web page (HTML/CSS/JS)");
            if (_btnWebView2Settings != null && !_btnWebView2Settings.IsDisposed)
                _btnWebView2Settings.Text = AddinL10n.T("WebView2 设置（系统/自定义，查看放映结果）",
                    "WebView2 settings (system/custom, show result)");
            if (_btnDonate != null && !_btnDonate.IsDisposed)
                _btnDonate.Text = AddinL10n.T("打赏作者", "Donate Author");
            UpdateSectionCaptions();
        }

        /// <summary>放映开始/结束后由 ThisAddIn 调用，刷新运行时摘要。</summary>
        public void RefreshRuntimeStatus()
        {
            if (_lblRuntimeStatus == null || _lblRuntimeStatus.IsDisposed) return;
            _lblRuntimeStatus.Text = WebView2RuntimeSettings.DescribeShort(AddinL10n.IsChinese);
            if (IsHandleCreated && !IsDisposed) RelayoutPanel();
        }

        public void UpdateConsoleStatus(bool enabled = false, string url = "")
        {
            _consoleEnabled = enabled;
            _consoleUrl = url;

            string codeLine = "";
            try
            {
                var code = WebControl.AccessCode;
                if (_consoleEnabled && !string.IsNullOrEmpty(code))
                    codeLine = AddinL10n.T(
                        $"\n\n本次访问码：{code}\n（地址已自动带上，一般无需手工输入）",
                        $"\n\nAccess code: {code}\n(the link already includes it, no manual entry needed)");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("读取控制台访问码失败: " + ex.Message);
            }

            lblConsoleStatus.Text = _consoleEnabled ?
                AddinL10n.T($"控制台已启用：您可直接点击\n {_consoleUrl}{codeLine}",
                            $"Console enabled: click to open\n {_consoleUrl}{codeLine}") :
                AddinL10n.T("控制台未启用", "Console disabled");

            btnToggleConsole.Text = _consoleEnabled ?
                AddinL10n.T("关闭控制台", "Turn off console") :
                AddinL10n.T("开启控制台", "Turn on console");

            UpdateEditButtonText();
            UpdateQRCode();
            if (IsHandleCreated && !IsDisposed) RelayoutPanel();
        }

        private void UpdateQRCode()
        {
            if (_consoleEnabled && !string.IsNullOrEmpty(_consoleUrl))
            {
                try
                {
                    QRCodeGenerator qrGenerator = new QRCodeGenerator();
                    QRCodeData qrCodeData = qrGenerator.CreateQrCode(_consoleUrl, QRCodeGenerator.ECCLevel.Q);
                    QRCode qrCode = new QRCode(qrCodeData);
                    Bitmap qrCodeImage = qrCode.GetGraphic(5);

                    var oldImage = qrCodePictureBox.Image;
                    qrCodePictureBox.Image = qrCodeImage;
                    if (oldImage != null && !ReferenceEquals(oldImage, qrCodeImage))
                        oldImage.Dispose();
                    qrCodePictureBox.Visible = true;
                }
                catch (Exception ex)
                {
                    qrCodePictureBox.Visible = false;
                    MessageBox.Show(this, $"生成二维码失败: {ex.Message}", "PPTAddin",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                var oldImage = qrCodePictureBox.Image;
                qrCodePictureBox.Image = null;
                if (oldImage != null) oldImage.Dispose();
                qrCodePictureBox.Visible = false;
            }
        }

        private void btnToggleConsole_Click(object sender, EventArgs e)
        {
            Globals.ThisAddIn.ToggleWebConsole();
        }

        private void btnAdd_Click(object sender, EventArgs e)
        {
            string url = txtUrl.Text;
            int width = (int)numWidth.Value;
            int height = (int)numHeight.Value;
            if (chkRelativePath.Checked && url.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                string relativeUrl = Globals.ThisAddIn.MakeRelativeWebViewUrl(url);
                if (relativeUrl != null)
                {
                    url = relativeUrl;
                }
                else
                {
                    string pptPath = Globals.ThisAddIn.Application.ActivePresentation.Path;
                    string fileName = Path.GetFileName(new Uri(url).LocalPath);

                    if (string.IsNullOrEmpty(pptPath))
                    {
                        MessageBox.Show(this, "相对路径功能需要先把 PPT 保存到磁盘。\n\n" +
                            "本次已保留您选择的绝对路径；保存 PPT 后请重新添加网页以启用相对路径。",
                            "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    else
                    {
                        MessageBox.Show(this, "所选网页不在 PPT 所在目录内，无法使用相对路径。\n已改用绝对路径，移动后可能失效。",
                            "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        url = new Uri(Path.Combine(pptPath, fileName)).AbsoluteUri;
                    }
                }
            }
            AddWebViewRequested?.Invoke(url, width, height);
        }

        private void btnBrowse_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Filter = "All Files (*.*)|*.*";
                openFileDialog.RestoreDirectory = true;

                if (openFileDialog.ShowDialog(this) == DialogResult.OK)
                    txtUrl.Text = new Uri(openFileDialog.FileName).AbsoluteUri;
            }
        }

        private void label1_Click(object sender, EventArgs e) { }
        private void label4_Click(object sender, EventArgs e) { }

        private void lblConsoleStatus_Click(object sender, EventArgs e)
        {
            if (_consoleEnabled)
                System.Diagnostics.Process.Start(_consoleUrl);
        }

        private void qrCodePictureBox_Click(object sender, EventArgs e)
        {
            if (_consoleEnabled)
                System.Diagnostics.Process.Start(_consoleUrl);
        }

        private void label3_Click(object sender, EventArgs e) { }
        private void button1_Click(object sender, EventArgs e) { }

        private void label6_Click(object sender, EventArgs e)
        {
            if (WebControl.EnsureNetworkAccess())
                MessageBox.Show(this, "已配置网络访问（URL 保留项 / 防火墙）。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e) { }
        private void label7_Click(object sender, EventArgs e) { Globals.ThisAddIn.ToggleQRCodePanel(); }
        private void label8_Click(object sender, EventArgs e) { Globals.ThisAddIn.ToggleSymbolPanel(); }
        private void label9_Click(object sender, EventArgs e)
        {
            using (var contactForm = new ContactForm())
                contactForm.ShowDialog(this);
        }
    }
}
