using QRCoder;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using PPTAddinCommon;

namespace PowerPointAddIn
{
    public partial class WebViewPanel : UserControl
    {
        public event Action<string, int, int> AddWebViewRequested;
        private bool _consoleEnabled = false;
        private string _consoleUrl = "";
        private readonly IosButton _btnEditCode;
        private readonly IosButton _btnAddCode;
        private readonly IosButton _btnWebView2Settings;
        private readonly Label _lblRuntimeStatus;
        private readonly IosCard[] _cards = new IosCard[4];
        private readonly Label[] _cardCaptions = new Label[4];
        private readonly System.Windows.Forms.Timer _resizeTimer = new System.Windows.Forms.Timer();
        private int _lastLayoutWidth = -1;

        public WebViewPanel()
        {
            InitializeComponent();

            BackColor = IosTheme.Background;
            Font = IosTheme.UiFont();
            AutoScroll = true;
            DoubleBuffered = true;

            _btnEditCode = new IosButton(false);
            _btnEditCode.Click += (s, e) => Globals.ThisAddIn.EditSelectedWebViewCode();
            Controls.Add(_btnEditCode);

            _btnAddCode = new IosButton(true);
            _btnAddCode.Click += (s, e) => Globals.ThisAddIn.AddWebViewCode();
            Controls.Add(_btnAddCode);

            _btnWebView2Settings = new IosButton(false);
            _btnWebView2Settings.Click += (s, e) =>
            {
                using (var form = new WebView2SettingsForm())
                    form.ShowDialog(this);
                RefreshRuntimeStatus();
            };
            Controls.Add(_btnWebView2Settings);

            _lblRuntimeStatus = new Label
            {
                AutoSize = false,
                BackColor = Color.Transparent,
                ForeColor = IosTheme.Secondary,
                Font = IosTheme.UiFont(9F)
            };
            Controls.Add(_lblRuntimeStatus);

            IosTheme.StyleButton(btnAdd, true);
            IosTheme.StyleButton(btnBrowse);
            IosTheme.StyleButton(btnToggleConsole);

            foreach (var l in new[] { label1, label4, label5, label6, label7, label8, label9, lblConsoleStatus })
                IosTheme.StyleLabel(l, l != label5 && l != label7 && l != label8);
            label5.Font = IosTheme.UiFont(14F, FontStyle.Bold);
            label7.Font = IosTheme.UiFont(9F, FontStyle.Underline);
            label8.Font = IosTheme.UiFont(9F, FontStyle.Underline);
            label7.ForeColor = IosTheme.Accent;
            label8.ForeColor = IosTheme.Accent;
            label6.Font = IosTheme.UiFont(9F, FontStyle.Underline);
            label6.ForeColor = IosTheme.Accent;
            label9.Font = IosTheme.UiFont(9F, FontStyle.Underline);
            label9.ForeColor = IosTheme.Secondary;
            chkRelativePath.Font = IosTheme.UiFont(9F);
            chkRelativePath.ForeColor = IosTheme.Text;

            IosTheme.StyleTextBox(txtUrl);

            // 参与 RelayoutPanel 精确定位的 Label 必须关闭 AutoSize，
            // 否则 MeasureLabelHeight/SetBounds 设定的高度会被 AutoSize 覆盖，
            // 造成多行文字相互重叠（真实 PowerPoint 侧栏里已复现）。
            foreach (var l in new[] { label1, label4, label5, label6, label7, label8, label9, lblConsoleStatus })
                l.AutoSize = false;

            // 窄侧栏下文字以省略号收尾，绝不越界压到相邻链接或卡片边框。
            foreach (var l in new[] { label4, label6, label7, label8, lblConsoleStatus })
                l.AutoEllipsis = true;

            // 精简侧栏说明：详细用法移交专门的编辑窗口，侧栏只给一句提示。
            label4.Text = AddinL10n.T(
                "输入网址点【添加网页】，或直接用下方按钮插入完整 HTML 页面。",
                "Enter a URL and click Add Web Page, or insert a full HTML page below.");

            // 卡片只创建一次，重排时复用；避免拖动宽度时反复创建/销毁 Region。
            for (int i = 0; i < _cards.Length; i++)
            {
                var caption = new Label
                {
                    AutoSize = false,
                    AutoEllipsis = true,
                    BackColor = Color.Transparent,
                    ForeColor = IosTheme.Text,
                    Font = IosTheme.UiFont(10F, FontStyle.Bold),
                    Height = 20
                };
                var card = new IosCard { Visible = false };
                card.Controls.Add(caption);
                Controls.Add(card);
                card.SendToBack();
                _cards[i] = card;
                _cardCaptions[i] = caption;
            }
            if (components == null) components = new System.ComponentModel.Container();
            components.Add(_resizeTimer);

            // 拖动侧栏时 Resize 会高频触发，合并为一次延迟重排（宽度没变则忽略）。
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

        /// <summary>
        /// 按当前侧栏宽度重排为 iOS 风格分组卡片。按钮高度由实际文字测量结果决定，
        /// 窄侧栏出现两行/三行文字时自动增高；所有控件左右边距随宽度自适应。
        /// 卡片对象复用、布局期间挂起自动布局，显著降低拖动宽度时的重绘开销。
        /// </summary>
        private void RelayoutPanel()
        {
            SuspendLayout();
            try
            {
                _lastLayoutWidth = ClientSize.Width;
                // 预留纵向滚动条宽度，避免内容多时右侧被滚动条盖住。
                int availW = Math.Max(60, ClientSize.Width - SystemInformation.VerticalScrollBarWidth);
                bool compact = availW < 190;
                int margin = compact ? 6 : 12;
                int cardW = Math.Max(70, availW - margin * 2);
                int padH = compact ? 6 : 12;
                int padTop = compact ? 8 : 10;
                int padBottom = compact ? 8 : 12;

                // 标题独占一行；二维码/符号链接按文字实际宽度分配列宽。
                // 极窄侧栏放不下两列时自动改为上下两行，避免链接互相覆盖或被裁切。
                float titleSize = compact ? 12F : 14F;
                if (Math.Abs(label5.Font.Size - titleSize) > 0.01F)
                    label5.Font = IosTheme.UiFont(titleSize, FontStyle.Bold);
                label5.Location = new Point(margin, 6);
                label5.Size = new Size(cardW, 28);
                int linkW = Math.Max(70, cardW / 2);
                int leftLinkW = Math.Min(linkW, TextWidth(label7.Text, label7.Font) + 10);
                int rightLinkW = Math.Min(linkW, TextWidth(label8.Text, label8.Font) + 10);
                label8.TextAlign = ContentAlignment.MiddleRight;
                int y;
                if (leftLinkW + rightLinkW + 12 > cardW)
                {
                    label8.TextAlign = ContentAlignment.MiddleLeft;
                    label7.SetBounds(margin, 36, Math.Min(cardW, Math.Max(60, leftLinkW)), 18);
                    label8.SetBounds(margin, 56, Math.Min(cardW, Math.Max(60, rightLinkW)), 18);
                    y = 82;
                }
                else
                {
                    label8.TextAlign = ContentAlignment.MiddleRight;
                    label7.SetBounds(margin, 38, leftLinkW, 18);
                    label8.SetBounds(margin + cardW - rightLinkW, 38, rightLinkW, 18);
                    y = 64;
                }

                // ---- 卡片 1：网址 / 本地文件 ----
                var c1 = SetupCard(0, AddinL10n.T("网页地址 / 本地文件", "Web address / local file"), y, cardW, margin, padH, padTop, padBottom);
                int x = margin + c1.Padding.Left;
                int innerW = Math.Max(80, cardW - c1.Padding.Left - c1.Padding.Right);
                int cy = y + TitleBottom(c1);

                label1.SetBounds(x, cy, innerW, 18);
                cy += 22;

                if (compact || innerW < 170)
                {
                    // 超窄侧栏：输入框与“选择文件”按钮改为上下两行，按钮不再被右边框裁掉。
                    txtUrl.SetBounds(x, cy, innerW, 24);
                    cy += 28;
                    btnBrowse.SetBounds(x, cy, innerW,
                        IosLayout.MeasureButtonHeight(btnBrowse.Text, btnBrowse.Font, innerW, 26));
                    cy += btnBrowse.Height + 6;
                }
                else
                {
                    int browseW = 72;
                    txtUrl.SetBounds(x, cy, Math.Max(60, innerW - browseW - 8), 24);
                    btnBrowse.SetBounds(x + innerW - browseW, cy, browseW, 24);
                    cy += 30;
                }

                string relText = compact
                    ? AddinL10n.T("相对路径", "Relative path")
                    : AddinL10n.T("此为相对路径", "Use relative path");
                if (chkRelativePath.Text != relText) chkRelativePath.Text = relText;
                chkRelativePath.SetBounds(x, cy, innerW, 20);
                cy += 26;

                btnAdd.SetBounds(x, cy, innerW,
                    IosLayout.MeasureButtonHeight(btnAdd.Text, btnAdd.Font, innerW, 30));
                cy += btnAdd.Height + 6;
                FinishCard(c1, cy - y);
                y = NextY(c1, y, 10);

                // ---- 卡片 2：网页全文 ----
                var c2 = SetupCard(1, AddinL10n.T("网页全文", "Full web page"), y, cardW, margin, padH, padTop, padBottom);
                x = margin + c2.Padding.Left;
                innerW = Math.Max(80, cardW - c2.Padding.Left - c2.Padding.Right);
                cy = y + TitleBottom(c2);

                label4.SetBounds(x, cy, innerW,
                    IosLayout.MeasureLabelHeight(label4.Text, label4.Font, innerW, 34));
                cy += label4.Height + 8;

                _btnAddCode.SetBounds(x, cy, innerW,
                    IosLayout.MeasureButtonHeight(_btnAddCode.Text, _btnAddCode.Font, innerW, 32));
                cy += _btnAddCode.Height + 8;
                _btnEditCode.SetBounds(x, cy, innerW,
                    IosLayout.MeasureButtonHeight(_btnEditCode.Text, _btnEditCode.Font, innerW, 32));
                cy += _btnEditCode.Height + 6;
                FinishCard(c2, cy - y);
                y = NextY(c2, y, 10);

                // ---- 卡片 3：运行时 / 控制台 ----
                var c3 = SetupCard(2, AddinL10n.T("运行时与控制台", "Runtime & console"), y, cardW, margin, padH, padTop, padBottom);
                x = margin + c3.Padding.Left;
                innerW = Math.Max(80, cardW - c3.Padding.Left - c3.Padding.Right);
                cy = y + TitleBottom(c3);

                // “初始化 WEB 控制台”与“有 bug？”按实际文字宽度分行/同行；
                // 窄侧栏不再让两行文字叠在一起。
                int bugW = Math.Min(innerW, Math.Max(46, TextWidth(label9.Text, label9.Font) + 8));
                int statusLinkW = innerW - bugW - 8;
                if (statusLinkW < TextWidth(label6.Text, label6.Font) + 4)
                {
                    int h6 = IosLayout.MeasureLabelHeight(label6.Text, label6.Font, innerW, 18);
                    label6.SetBounds(x, cy, innerW, h6);
                    cy += h6 + 4;
                    label9.SetBounds(x + innerW - bugW, cy, bugW, 18);
                    cy += 22;
                }
                else
                {
                    label6.SetBounds(x, cy, statusLinkW, 18);
                    label9.SetBounds(x + innerW - bugW, cy, bugW, 18);
                    cy += 22;
                }

                _btnWebView2Settings.SetBounds(x, cy, innerW,
                    IosLayout.MeasureButtonHeight(_btnWebView2Settings.Text, _btnWebView2Settings.Font, innerW, 30));
                cy += _btnWebView2Settings.Height + 8;

                _lblRuntimeStatus.SetBounds(x, cy, innerW,
                    IosLayout.MeasureLabelHeight(_lblRuntimeStatus.Text, _lblRuntimeStatus.Font, innerW, 18));
                cy += _lblRuntimeStatus.Height + 8;

                btnToggleConsole.SetBounds(x, cy, innerW,
                    IosLayout.MeasureButtonHeight(btnToggleConsole.Text, btnToggleConsole.Font, innerW, 30));
                cy += btnToggleConsole.Height + 8;

                lblConsoleStatus.SetBounds(x, cy, innerW,
                    IosLayout.MeasureLabelHeight(lblConsoleStatus.Text, lblConsoleStatus.Font, innerW, 32));
                cy += lblConsoleStatus.Height + 6;
                FinishCard(c3, cy - y);
                y = NextY(c3, y, 10);

                // ---- 卡片 4：二维码（仅在控制台开启时显示，隐藏而非销毁） ----
                if (qrCodePictureBox.Visible)
                {
                    var c4 = SetupCard(3, AddinL10n.T("控制台二维码", "Console QR code"), y, cardW, margin, padH, padTop, padBottom);
                    int qrW = Math.Max(80, cardW - c4.Padding.Left - c4.Padding.Right);
                    int qrH = Math.Min(220, Math.Max(120, qrW));
                    qrCodePictureBox.SetBounds(margin + c4.Padding.Left, y + TitleBottom(c4), qrW, qrH);
                    FinishCard(c4, TitleBottom(c4) + qrH);
                }
                else
                {
                    _cards[3].Visible = false;
                }

                // 旧版遗留的宽高输入框已不再使用，且已从可视布局移除。
                foreach (var c in new Control[] { label2, label3, numWidth, numHeight })
                    c.Visible = false;
            }
            finally
            {
                // 一次性提交所有布局变更，代替每个 SetBounds 触发一次布局。
                ResumeLayout(true);
            }
        }

        /// <summary>复用已创建的卡片，仅更新标题与几何，避免反复创建 Region/GDI 对象。</summary>
        private IosCard SetupCard(int index, string title, int top, int width, int margin,
            int padH, int padTop, int padBottom)
        {
            var card = _cards[index];
            var caption = _cardCaptions[index];
            if (caption.Text != title) caption.Text = title;
            if (card.Padding.Left != padH || card.Padding.Top != padTop || card.Padding.Right != padH ||
                card.Padding.Bottom != padBottom)
                card.Padding = new Padding(padH, padTop, padH, padBottom);
            int capW = Math.Max(30, width - padH * 2);
            if (caption.Width != capW) caption.Width = capW;
            if (caption.Left != padH) caption.Left = padH;
            if (caption.Top != padTop) caption.Top = padTop;
            if (card.Left != margin || card.Top != top) card.Location = new Point(margin, top);
            if (card.Width != width) card.Width = width;
            if (!card.Visible) card.Visible = true;
            return card;
        }

        /// <summary>单行文字的实际像素宽度，用于窄侧栏的同行/分行决策。</summary>
        private static int TextWidth(string text, Font font)
        {
            if (string.IsNullOrEmpty(text) || font == null) return 0;
            try { return TextRenderer.MeasureText(text, font).Width; }
            catch { return 0; }
        }

        private static int TitleBottom(IosCard card)
        {
            return card.Padding.Top + 24;
        }

        private static void FinishCard(IosCard card, int contentBottom)
        {
            card.Height = contentBottom + card.Padding.Bottom;
        }

        private static int NextY(IosCard card, int currentY, int gap)
        {
            return Math.Max(currentY + 100, card.Bottom + gap);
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
            catch { }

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
