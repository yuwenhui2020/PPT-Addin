using QRCoder;
using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using static System.ActivationContext;

namespace PowerPointAddIn
{
    public partial class WebViewPanel : UserControl
    {
        public event Action<string, int, int> AddWebViewRequested;
        private bool _consoleEnabled = false;
        private string _consoleUrl = "";
        private Button _btnEditCode;
        private Button _btnAddCode;
        private Button _btnWebView2Settings;
        private Label _lblRuntimeStatus;
        public WebViewPanel()
        {
            InitializeComponent();
            // 代码方式新增按钮，避免改动设计器生成的坐标布局。
            _btnEditCode = new Button
            {
                Location = new Point(15, 175),
                Size = new Size(247, 28),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                UseVisualStyleBackColor = true
            };
            _btnEditCode.Click += (s, e) => Globals.ThisAddIn.EditSelectedWebViewCode();
            Controls.Add(_btnEditCode);

            _btnAddCode = new Button
            {
                Location = new Point(15, 209),
                Size = new Size(247, 28),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                UseVisualStyleBackColor = true
            };
            _btnAddCode.Click += (s, e) => Globals.ThisAddIn.AddWebViewCode();
            Controls.Add(_btnAddCode);

            // WebView2 运行时设置：系统 / 用户自定义固定版目录。
            // 放映一次后本面板与设置窗体都会显示"生效 / 回退系统保底"的结果。
            _btnWebView2Settings = new Button
            {
                Location = new Point(15, 256),
                Size = new Size(247, 28),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                UseVisualStyleBackColor = true
            };
            _btnWebView2Settings.Click += (s, e) =>
            {
                using (var form = new WebView2SettingsForm())
                    form.ShowDialog(this);
                RefreshRuntimeStatus();
            };
            Controls.Add(_btnWebView2Settings);

            _lblRuntimeStatus = new Label
            {
                Location = new Point(15, 287),
                Size = new Size(247, 19),
                AutoEllipsis = true,
                ForeColor = Color.MediumBlue
            };
            Controls.Add(_lblRuntimeStatus);

            RelayoutPanel();
            UpdateConsoleStatus();
            RefreshRuntimeStatus();
        }

        /// <summary>
        /// 重新排布任务窗格：输入框 → 网址/本地文件 → 网页全文 → 代码编辑 →
        /// 控制台/运行时状态 → 二维码。避免旧设计器的绝对坐标互相遮挡，
        /// 并把“插入网页全文”放在与“添加网页”相邻的显眼位置。
        /// </summary>
        private void RelayoutPanel()
        {
            const int left = 12;
            const int width = 250;

            label5.Location = new Point(left, 12);
            label7.Location = new Point(112, 16);
            label8.Location = new Point(112, 36);

            label1.Location = new Point(left, 62);
            txtUrl.Location = new Point(left, 82);
            txtUrl.Size = new Size(width - 76, 23);

            chkRelativePath.Location = new Point(left, 112);
            btnBrowse.Location = new Point(left + width - 72, 110);
            btnBrowse.Size = new Size(72, 24);

            btnAdd.Location = new Point(left, 140);
            btnAdd.Size = new Size(width, 28);

            label4.AutoSize = false;
            label4.Location = new Point(left, 176);
            label4.Size = new Size(width, 62);
            label4.Text = AddinL10n.T(
                "添加网页：输入 http(s)/file 网址，或点“选择文件”使用本地 HTML。内置网页全文请点下方按钮。",
                "Add web page: enter an http(s)/file URL, or pick a local HTML file. Use the button below to embed full HTML.");

            _btnAddCode.Location = new Point(left, 244);
            _btnAddCode.Size = new Size(width, 30);
            _btnEditCode.Location = new Point(left, 278);
            _btnEditCode.Size = new Size(width, 30);

            label6.Location = new Point(left, 320);
            label9.Location = new Point(left + width - 50, 320);
            _btnWebView2Settings.Location = new Point(left, 342);
            _btnWebView2Settings.Size = new Size(width, 28);

            _lblRuntimeStatus.Location = new Point(left, 376);
            _lblRuntimeStatus.Size = new Size(width, 38);
            _lblRuntimeStatus.AutoEllipsis = false;

            btnToggleConsole.Location = new Point(left, 420);
            btnToggleConsole.Size = new Size(width, 28);
            lblConsoleStatus.AutoSize = false;
            lblConsoleStatus.Location = new Point(left, 454);
            lblConsoleStatus.Size = new Size(width, 76);
            qrCodePictureBox.Location = new Point(left, 536);
            qrCodePictureBox.Size = new Size(width, 190);

            // 旧版本遗留的宽高输入框已不再使用（占位符在幻灯片上直接拖动缩放）。
            foreach (var c in new Control[] { label2, label3, numWidth, numHeight })
                c.Visible = false;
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

        /// <summary>放映开始/结束后由 ThisAddIn 调用，刷新一行运行时结果摘要。</summary>
        public void RefreshRuntimeStatus()
        {
            if (_lblRuntimeStatus == null || _lblRuntimeStatus.IsDisposed) return;
            _lblRuntimeStatus.Text = WebView2RuntimeSettings.DescribeShort(AddinL10n.IsChinese);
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

                    // 修复资源泄漏：重复开关控制台会不断生成新 Bitmap，
                    // 旧的 Image 若不先 Dispose，会累积 GDI 句柄最终导致界面异常。
                    var oldImage = qrCodePictureBox.Image;
                    qrCodePictureBox.Image = qrCodeImage;
                    if (oldImage != null && !ReferenceEquals(oldImage, qrCodeImage))
                    {
                        oldImage.Dispose();
                    }
                    qrCodePictureBox.Visible = true;
                }
                catch (Exception ex)
                {
                    qrCodePictureBox.Visible = false;
                    MessageBox.Show($"生成二维码失败: {ex.Message}");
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
            // 如果勾选了相对路径且是file协议
            if (chkRelativePath.Checked && url.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                // 关键修复：不再“当场”把相对路径解析成绝对路径存储（那等于存了绝对路径，
                // 移动 PPT 后会失效）。改为存储“相对于 PPT 所在目录”的相对路径串，
                // 由 ThisAddIn 在放映/显示时按“当前 PPT 目录”实时解析为绝对 file URI。
                string relativeUrl = Globals.ThisAddIn.MakeRelativeWebViewUrl(url);
                if (relativeUrl != null)
                {
                    url = relativeUrl;
                }
                else
                {
                    // 无法转相对：两种可能，都必须分别处理，绝不能落到同一句
                    // Path.Combine(pptPath, fileName) —— PPT 未保存时 pptPath 为空串，
                    // Path.Combine 会抛 ArgumentException 直接导致添加失败。
                    string pptPath = Globals.ThisAddIn.Application.ActivePresentation.Path;
                    string fileName = Path.GetFileName(new Uri(url).LocalPath);

                    if (string.IsNullOrEmpty(pptPath))
                    {
                        // PPT 尚未保存：没有目录可作为相对基准，
                        // 保留用户原本选择的“绝对路径”（而非拼接出一个无效路径）。
                        MessageBox.Show("相对路径功能需要先把 PPT 保存到磁盘。\n\n" +
                            "本次已保留您选择的绝对路径；保存 PPT 后请重新添加网页以启用相对路径。",
                            "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        // url 保持原样（绝对路径）
                    }
                    else
                    {
                        // 网页不在 PPT 目录内：按需求只能接受同目录文件，故退回绝对路径
                        MessageBox.Show("所选网页不在 PPT 所在目录内，无法使用相对路径。\n已改用绝对路径，移动后可能失效。",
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

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // 使用绝对路径
                    txtUrl.Text = new Uri(openFileDialog.FileName).AbsoluteUri;
                }
            }
        }
        private void label1_Click(object sender, EventArgs e)
        {

        }
        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void lblConsoleStatus_Click(object sender, EventArgs e)
        {
            if (_consoleEnabled)
            {
            System.Diagnostics.Process.Start( _consoleUrl);
            }
        }

        private void qrCodePictureBox_Click(object sender, EventArgs e)
        {
            if (_consoleEnabled)
            {
                System.Diagnostics.Process.Start(_consoleUrl);
            }
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {

            
        }

        private void label6_Click(object sender, EventArgs e)
        {
            // 配置 URL 保留项 + 防火墙：统一走 WebControl 的“最多一次提权”流程，
            // 不再按端口逐个提权（原实现会弹 3 次 UAC）。
            if (WebControl.EnsureNetworkAccess())
            {
                MessageBox.Show("已配置网络访问（URL 保留项 / 防火墙）。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {
            Globals.ThisAddIn.ToggleQRCodePanel();
        }

        private void label8_Click(object sender, EventArgs e)
        {
            Globals.ThisAddIn.ToggleSymbolPanel();
        }

        private void label9_Click(object sender, EventArgs e)
        {
            ContactForm contactForm = new ContactForm();
            contactForm.ShowDialog();
        }
    }
}