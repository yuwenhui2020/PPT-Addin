using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    /// <summary>
    /// 打赏作者窗口：显示支付宝与微信收款二维码。
    /// VSTO 版使用经典 WinForms 样式（与任务窗格回退后的风格一致）。
    /// 初始尺寸为旧版的 150%，可拖拽窗口边缘继续缩放，二维码等比跟随。
    /// </summary>
    public class DonateForm : Form
    {
        public DonateForm()
        {
            Text = "打赏作者";
            FormBorderStyle = FormBorderStyle.Sizable;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            KeyPreview = true;
            BackColor = Color.White;
            MinimumSize = new Size(430, 340);
            ClientSize = new Size(660, 444);

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.White
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 46F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 36F));

            var title = new Label
            {
                Dock = DockStyle.Fill,
                Text = "感谢你的支持！金额随意，扫码即可打赏。",
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 11F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59)
            };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(10, 2, 10, 2),
                BackColor = Color.White
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            grid.Controls.Add(MakeCard("支付宝收款",
                PPTAddinCommon.DonateFormShared.LoadAlipay(), Color.FromArgb(37, 99, 235)), 0, 0);
            grid.Controls.Add(MakeCard("微信收款",
                PPTAddinCommon.DonateFormShared.LoadWechat(), Color.FromArgb(22, 101, 52)), 1, 0);

            var hint = new Label
            {
                Dock = DockStyle.Fill,
                Text = "本插件完全免费开源，你的鼓励是持续维护的动力。拖拽窗口边缘可继续放大二维码。",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei", 9F)
            };

            root.Controls.Add(title, 0, 0);
            root.Controls.Add(grid, 0, 1);
            root.Controls.Add(hint, 0, 2);
            Controls.Add(root);
            PPTAddinCommon.AppIcon.ApplyTo(this);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape)
            {
                Close();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private static Panel MakeCard(string caption, Image image, Color captionColor)
        {
            var card = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(8, 4, 8, 6),
                Padding = new Padding(6, 6, 6, 6)
            };

            var box = new PictureBox
            {
                Dock = DockStyle.Fill,
                Image = image,
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White
            };
            if (image == null)
                box.Paint += (s, e) => PPTAddinCommon.DonateFormShared.DrawLoadError(e, box.ClientRectangle);

            var label = new Label
            {
                Dock = DockStyle.Top,
                Height = 34,
                Text = caption,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 10F, FontStyle.Bold),
                ForeColor = captionColor
            };

            card.Controls.Add(box);
            card.Controls.Add(label);
            return card;
        }
    }
}
