using System;
using System.Drawing;
using System.Windows.Forms;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版打赏作者窗口：显示支付宝与微信收款二维码。
    /// 沿用便携版 iOS 视觉风格；初始尺寸为旧版的 150%，可拖拽边缘缩放，二维码等比跟随。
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
            MinimumSize = new Size(430, 340);
            ClientSize = new Size(660, 444);
            PPTAddinCommon.IosTheme.StyleForm(this);

            var title = new Label
            {
                Dock = DockStyle.Top,
                Height = 46,
                Text = "感谢你的支持！金额随意，扫码即可打赏。",
                TextAlign = ContentAlignment.MiddleCenter,
                Font = PPTAddinCommon.IosTheme.UiFont(11F, FontStyle.Bold),
                ForeColor = PPTAddinCommon.IosTheme.Text
            };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(12, 2, 12, 2),
                BackColor = PPTAddinCommon.IosTheme.Background
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            grid.Controls.Add(MakeCard("支付宝收款",
                PPTAddinCommon.DonateFormShared.LoadAlipay(), Color.FromArgb(15, 118, 110)), 0, 0);
            grid.Controls.Add(MakeCard("微信收款",
                PPTAddinCommon.DonateFormShared.LoadWechat(), Color.FromArgb(22, 101, 52)), 1, 0);

            var hint = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 36,
                Text = "本插件完全免费开源，你的鼓励是持续维护的动力。拖拽窗口边缘可继续放大二维码。",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = PPTAddinCommon.IosTheme.Secondary,
                Font = PPTAddinCommon.IosTheme.UiFont(9F)
            };

            Controls.Add(grid);
            Controls.Add(title);
            Controls.Add(hint);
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

        private static PPTAddinCommon.IosCard MakeCard(string caption, Image image, Color captionColor)
        {
            var card = new PPTAddinCommon.IosCard
            {
                Dock = DockStyle.Fill,
                Radius = 14,
                Margin = new Padding(10, 4, 10, 6),
                Padding = new Padding(10, 8, 10, 10)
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
                Font = PPTAddinCommon.IosTheme.UiFont(10F, FontStyle.Bold),
                ForeColor = captionColor,
                BackColor = Color.Transparent
            };

            card.Controls.Add(box);
            card.Controls.Add(label);
            return card;
        }
    }
}
