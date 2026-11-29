using System;
using System.Drawing;
using System.Windows.Forms;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版打赏作者窗口：显示支付宝与微信收款二维码。
    /// 沿用便携版 iOS 视觉风格，窗口保持小巧，二维码足够扫码即可。
    /// </summary>
    public class DonateForm : Form
    {
        public DonateForm()
        {
            Text = "打赏作者";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            BackColor = Color.FromArgb(248, 250, 252);

            var title = new Label
            {
                Text = "感谢你的支持！金额随意，扫码即可打赏。",
                Location = new Point(10, 10),
                Size = new Size(410, 26),
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 10F, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42)
            };

            var alipayCard = MakeCard("支付宝收款", new Point(12, 42),
                PPTAddinCommon.DonateFormShared.LoadAlipay(), Color.FromArgb(15, 118, 110));
            var wechatCard = MakeCard("微信收款", new Point(222, 42),
                PPTAddinCommon.DonateFormShared.LoadWechat(), Color.FromArgb(22, 101, 52));

            var hint = new Label
            {
                Text = "本插件完全免费开源，你的鼓励是持续维护的动力。",
                Location = new Point(10, 266),
                Size = new Size(410, 22),
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei", 9F)
            };

            Controls.AddRange(new Control[] { title, alipayCard, wechatCard, hint });
            ClientSize = new Size(440, 296);
            PPTAddinCommon.AppIcon.ApplyTo(this);
        }

        private static Panel MakeCard(string caption, Point location, Image image, Color captionColor)
        {
            var card = new Panel
            {
                Location = location,
                Size = new Size(206, 218),
                BackColor = Color.White
            };
            var title = new Label
            {
                Text = caption,
                Location = new Point(8, 6),
                Size = new Size(190, 22),
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 9F, FontStyle.Bold),
                ForeColor = captionColor
            };
            var box = new PictureBox
            {
                Image = image,
                Location = new Point(13, 30),
                Size = new Size(180, 180),
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White
            };
            card.Controls.Add(title);
            card.Controls.Add(box);
            return card;
        }
    }
}
