using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    /// <summary>
    /// 打赏作者窗口：显示支付宝与微信收款二维码。窗口保持小巧，二维码足够扫码即可。
    /// VSTO 版使用经典 WinForms 样式（与任务窗格回退后的风格一致）。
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
            BackColor = Color.White;

            var title = new Label
            {
                Text = "感谢你的支持！金额随意，扫码即可打赏。",
                Location = new Point(10, 10),
                Size = new Size(410, 26),
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 10F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59)
            };

            var alipayTitle = MakeCaption("支付宝收款", new Point(15, 42));
            var wechatTitle = MakeCaption("微信收款", new Point(225, 42));

            var alipayBox = new PictureBox
            {
                Image = PPTAddinCommon.DonateFormShared.LoadAlipay(),
                Location = new Point(25, 68),
                Size = new Size(190, 190),
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White
            };
            var wechatBox = new PictureBox
            {
                Image = PPTAddinCommon.DonateFormShared.LoadWechat(),
                Location = new Point(235, 68),
                Size = new Size(190, 190),
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White
            };

            var hint = new Label
            {
                Text = "本插件完全免费开源，你的鼓励是持续维护的动力。",
                Location = new Point(10, 266),
                Size = new Size(410, 22),
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei", 9F)
            };

            Controls.AddRange(new Control[] { title, alipayTitle, wechatTitle, alipayBox, wechatBox, hint });
            ClientSize = new Size(440, 296);
            PPTAddinCommon.AppIcon.ApplyTo(this);
        }

        private static Label MakeCaption(string text, Point location)
        {
            return new Label
            {
                Text = text,
                Location = location,
                Size = new Size(190, 22),
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Microsoft YaHei", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(59, 130, 246)
            };
        }
    }
}
