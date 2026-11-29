using System;
using System.Drawing;
using System.Reflection;

namespace PPTAddinCommon
{
    /// <summary>
    /// 打赏二维码的共享加载逻辑：从程序集嵌入资源读取支付宝 / 微信收款图片。
    /// VSTO 版与便携版共用（与 AppUi.cs、WebKeyHandoff.cs 同样的源码链接方式）。
    /// 图片以 alipay.jpg / wechat.jpg 嵌入，逻辑名 PPTAddin.alipay.jpg / PPTAddin.wechat.jpg。
    /// </summary>
    internal static class DonateFormShared
    {
        internal static Image LoadAlipay()
        {
            return Load("PPTAddin.alipay.jpg");
        }

        internal static Image LoadWechat()
        {
            return Load("PPTAddin.wechat.jpg");
        }

        private static Image Load(string logicalName)
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (System.IO.Stream stream = asm.GetManifestResourceStream(logicalName))
                {
                    if (stream == null) return null;
                    // Image.FromStream 要求流在图像生命周期内保持打开；这里克隆为独立
                    // Bitmap 后再关闭资源流，避免打赏窗口绘制时偶发 GDI+ 参数错误。
                    using (Image source = Image.FromStream(stream))
                        return new Bitmap(source);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("加载打赏二维码失败: " + ex.Message);
                return null;
            }
        }
    }
}
