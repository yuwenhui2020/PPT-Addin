using System;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版内部宿主桥。
    ///
    /// VSTO 版的 WebControl / WebBrowserForm 通过 Globals.ThisAddIn 访问
    /// PowerPoint 应用与覆盖层命中测试。便携版没有 VSTO 宿主，因此提供同名语义的
    /// 静态桥接：值由 MainForm 在 COM 连接成功后填入，使移植过来的代码保持原逻辑。
    /// </summary>
    internal static class PortableHost
    {
        public static PowerPoint.Application Application { get; set; }

        /// <summary>当前演示文稿所在目录，供内置 HTML 的 pptaddin.local 资源映射使用。</summary>
        public static string PresentationFolder { get; set; }

        /// <summary>屏幕坐标是否落在任一网页覆盖层内（避免点击网页时顺带翻页）。</summary>
        public static bool IsPointInsideOverlay(int x, int y)
        {
            try
            {
                MainForm form = MainForm.Instance;
                return form != null && form.IsPointInsideOverlay(x, y);
            }
            catch { return false; }
        }
    }
}
