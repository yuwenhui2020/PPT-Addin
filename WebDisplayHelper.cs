using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.WinForms;

namespace PPTAddinCommon
{
    /// <summary>
    /// 多显示器 / 多 DPI 的共用几何辅助。VSTO 与便携版都以源码链接方式引用本文件。
    ///
    /// 为什么不能继续用 Screen.Bounds / Screen.FromPoint / SystemInformation.VirtualScreen：
    /// 这些 WinForms API 的返回值受进程 DPI 感知模式影响；插件进程（PowerPoint/WPS）
    /// 可能是系统级感知，此时它们给出的是虚拟化坐标，而 GetWindowRect / ClientToScreen
    /// 给出的是物理像素，两套坐标混用会在混合 DPI 的副屏上产生几十到几百像素偏移。
    /// 本模块统一改用 Win32 的原始物理像素 API，并在识别放映大屏时把物理面积按 DPI
    /// 归一化，避免“高 DPI 小窗口的物理面积超过低 DPI 大屏”导致主次窗口颠倒。
    /// </summary>
    internal static class WebDisplayHelper
    {
        private const uint MONITOR_DEFAULTTONEAREST = 0x00000002;
        private const int MDT_EFFECTIVE_DPI = 0;
        private const int SM_XVIRTUALSCREEN = 76;
        private const int SM_YVIRTUALSCREEN = 77;
        private const int SM_CXVIRTUALSCREEN = 78;
        private const int SM_CYVIRTUALSCREEN = 79;

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

        [DllImport("user32.dll")]
        private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO info);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);

        [DllImport("user32.dll")]
        private static extern bool GetClientRect(IntPtr hwnd, out RECT rect);

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool GetDpiForMonitor(IntPtr hMonitor, int dpiType, out uint dpiX, out uint dpiY);

        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int nIndex);

        internal struct DisplayInfo
        {
            public Rectangle Bounds;
            public uint DpiX;
            public uint DpiY;
        }

        /// <summary>取得窗口所在显示器的物理像素边界与有效 DPI。</summary>
        internal static DisplayInfo GetDisplayInfo(IntPtr hwnd)
        {
            DisplayInfo info = new DisplayInfo();
            info.Bounds = Rectangle.Empty;
            info.DpiX = 96;
            info.DpiY = 96;
            try
            {
                IntPtr monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
                if (monitor == IntPtr.Zero) return info;

                MONITORINFO mi = new MONITORINFO();
                mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
                if (GetMonitorInfo(monitor, ref mi))
                {
                    info.Bounds = Rectangle.FromLTRB(
                        mi.rcMonitor.Left, mi.rcMonitor.Top, mi.rcMonitor.Right, mi.rcMonitor.Bottom);
                }

                uint dx, dy;
                if (GetDpiForMonitor(monitor, MDT_EFFECTIVE_DPI, out dx, out dy) && dx > 0 && dy > 0)
                {
                    info.DpiX = dx;
                    info.DpiY = dy;
                }
            }
            catch { }
            return info;
        }

        /// <summary>取得窗口自身生效的 DPI；Win7 上 API 不存在时回退到显示器 DPI。</summary>
        internal static uint GetWindowDpi(IntPtr hwnd)
        {
            try
            {
                uint dpi = GetDpiForWindow(hwnd);
                if (dpi >= 96) return dpi;
            }
            catch { }
            return GetDisplayInfo(hwnd).DpiX;
        }

        /// <summary>真实虚拟桌面（物理像素，支持负坐标的副屏）。</summary>
        internal static Rectangle GetVirtualScreenBounds()
        {
            try
            {
                return new Rectangle(
                    GetSystemMetrics(SM_XVIRTUALSCREEN),
                    GetSystemMetrics(SM_YVIRTUALSCREEN),
                    GetSystemMetrics(SM_CXVIRTUALSCREEN),
                    GetSystemMetrics(SM_CYVIRTUALSCREEN));
            }
            catch
            {
                return System.Windows.Forms.SystemInformation.VirtualScreen;
            }
        }

        /// <summary>
        /// 识别放映大屏与演讲者视图窗口。
        /// 优先选“覆盖所在显示器 85% 以上”的全屏窗口；其余按 DPI 归一化后的客户区面积排序。
        /// 这样在 100% + 150% 混合 DPI 的双屏上，不会把演讲者视图误当成大屏。
        /// </summary>
        internal static void PickSlideshowWindows(IList<IntPtr> candidates,
            out IntPtr main, out IntPtr presenter)
        {
            main = IntPtr.Zero;
            presenter = IntPtr.Zero;
            if (candidates == null || candidates.Count == 0) return;

            var scored = new List<KeyValuePair<IntPtr, double>>();
            foreach (IntPtr hwnd in candidates)
            {
                if (hwnd == IntPtr.Zero) continue;
                double score = 0;
                try
                {
                    RECT wr;
                    if (!GetWindowRect(hwnd, out wr)) continue;

                    DisplayInfo display = GetDisplayInfo(hwnd);
                    double monitorArea = (double)Math.Max(1, display.Bounds.Width) *
                                         Math.Max(1, display.Bounds.Height);
                    Rectangle window = Rectangle.FromLTRB(wr.Left, wr.Top, wr.Right, wr.Bottom);
                    Rectangle overlap = Rectangle.Intersect(window, display.Bounds);
                    double coverage = overlap.IsEmpty
                        ? 0
                        : (double)overlap.Width * overlap.Height / monitorArea;

                    RECT cr;
                    double clientArea = GetClientRect(hwnd, out cr)
                        ? (double)Math.Max(0, cr.Right - cr.Left) * Math.Max(0, cr.Bottom - cr.Top)
                        : (double)Math.Max(0, wr.Right - wr.Left) * Math.Max(0, wr.Bottom - wr.Top);
                    double scale = display.DpiX / 96.0;
                    double normalized = clientArea / Math.Max(0.25, scale * scale);
                    score = normalized * (coverage >= 0.85 ? 10.0 : 1.0);
                }
                catch { score = 0; }
                scored.Add(new KeyValuePair<IntPtr, double>(hwnd, score));
            }

            scored.Sort((a, b) => b.Value.CompareTo(a.Value));
            if (scored.Count > 0) main = scored[0].Key;
            if (scored.Count > 1) presenter = scored[1].Key;
        }

        /// <summary>反射取得 WebView2 的控制器（WinForms 控件未公开该属性）。</summary>
        internal static object GetController(WebView2 webView)
        {
            if (webView == null) return null;
            try
            {
                FieldInfo field = typeof(WebView2).GetField("_coreWebView2Controller",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                return field == null ? null : field.GetValue(webView);
            }
            catch { return null; }
        }

        /// <summary>
        /// 覆盖层被拖到不同 DPI 的显示器后，通知 Chromium 重新计算设备缩放并刷新布局。
        /// lastDpi 为调用方保存的上一次 DPI；DPI 未变化时不做任何操作，避免每 200ms 抖动。
        /// </summary>
        internal static bool RefreshWebViewDpi(WebView2 webView, IntPtr hwnd, ref uint lastDpi)
        {
            uint dpi = GetWindowDpi(hwnd);
            if (dpi == 0 || (lastDpi != 0 && dpi == lastDpi)) return false;
            lastDpi = dpi;
            try
            {
                object controller = GetController(webView);
                if (controller == null) return false;

                MethodInfo notify = controller.GetType().GetMethod("NotifyParentWindowPositionChanged");
                if (notify != null) notify.Invoke(controller, null);

                PropertyInfo bounds = controller.GetType().GetProperty("Bounds");
                if (bounds != null)
                {
                    object value = bounds.GetValue(controller, null);
                    if (value != null) bounds.SetValue(controller, value, null);
                }
                return true;
            }
            catch { return false; }
        }
    }
}
