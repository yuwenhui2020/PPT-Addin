using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PPTAddinCommon
{
    /// <summary>
    /// 放映网页的键盘接管：把方向键 / ESC / PageUp / PageDown / Home / End
    /// 这些“非输入性功能键”交回给 PowerPoint 放映窗口，从而让翻页笔、鼠标、
    /// 键盘翻页和 ESC 退出放映恢复正常；字符输入、空格、回车、Tab、退格、
    /// 输入法以及 Ctrl/Alt 组合键仍留给网页，保证网页可正常交互。
    ///
    /// 根因：WebView2 原生窗口一旦获得焦点，会吞掉所有按键，PowerPoint 放映
    /// 窗口收不到翻页键，只有演讲者视图的按钮（鼠标点击放映窗口）才能翻页。
    ///
    /// 实现要点：
    /// 1) 订阅 WebView2 的 AcceleratorKeyPressed —— 它在按键送达网页前同步触发，
    ///    只对“非字符键 / 带修饰键”触发；普通字符、空格、回车不会进入这里。
    /// 2) 用 KeyEventLParam 中的扫描码经 MapVirtualKey 还原虚拟键码（Win32 标准
    ///    键盘消息格式），避免依赖 CoreWebView2Key 的自定义枚举值。
    /// 3) 仅对白名单功能键设置 e.Handled = true 并原样 PostMessage 给放映窗口；
    ///    其余按键一律 e.Handled = false，完全交给网页。
    /// VSTO 版与便携版共用此逻辑（与 AppUi.cs 同样的源码链接方式）。
    /// </summary>
    internal static class WebKeyHandoff
    {
        // Windows 虚拟键码（与 PostMessage 的 wParam 一致）
        private const int VK_ESCAPE = 0x1B;
        private const int VK_PRIOR = 0x21;   // PageUp
        private const int VK_NEXT = 0x22;    // PageDown
        private const int VK_END = 0x23;
        private const int VK_HOME = 0x24;
        private const int VK_LEFT = 0x25;
        private const int VK_UP = 0x26;
        private const int VK_RIGHT = 0x27;
        private const int VK_DOWN = 0x28;

        private const uint WM_KEYDOWN = 0x0100;
        private const uint WM_KEYUP = 0x0101;
        private const uint WM_SYSKEYDOWN = 0x0104;
        private const uint WM_SYSKEYUP = 0x0105;

        private const uint MAPVK_VSC_TO_VK_EX = 3;

        [DllImport("user32.dll")]
        private static extern uint MapVirtualKey(uint uCode, uint uMapType);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hWnd);

        /// <summary>是否为需要交回放映窗口的导航 / 退出功能键。</summary>
        private static bool IsSlideshowKey(int vk)
        {
            switch (vk)
            {
                case VK_ESCAPE:
                case VK_PRIOR:
                case VK_NEXT:
                case VK_END:
                case VK_HOME:
                case VK_LEFT:
                case VK_UP:
                case VK_RIGHT:
                case VK_DOWN:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// 在 WebView2 初始化完成后调用：订阅控制器的 AcceleratorKeyPressed。
        /// WinForms 控件未公开该事件，控制器以私有字段 _coreWebView2Controller 持有，
        /// 故用反射取得；getSlideshowHwnd 每次按键时读取，避免使用过期句柄。
        /// log 可为 null。
        /// </summary>
        /// <summary>持有回调的实例，用作事件处理器目标，避免闭包委托类型不匹配。</summary>
        private sealed class KeyHandlerHolder
        {
            private readonly Func<IntPtr> _getHwnd;
            private readonly Action<string> _log;

            internal KeyHandlerHolder(Func<IntPtr> getHwnd, Action<string> log)
            {
                _getHwnd = getHwnd;
                _log = log;
            }

            internal void OnKey(object sender, CoreWebView2AcceleratorKeyPressedEventArgs e)
            {
                try
                {
                    IntPtr hwnd = _getHwnd();
                    bool handed = Handle(e, hwnd);
                    if (handed && _log != null)
                        _log("[按键交回PPT] " + e.KeyEventKind + " hwnd=" + hwnd.ToInt64().ToString("X")
                             + " lparam=0x" + e.KeyEventLParam.ToString("X"));
                }
                catch { }
            }
        }

        // 持有 handler 目标，防止被 GC 回收（事件委托自身也会持有，双重保险）。
        private static readonly System.Collections.Generic.List<KeyHandlerHolder> Holders =
            new System.Collections.Generic.List<KeyHandlerHolder>();

        internal static void Attach(WebView2 webView, Func<IntPtr> getSlideshowHwnd, Action<string> log)
        {
            if (webView == null) return;
            try
            {
                object controller = null;
                FieldInfo field = typeof(WebView2).GetField("_coreWebView2Controller",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                if (field != null)
                    controller = field.GetValue(webView);

                if (controller == null)
                {
                    if (log != null) log("[按键接管] 未取到控制器字段，订阅失败");
                    return;
                }

                EventInfo evt = controller.GetType().GetEvent("AcceleratorKeyPressed");
                if (evt == null)
                {
                    if (log != null) log("[按键接管] 未找到 AcceleratorKeyPressed 事件");
                    return;
                }

                // 事件类型是 EventHandler<CoreWebView2AcceleratorKeyPressedEventArgs>，
                // 必须用 Delegate.CreateDelegate 生成完全匹配的委托，否则 AddEventHandler 抛异常。
                var holder = new KeyHandlerHolder(getSlideshowHwnd, log);
                MethodInfo method = typeof(KeyHandlerHolder).GetMethod("OnKey",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                Delegate handler = Delegate.CreateDelegate(evt.EventHandlerType, holder, method);
                evt.AddEventHandler(controller, handler);
                Holders.Add(holder);
                if (log != null) log("[按键接管] 订阅成功");
            }
            catch (Exception ex)
            {
                if (log != null) log("[按键接管] 订阅失败: " + ex.Message);
            }
        }

        /// <summary>
        /// 处理一次 AcceleratorKeyPressed 事件。
        /// 返回 true 表示该键已被接管（交回 PPT），调用方应记录日志。
        /// slideshowHwnd 为覆盖层所依附的放映窗口句柄（WebBrowserForm.OwnerHwnd）。
        /// </summary>
        internal static bool Handle(CoreWebView2AcceleratorKeyPressedEventArgs e, IntPtr slideshowHwnd)
        {
            if (e == null) return false;

            // KeyEventLParam 是标准 WM_KEYDOWN/WM_KEYUP 的 lParam：
            //   bit 16..23 为扫描码；bit 24 为扩展键标志；bit 31 为抬键标志。
            long raw = e.KeyEventLParam;
            int lp = unchecked((int)raw);
            int scanCode = (lp >> 16) & 0xFF;
            int vk = (int)MapVirtualKey((uint)scanCode, MAPVK_VSC_TO_VK_EX);

            // 字符键、空格、回车、Tab、退格等不在白名单，直接留给网页。
            if (!IsSlideshowKey(vk)) return false;

            // 尽早声明已处理，阻止网页滚动 / 响应这些按键。
            e.Handled = true;

            // 放映窗口已关闭或句柄无效时不再转发（避免投递到错误窗口）。
            if (slideshowHwnd == IntPtr.Zero || !IsWindow(slideshowHwnd)) return true;

            // 按原始事件类型保持 keydown/keyup 与 system 标志一致。
            uint msg;
            switch (e.KeyEventKind)
            {
                case CoreWebView2KeyEventKind.SystemKeyDown: msg = WM_SYSKEYDOWN; break;
                case CoreWebView2KeyEventKind.SystemKeyUp: msg = WM_SYSKEYUP; break;
                case CoreWebView2KeyEventKind.KeyUp: msg = WM_KEYUP; break;
                default: msg = WM_KEYDOWN; break;
            }

            try
            {
                // lParam 原样转发，保留扫描码 / 扩展键 / 转换状态，PowerPoint 才能正确识别。
                PostMessage(slideshowHwnd, msg, (IntPtr)vk, (IntPtr)raw);
            }
            catch
            {
                // 转发失败不应影响放映；按键已被吞掉，用户仍可用演讲者视图按钮翻页。
            }
            return true;
        }
    }
}
