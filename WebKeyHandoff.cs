using System;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PPTAddinCommon
{
    /// <summary>
    /// 放映网页的输入聚焦接管（VSTO 与便携版共用）。
    ///
    /// 策略：
    /// 1) ESC 与四个方向键 —— 无论网页是否有输入焦点，一律交回 PowerPoint 放映窗口，
    ///    保证退出放映、键盘/翻页笔翻页始终可用。
    /// 2) PageUp / PageDown / Home / End —— 网页正处于文本输入焦点（input/textarea/
    ///    contenteditable）时留给网页滚动/编辑；否则交回 PPT，兼容发送 PageUp/PageDown
    ///    的翻页笔。
    /// 3) 字符、空格、回车、Tab、退格、输入法组合 —— 一律留给网页。
    ///
    /// ==== 关键修复（失焦翻页）====
    /// 旧实现用 PostMessage 把按键投递到 screenClass 放映窗口。但真机决定性实验证明：
    /// 当放映窗口【不在前台】时（真实用户点击网页后，WebView2 持有键盘焦点、放映窗口失焦），
    /// PowerPoint 会忽略 PostMessage 的 WM_KEYDOWN，页码纹丝不动 —— 这正是“方向键既没进
    /// 网页也没进 PPT”的根因。之前的验证脚本每次按键前都强制 activate(show)，恰好掩盖了它。
    ///
    /// 新实现优先调用 PowerPoint COM 的 SlideShowView 方法（Next/Previous/First/Last/Exit）：
    ///   - 不依赖放映窗口是否在前台；
    ///   - 不抢走网页焦点（网页仍可继续输入字符）；
    ///   - 真机验证失焦下 Next/Previous/First/Last/Exit 全部有效。
    /// PostMessage 仅作为 COM 不可用时的兜底。
    ///
    /// 只在 WebView2 获得焦点时才会收到 AcceleratorKeyPressed；焦点在放映窗口时按键本就
    /// 直接进入 PPT，因此 COM 交回与 PPT 原生处理天然互斥，不会重复翻页。
    /// COM 动作只在 KeyDown 触发一次，KeyUp 只吞键不翻页，避免翻两页。
    /// </summary>
    internal static class WebKeyHandoff
    {
        internal const int VK_ESCAPE = 0x1B;
        internal const int VK_PRIOR = 0x21;   // PageUp
        internal const int VK_NEXT = 0x22;    // PageDown
        internal const int VK_END = 0x23;
        internal const int VK_HOME = 0x24;
        internal const int VK_LEFT = 0x25;
        internal const int VK_UP = 0x26;
        internal const int VK_RIGHT = 0x27;
        internal const int VK_DOWN = 0x28;

        private const uint WM_KEYDOWN = 0x0100;
        private const uint WM_KEYUP = 0x0101;
        private const uint WM_SYSKEYDOWN = 0x0104;
        private const uint WM_SYSKEYUP = 0x0105;

        private const uint MAPVK_VSC_TO_VK_EX = 3;
        private const uint MAPVK_VK_TO_VSC = 0;
        private const int GA_ROOT = 2;

        /// <summary>
        /// 宿主提供的“放映动作”回调：输入虚拟键码，执行对应的 PowerPoint COM 翻页/退出，
        /// 返回 true 表示执行成功。VSTO 用 Globals.ThisAddIn.Application，便携版用
        /// PortableHost.Application。返回 false 时降级到 PostMessage。
        /// </summary>
        internal delegate bool SlideShowAction(int vk);

        // 注入到每个网页：上报当前 activeElement 是否为文本输入控件。
        private const string FocusScript = @"
(function () {
    if (window.__pptaddinFocusBridgeInstalled) return;
    window.__pptaddinFocusBridgeInstalled = true;
    function isEditing(el) {
        if (!el) return false;
        var tag = String(el.tagName || '').toUpperCase();
        return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || el.isContentEditable === true;
    }
    function report() {
        try {
            if (window.chrome && window.chrome.webview) {
                window.chrome.webview.postMessage({ type: 'pptaddin-focus', editing: isEditing(document.activeElement) });
            }
        } catch (e) { }
    }
    document.addEventListener('focusin', report, true);
    document.addEventListener('focusout', function () { setTimeout(report, 0); }, true);
    document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape' || e.key === 'Tab') setTimeout(report, 0);
    }, true);
    report();
})();";

        [DllImport("user32.dll")]
        private static extern uint MapVirtualKey(uint uCode, uint uMapType);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        /// <summary>
        /// 解析真正承载放映画面的窗口（类名 screenClass）。COM 成功时不会走到这里，
        /// 仅供 PostMessage 兜底路径使用。
        /// </summary>
        private static IntPtr ResolveSlideshowWindow(IntPtr hint, Action<string> log)
        {
            IntPtr best = IntPtr.Zero;
            long bestArea = 0;
            try
            {
                EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
                {
                    if (!IsWindowVisible(hWnd) || !IsScreenClass(hWnd)) return true;
                    RECT r;
                    if (!GetWindowRect(hWnd, out r)) return true;
                    long area = (long)Math.Max(0, r.Right - r.Left) * Math.Max(0, r.Bottom - r.Top);
                    if (area > bestArea) { bestArea = area; best = hWnd; }
                    return true;
                }, IntPtr.Zero);
            }
            catch (Exception ex)
            {
                if (log != null) log("[按键接管] 枚举放映窗口失败: " + ex.Message);
            }
            if (best != IntPtr.Zero) return best;

            if (hint != IntPtr.Zero && IsWindow(hint))
            {
                if (IsScreenClass(hint)) return hint;
                IntPtr root = GetAncestor(hint, GA_ROOT);
                if (root != IntPtr.Zero && IsScreenClass(root)) return root;
            }
            return IntPtr.Zero;
        }

        private static bool IsScreenClass(IntPtr hWnd)
        {
            try
            {
                StringBuilder sb = new StringBuilder(64);
                GetClassName(hWnd, sb, sb.Capacity);
                return string.Equals(sb.ToString(), "screenClass", StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        /// <summary>
        /// 重建标准 WM_KEYDOWN/WM_KEYUP 的 lParam（PostMessage 兜底路径用）。
        /// </summary>
        private static IntPtr BuildKeyLParam(int vk, bool keyUp)
        {
            uint scan = MapVirtualKey((uint)vk, MAPVK_VK_TO_VSC);
            bool extended = vk == VK_LEFT || vk == VK_UP || vk == VK_RIGHT || vk == VK_DOWN ||
                            vk == VK_PRIOR || vk == VK_NEXT || vk == VK_HOME || vk == VK_END;
            uint lp = 1u | (scan << 16);
            if (extended) lp |= 0x01000000u;
            if (keyUp) lp |= 0xC0000000u;
            return new IntPtr(unchecked((int)lp));
        }

        /// <summary>每个 WebView2 实例独立的按键状态（是否有文本输入焦点）。</summary>
        private sealed class KeyState
        {
            internal bool Editing;
        }

        private static readonly ConditionalWeakTable<WebView2, KeyState> States =
            new ConditionalWeakTable<WebView2, KeyState>();

        private sealed class KeyHandlerHolder
        {
            private readonly Func<IntPtr> _getHwnd;
            private readonly SlideShowAction _slideAction;
            private readonly Action<string> _log;
            private readonly KeyState _state;

            internal KeyHandlerHolder(Func<IntPtr> getHwnd, SlideShowAction slideAction,
                Action<string> log, KeyState state)
            {
                _getHwnd = getHwnd;
                _slideAction = slideAction;
                _log = log;
                _state = state;
            }

            internal void OnKey(object sender, CoreWebView2AcceleratorKeyPressedEventArgs e)
            {
                try
                {
                    if (_log != null) _log("[按键诊断] " + e.KeyEventKind
                        + " vk=" + (int)e.VirtualKey
                        + " editing=" + (_state.Editing ? "1" : "0"));
                    IntPtr hwnd = _getHwnd();
                    bool handed = Handle(e, hwnd, _state.Editing, _slideAction, _log);
                }
                catch { }
            }
        }

        private static readonly System.Collections.Generic.List<KeyHandlerHolder> Holders =
            new System.Collections.Generic.List<KeyHandlerHolder>();

        /// <summary>
        /// WebView2 初始化完成后调用。slideAction 由宿主提供（可为 null，此时仅用 PostMessage）。
        /// </summary>
        internal static void Attach(WebView2 webView, CoreWebView2 core,
            Func<IntPtr> getSlideshowHwnd, SlideShowAction slideAction, Action<string> log)
        {
            if (webView == null) return;

            KeyState state;
            if (!States.TryGetValue(webView, out state))
            {
                state = new KeyState();
                States.Add(webView, state);
            }

            if (core != null)
            {
                try
                {
                    core.WebMessageReceived += (s, e) =>
                    {
                        string json = e.WebMessageAsJson ?? string.Empty;
                        if (json.IndexOf("pptaddin-focus", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            state.Editing = json.IndexOf("\"editing\":true",
                                StringComparison.OrdinalIgnoreCase) >= 0;
                        }
                    };
                    core.AddScriptToExecuteOnDocumentCreatedAsync(FocusScript);
                    if (log != null) log("[按键接管] 输入焦点跟踪已注册");
                }
                catch (Exception ex)
                {
                    if (log != null) log("[按键接管] 焦点跟踪注册失败: " + ex.Message);
                }
            }

            try
            {
                object controller = WebDisplayHelper.GetController(webView);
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

                var holder = new KeyHandlerHolder(getSlideshowHwnd, slideAction, log, state);
                MethodInfo method = typeof(KeyHandlerHolder).GetMethod("OnKey",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                Delegate handler = Delegate.CreateDelegate(evt.EventHandlerType, holder, method);
                evt.AddEventHandler(controller, handler);
                Holders.Add(holder);
                if (log != null) log("[按键接管] 订阅成功(COM翻页="
                    + (slideAction != null ? "启用" : "未启用") + ")");
            }
            catch (Exception ex)
            {
                if (log != null) log("[按键接管] 订阅失败: " + ex.Message);
            }
        }

        /// <summary>ESC 与方向键：无条件交回 PPT。</summary>
        private static bool IsAlwaysSlideshowKey(int vk)
        {
            switch (vk)
            {
                case VK_ESCAPE:
                case VK_LEFT:
                case VK_UP:
                case VK_RIGHT:
                case VK_DOWN:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>翻页键：仅在网页没有文本输入焦点时交回 PPT。</summary>
        private static bool IsNavigationKey(int vk)
        {
            switch (vk)
            {
                case VK_PRIOR:
                case VK_NEXT:
                case VK_END:
                case VK_HOME:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// 返回 true 表示该键已被接管（交回 PPT）；false 表示留给网页。
        /// </summary>
        internal static bool Handle(CoreWebView2AcceleratorKeyPressedEventArgs e,
            IntPtr slideshowHwnd, bool editing, SlideShowAction slideAction, Action<string> log = null)
        {
            if (e == null) return false;

            // 事件自带的 VirtualKey 本身就是 Windows 虚拟键码（WM_KEYDOWN 的 wParam）。
            int vk = (int)e.VirtualKey;
            if (vk == 0)
            {
                long fallbackRaw = e.KeyEventLParam;
                int fallbackScan = (unchecked((int)fallbackRaw) >> 16) & 0xFF;
                vk = (int)MapVirtualKey((uint)fallbackScan, MAPVK_VSC_TO_VK_EX);
            }

            bool handoff = IsAlwaysSlideshowKey(vk) ||
                           (IsNavigationKey(vk) && !editing);
            if (!handoff) return false;

            bool keyUp = e.KeyEventKind == CoreWebView2KeyEventKind.KeyUp ||
                         e.KeyEventKind == CoreWebView2KeyEventKind.SystemKeyUp;

            // ---- 首选：PowerPoint COM 直接翻页（失焦下仍有效，不抢焦点） ----
            // 仅在 KeyDown 触发一次；KeyUp 只吞键，避免 COM 翻两页。
            if (!keyUp && slideAction != null)
            {
                bool comOk = false;
                try { comOk = slideAction(vk); }
                catch (Exception ex)
                {
                    if (log != null) log("[按键接管] COM翻页异常: " + ex.Message);
                }
                if (comOk)
                {
                    e.Handled = true;
                    if (log != null) log("[按键交回PPT] COM翻页成功 vk=" + vk
                        + " editing=" + (editing ? "1" : "0"));
                    return true;
                }
                if (log != null) log("[按键接管] COM翻页不可用，降级PostMessage vk=" + vk);
            }
            else if (keyUp && slideAction != null)
            {
                // KeyDown 已由 COM 处理（或降级投递）；KeyUp 吞掉即可，不能再翻一页。
                e.Handled = true;
                return true;
            }

            // ---- 兜底：PostMessage 到 screenClass 放映画布 ----
            IntPtr target = ResolveSlideshowWindow(slideshowHwnd, log);
            if (target == IntPtr.Zero || !IsWindow(target))
            {
                if (log != null) log("[按键接管] 未找到放映窗口，方向键保留给网页 vk=" + vk);
                return false;
            }

            e.Handled = true;
            uint msg;
            switch (e.KeyEventKind)
            {
                case CoreWebView2KeyEventKind.SystemKeyDown: msg = WM_SYSKEYDOWN; break;
                case CoreWebView2KeyEventKind.SystemKeyUp: msg = WM_SYSKEYUP; break;
                case CoreWebView2KeyEventKind.KeyUp: msg = WM_KEYUP; break;
                default: msg = WM_KEYDOWN; break;
            }

            IntPtr lParam = BuildKeyLParam(vk, keyUp);
            try
            {
                PostMessage(target, msg, (IntPtr)vk, lParam);
                if (target != slideshowHwnd && slideshowHwnd != IntPtr.Zero &&
                    slideshowHwnd != target && IsWindow(slideshowHwnd))
                {
                    PostMessage(slideshowHwnd, msg, (IntPtr)vk, lParam);
                }
            }
            catch { }
            if (log != null) log("[按键交回PPT] PostMessage vk=" + vk
                + " hwnd=" + target.ToInt64().ToString("X")
                + " lparam=0x" + lParam.ToInt64().ToString("X"));
            return true;
        }
    }
}
