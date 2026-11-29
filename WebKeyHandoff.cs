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
    /// 3) 字符、空格、回车、Tab、退格、输入法组合 —— 一律留给网页。这些键本来就不进入
    ///    AcceleratorKeyPressed，这里也不做任何拦截。
    ///
    /// 根因：WebView2 获得焦点后吞掉全部按键，放映窗口收不到翻页键；旧实现的白名单过宽，
    /// 把 PageUp/PageDown/Home/End 也无条件交回 PPT，导致网页内编辑/滚动失效。
    ///
    /// 实现要点：
    /// - 事件在 CoreWebView2Controller 上，WinForms 控件未公开该控制器，用反射取得；
    /// - 委托必须用 Delegate.CreateDelegate 生成与事件完全匹配的 EventHandler&lt;T&gt;；
    /// - 虚拟键码直接用事件自带的 VirtualKey（就是 Win32 VK 码），扫描码映射仅作回退；
    ///   CoreWebView2Key 枚举值不是 Win32 VK，不能强转；
    /// - 网页输入焦点状态由注入脚本通过 postMessage 上报，宿主按 WebView 实例分别保存。
    /// </summary>
    internal static class WebKeyHandoff
    {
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
        private const uint MAPVK_VK_TO_VSC = 0;
        private const int GA_ROOT = 2;

        // 注入到每个网页：上报当前 activeElement 是否为文本输入控件。
        // 只使用字符串常量匹配，避免引入 JSON 依赖；与网页自身脚本互不干扰。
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
        /// 解析真正承载放映画面的窗口（类名 screenClass）。
        /// 传入的 OwnerHwnd 来自 COM SlideShowWindows[i].HWND，演讲者视图 / 换页 / 某些
        /// PowerPoint 版本下它可能不是实际的放映画布，PostMessage 到它会被引擎忽略，
        /// 表现为“方向键既没进网页也没进 PPT”。这里按以下顺序兜底：
        /// 1) 传入句柄本身或其根祖先是 screenClass → 直接用；
        /// 2) 否则枚举顶层可见窗口，取面积最大的 screenClass（真正的全屏放映画布）。
        /// </summary>
        private static IntPtr ResolveSlideshowWindow(IntPtr hint, Action<string> log)
        {
            // 始终选可见的、面积最大的 screenClass —— 即观众席的全屏放映画布。
            // 演讲者视图虽然也是 screenClass，但面积更小；翻页键必须投给真正的放映画布。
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

            // 兜底：放映画布尚未枚举到时，退回传入句柄（或其根祖先）若为 screenClass。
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
        /// 重建标准 WM_KEYDOWN/WM_KEYUP 的 lParam：
        /// bit0-15 重复次数=1，bit16-23 扫描码，bit24 扩展键标志，bit30 先前状态，bit31 抬键。
        /// 不复用 WebView2 给的 KeyEventLParam（注入/远程桌面/部分输入法下扫描码为 0），
        /// 确保 PowerPoint 一定能识别为真实的方向键 / ESC。
        /// </summary>
        private static IntPtr BuildKeyLParam(int vk, bool keyUp)
        {
            uint scan = MapVirtualKey((uint)vk, MAPVK_VK_TO_VSC);
            // 方向键、翻页键、Home/End 属于扩展键，需置 bit24。
            bool extended = vk == VK_LEFT || vk == VK_UP || vk == VK_RIGHT || vk == VK_DOWN ||
                            vk == VK_PRIOR || vk == VK_NEXT || vk == VK_HOME || vk == VK_END;
            uint lp = 1u | (scan << 16);
            if (extended) lp |= 0x01000000u;
            if (keyUp) lp |= 0xC0000000u;   // 先前按下 + 抬键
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
            private readonly Action<string> _log;
            private readonly KeyState _state;

            internal KeyHandlerHolder(Func<IntPtr> getHwnd, Action<string> log, KeyState state)
            {
                _getHwnd = getHwnd;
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
                    bool handed = Handle(e, hwnd, _state.Editing, _log);
                    if (handed && _log != null)
                    {
                        _log("[按键交回PPT] " + e.KeyEventKind + " hwnd=" + hwnd.ToInt64().ToString("X")
                             + " editing=" + (_state.Editing ? "1" : "0")
                             + " lparam=0x" + e.KeyEventLParam.ToString("X"));
                    }
                }
                catch { }
            }
        }

        // 事件委托会持有 holder，这里再保留一份强引用，双重保险防止 GC 回收。
        private static readonly System.Collections.Generic.List<KeyHandlerHolder> Holders =
            new System.Collections.Generic.List<KeyHandlerHolder>();

        /// <summary>
        /// WebView2 初始化完成后调用。core 可为 null（此时不做输入焦点跟踪，
        /// PageUp/PageDown/Home/End 按“无输入焦点”处理，仍交回 PPT 以兼容翻页笔）。
        /// </summary>
        internal static void Attach(WebView2 webView, CoreWebView2 core,
            Func<IntPtr> getSlideshowHwnd, Action<string> log)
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
                    // 异步注册即可；首次导航前完成的脚本会在每个页面自动执行。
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

                var holder = new KeyHandlerHolder(getSlideshowHwnd, log, state);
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
            IntPtr slideshowHwnd, bool editing, Action<string> log = null)
        {
            if (e == null) return false;

            // 关键：事件自带的 VirtualKey 本身就是 Windows 虚拟键码（WM_KEYDOWN 的 wParam）。
            // 不要从 KeyEventLParam 的扫描码二次映射：注入式按键 / 远程桌面 / 某些输入法
            // 产生的 lParam 扫描码可能是 0，映射后会得到 vk=0，导致所有功能键被误判为网页键。
            int vk = (int)e.VirtualKey;
            if (vk == 0)
            {
                // 极少数旧版运行时 VirtualKey 缺失时，才回退到扫描码映射。
                long fallbackRaw = e.KeyEventLParam;
                int fallbackScan = (unchecked((int)fallbackRaw) >> 16) & 0xFF;
                vk = (int)MapVirtualKey((uint)fallbackScan, MAPVK_VSC_TO_VK_EX);
            }

            bool handoff = IsAlwaysSlideshowKey(vk) ||
                           (IsNavigationKey(vk) && !editing);
            if (!handoff) return false;

            // 先解析真正承载放映的窗口。若连放映窗口都找不到，绝不能吞键：
            // 否则按键既不到 PPT 也不到网页，表现为“方向键完全失灵”。
            IntPtr target = ResolveSlideshowWindow(slideshowHwnd, log);
            if (target == IntPtr.Zero || !IsWindow(target))
            {
                if (log != null) log("[按键接管] 未找到放映窗口，方向键保留给网页 vk=" + vk);
                return false;
            }

            // 声明已处理，阻止网页滚动 / 响应这些按键。
            e.Handled = true;

            bool keyUp = e.KeyEventKind == CoreWebView2KeyEventKind.KeyUp ||
                         e.KeyEventKind == CoreWebView2KeyEventKind.SystemKeyUp;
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
                // 投递到真正的 screenClass 放映画布，使用重建的标准 lParam。
                // 同一按键给两个候选窗口各投一次是安全的（PowerPoint 只会处理属于它的那条），
                // 这可兜住“传入句柄是演讲者视图 / 容器窗口”的情况。
                PostMessage(target, msg, (IntPtr)vk, lParam);
                if (target != slideshowHwnd && slideshowHwnd != IntPtr.Zero &&
                    slideshowHwnd != target && IsWindow(slideshowHwnd))
                {
                    PostMessage(slideshowHwnd, msg, (IntPtr)vk, lParam);
                }
            }
            catch
            {
                // 转发失败不应影响放映；用户仍可用演讲者视图按钮翻页。
            }
            return true;
        }
    }
}
