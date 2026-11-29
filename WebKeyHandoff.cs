using System;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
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
                    bool handed = Handle(e, hwnd, _state.Editing);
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
            IntPtr slideshowHwnd, bool editing)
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
            long raw = e.KeyEventLParam;

            bool handoff = IsAlwaysSlideshowKey(vk) ||
                           (IsNavigationKey(vk) && !editing);
            if (!handoff) return false;

            // 尽早声明已处理，阻止网页滚动 / 响应这些按键。
            e.Handled = true;

            // 放映窗口已关闭或句柄无效时不再转发（避免投递到错误窗口）。
            if (slideshowHwnd == IntPtr.Zero || !IsWindow(slideshowHwnd)) return true;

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
                // 原样转发 lParam，保留扫描码 / 扩展键 / 转换状态。
                PostMessage(slideshowHwnd, msg, (IntPtr)vk, (IntPtr)raw);
            }
            catch
            {
                // 转发失败不应影响放映；用户仍可用演讲者视图按钮翻页。
            }
            return true;
        }
    }
}
