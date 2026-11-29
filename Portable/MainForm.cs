using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版托盘主程序：无 VSTO 注册，通过 COM 连接已运行的 PowerPoint / WPS 放映窗口，
    /// 读取 WebViewContainer_ 占位符标签并把网页精确覆盖到放映画面上。
    /// 显示逻辑与 VSTO 插件 ThisAddIn 对齐（客户区物理像素定位、多屏/演讲者视图分别覆盖、
    /// 内置 HTML 优先、资源映射、控制桥），并额外提供 VSTO 互斥信号检测。
    /// </summary>
    public partial class MainForm : Form
    {
        public static MainForm Instance { get; private set; }

        private readonly string[] _startupArgs;
        private PowerPoint.Application _pptApp;
        private bool _connected;
        private bool _inSlideShow;
        private readonly Dictionary<int, WebBrowserForm> _audienceOverlays = new Dictionary<int, WebBrowserForm>();
        private readonly Dictionary<int, WebBrowserForm> _presenterOverlays = new Dictionary<int, WebBrowserForm>();
        private bool _vstoRunning;
        private DateTime _lastSignalCheck = DateTime.MinValue;

        // 同页显示缓存：放映监控每 200ms 触发一次，无变化时不再重复读 COM Shapes、
        // 不再重写 Tags/解压 HTML，也不重复导航 WebView2，避免白屏闪烁与卡顿。
        private int _cachedSlideKey = -1;
        private WebContent _cachedContent;
        private float _cachedShapeLeft, _cachedShapeTop, _cachedShapeWidth, _cachedShapeHeight;
        private float _cachedSlideWidth, _cachedSlideHeight;
        private string _lastPositionLog;
        private readonly Dictionary<WebBrowserForm, Rectangle> _lastAppliedRects =
            new Dictionary<WebBrowserForm, Rectangle>();
        private System.Windows.Forms.Timer _monitorTimer;
        private NotifyIcon _trayIcon;
        private ContextMenuStrip _trayMenu;
        private ToolStripMenuItem _statusItem;
        private ToolStripMenuItem _languageItem;

        // ---------- Win32 ----------
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr hWnd, ref POINT point);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr MonitorFromWindow(IntPtr hWnd, uint flags);
        [DllImport("user32.dll")] private static extern bool GetDpiForMonitor(IntPtr hMonitor, int dpiType, out uint dpiX, out uint dpiY);
        [DllImport("user32.dll")] private static extern IntPtr SetWinEventHook(uint min, uint max, IntPtr mod, WinEventDelegate proc, uint process, uint thread, uint flags);
        [DllImport("user32.dll")] private static extern bool UnhookWinEvent(IntPtr hook);

        private delegate void WinEventDelegate(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time);
        private static WinEventDelegate _winEventDelegate; // 静态引用，防止回调委托被 GC 回收
        private IntPtr _winEventHook = IntPtr.Zero;

        private const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
        private const uint WINEVENT_OUTOFCONTEXT = 0;
        private const uint MONITOR_DEFAULTTONEAREST = 0x00000002;
        private const int MDT_EFFECTIVE_DPI = 0;
        private const uint SWP_SHOWWINDOW = 0x0040;
        private const uint SWP_NOACTIVATE = 0x0010;
        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);

        private sealed class WebContent
        {
            public string Url;
            public string Html;
            public string Hash;
        }

        public MainForm(string[] args)
        {
            Instance = this;
            _startupArgs = args ?? new string[0];

            WindowState = FormWindowState.Minimized;
            ShowInTaskbar = false;
            FormBorderStyle = FormBorderStyle.None;
            Size = new Size(0, 0);

            InitializeTray();
            HookWebView2Reports();
            // 注意：不要调用 SetProcessDPIAware()。PowerPoint/WPS 使用每监视器 DPI 感知 v2，
            // 强制系统级 DPI 感知会让跨屏覆盖层坐标被二次缩放（与 VSTO 版同一坑）。
            InitForegroundHook();
            WebControl.InitializeUiHost(this);
            WebControl.InitializeOverlayCommandHandler(BroadcastControlToOverlays);
            _monitorTimer = new System.Windows.Forms.Timer { Interval = 200 };
            _monitorTimer.Tick += MonitorTimer_Tick;
            _monitorTimer.Start();

            UpdateTrayStatus(AppL10n.T("正在检测 PowerPoint / WPS...", "Detecting PowerPoint / WPS..."));
            Hide();
        }

        private void InitializeTray()
        {
            _trayMenu = new ContextMenuStrip();
            _statusItem = new ToolStripMenuItem("...") { Enabled = false };
            _trayMenu.Items.Add(_statusItem);
            _trayMenu.Items.Add(new ToolStripSeparator());
            AddEditMenuItems(_trayMenu);
            AddExtrasMenuItems(_trayMenu);
            AddToolMenuItems(_trayMenu);
            _languageItem = new ToolStripMenuItem(
                AppL10n.T("语言：中文（点击查看当前）", "Language: English (click to inspect)"));
            _languageItem.Click += (s, e) => ToggleLanguage();
            _trayMenu.Items.Add(_languageItem);
            _trayMenu.Items.Add(new ToolStripSeparator());
            _trayMenu.Items.Add(AppL10n.T("退出", "Exit"), null, (s, e) => ExitApp());

            _trayIcon = new NotifyIcon
            {
                Text = "PPTAddin Portable",
                Icon = LoadIcon(),
                ContextMenuStrip = _trayMenu,
                Visible = true
            };
            _trayIcon.DoubleClick += (s, e) => OpenControlForm();
        }

        private Icon LoadIcon()
        {
            try
            {
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ico.ico");
                if (File.Exists(path)) return new Icon(path);
            }
            catch { }
            return SystemIcons.Application;
        }

        private void ToggleLanguage()
        {
            string next = AppL10n.CurrentLanguage == "zh" ? "en" : "zh";
            AppL10n.SetLanguage(next);
            MessageBox.Show(AppL10n.T("语言偏好已保存，重启便携版后完全生效。",
                "Language preference saved; restart the portable app for full effect."),
                "PPTAddin Portable", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void UpdateTrayStatus(string text)
        {
            try
            {
                Action apply = () =>
                {
                    if (_statusItem != null && !_statusItem.IsDisposed) _statusItem.Text = "状态：" + text;
                    if (_trayIcon != null) _trayIcon.Text = "PPTAddin Portable - " + text;
                };
                if (_trayMenu != null && _trayMenu.InvokeRequired) _trayMenu.BeginInvoke(apply);
                else apply();
            }
            catch { }
        }

        private void InitForegroundHook()
        {
            try
            {
                _winEventDelegate = OnForegroundChanged;
                _winEventHook = SetWinEventHook(EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND,
                    IntPtr.Zero, _winEventDelegate, 0, 0, WINEVENT_OUTOFCONTEXT);
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 窗口钩子失败: " + ex.Message); }
        }

        private void OnForegroundChanged(IntPtr hook, uint type, IntPtr hwnd, int obj, int child, uint thread, uint time)
        {
            try
            {
                if (!_inSlideShow) return;
                IntPtr main, presenter;
                GetSlideShowWindowHandles(out main, out presenter);
                if (hwnd != main && hwnd != presenter) return;
                BeginInvoke(new Action(() => ShowWebViewForCurrentSlide()));
            }
            catch { }
        }

        private void MonitorTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!_connected) TryConnectToPowerPoint();

                DateTime now = DateTime.Now;
                if (now - _lastSignalCheck > TimeSpan.FromSeconds(1))
                {
                    _lastSignalCheck = now;
                    bool running = VstoSignal.IsVstoRunning();
                    if (running != _vstoRunning)
                    {
                        _vstoRunning = running;
                        PortableTrace.WriteLine("[互斥] VSTO 插件运行中=" + running);
                        if (running) HideAllWebViews();
                        else if (_inSlideShow) ShowWebViewForCurrentSlide();
                    }
                }

                if (!_connected || _pptApp == null) return;
                CheckSlideShowStatus();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 监控异常: " + ex.Message); }
        }

        private void TryConnectToPowerPoint()
        {
            PowerPoint.Application app = null;
            try { app = Marshal.GetActiveObject("PowerPoint.Application") as PowerPoint.Application; }
            catch { }
            if (app == null)
            {
                try { app = Marshal.GetActiveObject("Kwpp.Application") as PowerPoint.Application; }
                catch { }
            }
            if (app == null) return;

            try
            {
                _pptApp = app;
                _pptApp.SlideShowBegin += OnSlideShowBegin;
                _pptApp.SlideShowNextSlide += OnSlideShowNextSlide;
                _pptApp.SlideShowEnd += OnSlideShowEnd;
                _connected = true;
                PortableHost.Application = _pptApp;
                UpdateTrayStatus(AppL10n.T("已连接，等待放映", "Connected, waiting for slide show"));
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] COM 订阅失败: " + ex.Message);
                try { Marshal.ReleaseComObject(app); } catch { }
                _pptApp = null;
                _connected = false;
            }
        }

        private void OnSlideShowBegin(PowerPoint.SlideShowWindow window)
        {
            _inSlideShow = true;
            UpdateTrayStatus(AppL10n.T("正在放映", "Slide show in progress"));
            BeginInvoke(new Action(() => ShowWebViewForCurrentSlide()));
        }

        private void OnSlideShowNextSlide(PowerPoint.SlideShowWindow window)
        {
            _cachedSlideKey = -1;
            _cachedContent = null;
            if (_inSlideShow) BeginInvoke(new Action(() => ShowWebViewForCurrentSlide()));
        }

        private void OnSlideShowEnd(PowerPoint.Presentation presentation)
        {
            _inSlideShow = false;
            BeginInvoke(new Action(() =>
            {
                HideAllWebViews();
                UpdateTrayStatus(AppL10n.T("放映已结束", "Slide show ended"));
                UpdateWebView2Status();
            }));
        }

        private void CheckSlideShowStatus()
        {
            try
            {
                if (_pptApp.SlideShowWindows.Count > 0)
                {
                    if (!_inSlideShow)
                    {
                        _inSlideShow = true;
                        UpdateTrayStatus(AppL10n.T("正在放映", "Slide show in progress"));
                    }
                    CheckCurrentSlide();
                }
                else if (_inSlideShow)
                {
                    _inSlideShow = false;
                            HideAllWebViews();
                    UpdateTrayStatus(AppL10n.T("放映已结束，等待下一次放映", "Show ended, waiting for next show"));
                }
            }
            catch { _inSlideShow = false; }
        }

        private void CheckCurrentSlide()
        {
            try
            {
                if (!_inSlideShow || _pptApp.SlideShowWindows.Count == 0) { HideAllWebViews(); return; }
                var view = _pptApp.SlideShowWindows[1].View;
                if (view.State == PowerPoint.PpSlideShowState.ppSlideShowBlackScreen ||
                    view.State == PowerPoint.PpSlideShowState.ppSlideShowWhiteScreen ||
                    view.State == PowerPoint.PpSlideShowState.ppSlideShowDone)
                {
                    HideAllWebViews();
                    return;
                }
                ShowWebViewForCurrentSlide();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 检查幻灯片失败: " + ex.Message); }
        }

        /// <summary>按客户区面积识别放映大屏与演讲者视图，不假设窗口索引顺序。</summary>
        private void GetSlideShowWindowHandles(out IntPtr mainHwnd, out IntPtr presenterHwnd)
        {
            mainHwnd = IntPtr.Zero;
            presenterHwnd = IntPtr.Zero;
            try
            {
                int count = _pptApp.SlideShowWindows.Count;
                var list = new List<KeyValuePair<IntPtr, long>>();
                for (int i = 1; i <= count; i++)
                {
                    IntPtr hwnd = new IntPtr(_pptApp.SlideShowWindows[i].HWND);
                    RECT rect;
                    long area = 0;
                    if (GetClientRect(hwnd, out rect))
                        area = (long)Math.Max(0, rect.Right - rect.Left) * Math.Max(0, rect.Bottom - rect.Top);
                    if (area <= 0 && GetWindowRect(hwnd, out rect))
                        area = (long)Math.Max(0, rect.Right - rect.Left) * Math.Max(0, rect.Bottom - rect.Top);
                    list.Add(new KeyValuePair<IntPtr, long>(hwnd, area));
                }
                list.Sort((a, b) => b.Value.CompareTo(a.Value));
                if (list.Count > 0) mainHwnd = list[0].Key;
                if (list.Count > 1) presenterHwnd = list[1].Key;
            }
            catch { }
        }

        private void ShowWebViewForCurrentSlide()
        {
            if (!_inSlideShow || _pptApp == null || _pptApp.SlideShowWindows.Count == 0) return;

            // VSTO 插件已加载且未禁用时，便携版不显示实时网页，避免双层生效。
            if (VstoSignal.IsVstoRunning())
            {
                HideAllWebViews();
                UpdateTrayStatus(AppL10n.T("VSTO 插件运行中，便携版无需显示实时网页",
                    "VSTO add-in is running; portable overlays are suspended"));
                return;
            }

            try
            {
                var slide = _pptApp.SlideShowWindows[1].View.Slide;
                int slideKey = slide.SlideID;

                DisposeAllExcept(slideKey, _audienceOverlays);
                DisposeAllExcept(slideKey, _presenterOverlays);

                if (slideKey != _cachedSlideKey)
                {
                    // 仅切换幻灯片时读取一次 COM 标签与几何，同页后续轮询直接复用。
                    _cachedSlideKey = slideKey;
                    _cachedContent = null;
                    try { PortableHost.PresentationFolder = slide.Parent.Path; } catch { }
                    try
                    {
                        _cachedSlideWidth = slide.Parent.PageSetup.SlideWidth;
                        _cachedSlideHeight = slide.Parent.PageSetup.SlideHeight;
                    }
                    catch { _cachedSlideWidth = 0; _cachedSlideHeight = 0; }

                    foreach (PowerPoint.Shape shape in slide.Shapes)
                    {
                        if (!IsWebViewPlaceholder(shape)) continue;
                        _cachedContent = ReadWebContent(shape);
                        _cachedShapeLeft = shape.Left;
                        _cachedShapeTop = shape.Top;
                        _cachedShapeWidth = shape.Width;
                        _cachedShapeHeight = shape.Height;
                        break;
                    }
                }

                var content = _cachedContent;
                if (content == null)
                {
                    DisposeOverlay(slideKey, _audienceOverlays);
                    DisposeOverlay(slideKey, _presenterOverlays);
                    return;
                }

                IntPtr mainHwnd, presenterHwnd;
                GetSlideShowWindowHandles(out mainHwnd, out presenterHwnd);
                var windows = new List<KeyValuePair<IntPtr, bool>>();
                if (mainHwnd != IntPtr.Zero) windows.Add(new KeyValuePair<IntPtr, bool>(mainHwnd, false));
                if (presenterHwnd != IntPtr.Zero) windows.Add(new KeyValuePair<IntPtr, bool>(presenterHwnd, true));

                foreach (var window in windows)
                {
                    try
                    {
                        var form = GetOrCreateOverlay(slideKey, window.Value, content,
                            (int)_cachedShapeWidth, (int)_cachedShapeHeight);
                        Action attach = () => form.SetAsOverlayWindow(window.Key);
                        if (form.InvokeRequired) form.Invoke(attach); else attach();
                        PositionWebView(form, _cachedShapeLeft, _cachedShapeTop, _cachedShapeWidth,
                            _cachedShapeHeight, _cachedSlideWidth, _cachedSlideHeight, window.Key);
                    }
                    catch (Exception ex)
                    {
                        PortableTrace.WriteLine("[便携版] 覆盖层定位重试: " + ex.Message);
                    }
                }
                UpdateTrayStatus(AppL10n.T("正在放映（网页已同步到 {0} 个窗口）", "Showing ({0} overlay window(s))", windows.Count));
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 显示网页失败: " + ex.Message); }
        }

        private WebBrowserForm GetOrCreateOverlay(int slideKey, bool isPresenter, WebContent content, int width, int height)
        {
            Dictionary<int, WebBrowserForm> dict = isPresenter ? _presenterOverlays : _audienceOverlays;
            WebBrowserForm form;
            if (!dict.TryGetValue(slideKey, out form) || form == null || form.IsDisposed)
            {
                form = new WebBrowserForm();
                form.AddWebViewContent(content.Url, content.Html, content.Hash, width, height);
                dict[slideKey] = form;
            }
            else if (!form.IsCurrentContent(content.Url, content.Html, content.Hash))
            {
                form.NavigateToContent(content.Url, content.Html, content.Hash);
            }
            return form;
        }

        /// <summary>
        /// 与 VSTO 版 PositionWebView 一致：以放映窗口客户区在桌面上的物理像素原点 + 等比居中映射
        /// 计算占位符位置，不额外乘 DPI 缩放；过渡期沿用上一次有效几何；最后裁剪到虚拟桌面。
        /// </summary>
        private void PositionWebView(WebBrowserForm form, float shapeLeft, float shapeTop,
            float shapeWidth, float shapeHeight, float slideWidth, float slideHeight, IntPtr hwnd)
        {
            try
            {
                if (!IsWindow(hwnd)) return;

                POINT origin = new POINT { X = 0, Y = 0 };
                bool gotOrigin = false;
                try { gotOrigin = ClientToScreen(hwnd, ref origin); } catch { gotOrigin = false; }

                RECT clientRect;
                bool gotClient = GetClientRect(hwnd, out clientRect) &&
                                 clientRect.Right > clientRect.Left && clientRect.Bottom > clientRect.Top;
                RECT windowRect;
                bool gotWindow = GetWindowRect(hwnd, out windowRect);

                float clientW = gotClient ? clientRect.Right - clientRect.Left
                                          : (gotWindow ? windowRect.Right - windowRect.Left : 0);
                float clientH = gotClient ? clientRect.Bottom - clientRect.Top
                                          : (gotWindow ? windowRect.Bottom - windowRect.Top : 0);
                int originX = gotOrigin ? origin.X : (gotWindow ? windowRect.Left : 0);
                int originY = gotOrigin ? origin.Y : (gotWindow ? windowRect.Top : 0);

                int left, top, width, height;
                if (clientW > 0 && clientH > 0 && slideWidth > 0 && slideHeight > 0)
                {
                    float scale = Math.Min(clientW / slideWidth, clientH / slideHeight);
                    float offsetX = (clientW - slideWidth * scale) / 2f;
                    float offsetY = (clientH - slideHeight * scale) / 2f;
                    left = originX + (int)Math.Round(offsetX + shapeLeft * scale);
                    top = originY + (int)Math.Round(offsetY + shapeTop * scale);
                    width = (int)Math.Round(shapeWidth * scale);
                    height = (int)Math.Round(shapeHeight * scale);
                    if (width < 1) width = 1;
                    if (height < 1) height = 1;
                    form.LastGoodLeft = left; form.LastGoodTop = top;
                    form.LastGoodWidth = width; form.LastGoodHeight = height;
                    form.HasLastGood = true;
                }
                else if (form.HasLastGood)
                {
                    left = form.LastGoodLeft; top = form.LastGoodTop;
                    width = form.LastGoodWidth; height = form.LastGoodHeight;
                }
                else return;

                Rectangle virtualScreen = SystemInformation.VirtualScreen;
                if (left < virtualScreen.Left) { width -= virtualScreen.Left - left; left = virtualScreen.Left; }
                if (top < virtualScreen.Top) { height -= virtualScreen.Top - top; top = virtualScreen.Top; }
                if (left + width > virtualScreen.Right) width = virtualScreen.Right - left;
                if (top + height > virtualScreen.Bottom) height = virtualScreen.Bottom - top;
                if (width < 1) width = 1;
                if (height < 1) height = 1;

                // 取得放映窗口所在显示器的有效 DPI（仅用于诊断，坐标不再二次换算）
                uint dpiX = 96, dpiY = 96;
                try
                {
                    IntPtr monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
                    if (monitor != IntPtr.Zero) GetDpiForMonitor(monitor, MDT_EFFECTIVE_DPI, out dpiX, out dpiY);
                }
                catch { }
                // 同一页每 200ms 都会重新对齐窗口；位置不变时不再写日志，避免刷屏拖慢放映。
                string signature = string.Format("{0}x{1}@{2},{3} {4}x{5}", dpiX, dpiY, left, top, width, height);
                if (!string.Equals(signature, _lastPositionLog, StringComparison.Ordinal))
                {
                    _lastPositionLog = signature;
                    PortableTrace.WriteLine(string.Format(
                        "[定位] DPI={0}x{1} 客户区={2}x{3} 绝对位置=({4},{5}) 尺寸={6}x{7}",
                        dpiX, dpiY, (int)clientW, (int)clientH, left, top, width, height));
                }

                Action apply = () =>
                {
                    Rectangle target = new Rectangle(left, top, width, height);
                    Rectangle previous;
                    if (form.Visible && _lastAppliedRects.TryGetValue(form, out previous) && previous == target)
                        return;
                    if (!form.Visible) form.Visible = true;
                    SetWindowPos(form.Handle, HWND_TOPMOST, left, top, width, height,
                        SWP_SHOWWINDOW | SWP_NOACTIVATE);
                    _lastAppliedRects[form] = target;
                };
                if (form.InvokeRequired) form.Invoke(apply); else apply();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 定位失败: " + ex.Message); }
        }

        internal bool IsPointInsideOverlay(int x, int y)
        {
            foreach (var dict in new[] { _audienceOverlays, _presenterOverlays })
            {
                foreach (var form in dict.Values)
                {
                    try
                    {
                        if (form == null || form.IsDisposed || !form.Visible || !form.IsHandleCreated) continue;
                        RECT rect;
                        if (!GetWindowRect(form.Handle, out rect)) continue;
                        if (x >= rect.Left && x <= rect.Right && y >= rect.Top && y <= rect.Bottom) return true;
                    }
                    catch { }
                }
            }
            return false;
        }

        private void DisposeAllExcept(int slideKey, Dictionary<int, WebBrowserForm> dict)
        {
            var keys = new List<int>(dict.Keys);
            foreach (int key in keys)
                if (key != slideKey) DisposeOverlay(key, dict);
        }

        private void DisposeOverlay(int slideKey, Dictionary<int, WebBrowserForm> dict)
        {
            WebBrowserForm form;
            if (!dict.TryGetValue(slideKey, out form)) return;
            dict.Remove(slideKey);
            try { _lastAppliedRects.Remove(form); } catch { }
            try { if (!form.IsDisposed) { form.Hide(); form.Dispose(); } } catch { }
        }

        private static void HideAllIn(Dictionary<int, WebBrowserForm> dict)
        {
            foreach (var form in dict.Values)
            {
                try { if (form != null && !form.IsDisposed && form.Visible) form.Hide(); } catch { }
            }
        }

        private void HideAllWebViews()
        {
            HideAllIn(_audienceOverlays);
            HideAllIn(_presenterOverlays);
        }

        private void DisposeAllIn(Dictionary<int, WebBrowserForm> dict)
        {
            var keys = new List<int>(dict.Keys);
            foreach (int key in keys) DisposeOverlay(key, dict);
        }

        private void DisposeAllWebViews()
        {
            DisposeAllIn(_audienceOverlays);
            DisposeAllIn(_presenterOverlays);
        }

        // ---------- 占位符读取（与 VSTO 版同语义） ----------
        public const string RelativePathPrefix = "relative://";

        private bool IsWebViewPlaceholder(PowerPoint.Shape shape)
        {
            try
            {
                if (shape == null || !shape.Name.StartsWith("WebViewContainer_", StringComparison.OrdinalIgnoreCase)) return false;
                return !string.IsNullOrEmpty(PlaceholderHtmlStore.GetUrl(shape)) || PlaceholderHtmlStore.HasHtml(shape);
            }
            catch { return false; }
        }

        private WebContent ReadWebContent(PowerPoint.Shape shape)
        {
            string html = PlaceholderHtmlStore.ReadHtml(shape);
            return new WebContent
            {
                Url = ResolveWebViewUrl(PlaceholderHtmlStore.GetUrl(shape)),
                Html = html,
                Hash = string.IsNullOrEmpty(html) ? null : PlaceholderHtmlStore.Fingerprint(html)
            };
        }

        private string ResolveWebViewUrl(string storedUrl)
        {
            if (string.IsNullOrEmpty(storedUrl)) return storedUrl;
            try
            {
                string pptDir = null;
                try { pptDir = _pptApp.ActivePresentation.Path; } catch { }
                if (string.IsNullOrEmpty(pptDir)) pptDir = null;

                if (storedUrl.StartsWith(RelativePathPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    string fileName = Path.GetFileName(storedUrl.Substring(RelativePathPrefix.Length).Replace('/', '\\'));
                    string fullPath = pptDir != null ? Path.Combine(pptDir, fileName) : Path.Combine(Directory.GetCurrentDirectory(), fileName);
                    return new Uri(fullPath).AbsoluteUri;
                }

                if (pptDir != null && storedUrl.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        string local = new Uri(storedUrl).LocalPath;
                        if (!string.IsNullOrEmpty(local) && !File.Exists(local))
                        {
                            string candidate = Path.Combine(pptDir, Path.GetFileName(local));
                            if (File.Exists(candidate)) return new Uri(candidate).AbsoluteUri;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return storedUrl;
        }

        private static int ParseTagInt(PowerPoint.Shape shape, string tagName, int fallback)
        {
            try
            {
                string value = PlaceholderHtmlStore.GetTag(shape, tagName);
                int result;
                return int.TryParse(value, out result) && result > 0 ? result : fallback;
            }
            catch { return fallback; }
        }

        private void ExitApp()
        {
            Cleanup();
            if (_trayIcon != null) _trayIcon.Visible = false;
            Application.Exit();
        }

        private void Cleanup()
        {
            try { if (_monitorTimer != null) _monitorTimer.Stop(); } catch { }
            try
            {
                if (_winEventHook != IntPtr.Zero) { UnhookWinEvent(_winEventHook); _winEventHook = IntPtr.Zero; }
                _winEventDelegate = null;
            }
            catch { }
            DisposeAllWebViews();
            try
            {
                if (_pptApp != null)
                {
                    _pptApp.SlideShowBegin -= OnSlideShowBegin;
                    _pptApp.SlideShowNextSlide -= OnSlideShowNextSlide;
                    _pptApp.SlideShowEnd -= OnSlideShowEnd;
                    Marshal.ReleaseComObject(_pptApp);
                }
            }
            catch { }
            _pptApp = null;
            _connected = false;
            PortableHost.Application = null;
            PortableHost.PresentationFolder = null;
            Instance = null;
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                return;
            }
            Cleanup();
            base.OnFormClosing(e);
        }
    }
}
