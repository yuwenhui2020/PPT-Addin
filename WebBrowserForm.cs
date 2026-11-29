using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Collections.Generic;

namespace PowerPointAddIn
{
    public partial class WebBrowserForm : Form
    {
        public WebBrowserForm()
        {
            InitializeComponent();
            PPTAddinCommon.AppIcon.ApplyTo(this);
            // 关闭自动缩放与自动尺寸：
            // 我们会用 SetWindowPos 以像素精确设置窗口位置和大小，
            // AutoScaleMode/AutoSize 会在不同 DPI 下二次改变尺寸，导致无法精确覆盖占位符。
            this.AutoScaleMode = AutoScaleMode.None;
            this.AutoSize = false;
            this.FormBorderStyle = FormBorderStyle.None;
            this.ShowInTaskbar = false;
            this.FormClosing += WebBrowserForm_FormClosing;
            // 注意：不要在这里调用 SetProcessDPIAware()。
            // 插件是 in-process 加载到 PowerPoint 的，强制设置“系统级 DPI 感知”
            // 会覆盖 PowerPoint 自身的“每监视器 DPI 感知 v2(PMv2)”，导致在 DPI
            // 与主屏不同的副屏上，子窗口与 WebView2 内容尺寸/清晰度异常。
            // 让 PowerPoint 的 PMv2 保持生效，子窗口会继承放映窗口所在屏幕的 DPI。
            InitializeAsync();
        }
        // 导入Windows API函数
        [DllImport("user32.dll")]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowLongPtr(IntPtr hWnd, int nIndex, IntPtr dwNewLong);
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_NOACTIVATE = 0x08000000;
        private const int WS_EX_TOPMOST = 0x00000008;
        private const int GWL_STYLE = -16;
        private const int GWL_HWNDPARENT = -8;
        private const int WS_CHILD = 0x40000000;
        private void WebBrowserForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            // 清理WebView2资源
            try
            {
                if (webView21 != null && webView21.CoreWebView2 != null)
                {
                    webView21.CoreWebView2.Stop();
                }
                webView21.Dispose();
            }
            catch
            {
                // 忽略清理错误
            }
        }
        public string CurrentUrl { get; private set; }
        // 内置 HTML 的指纹。非空表示当前显示的是 HTML 源码；为空表示显示的是网址。
        public string CurrentHtmlHash { get; private set; }

        [StructLayout(LayoutKind.Sequential)]
        private struct WinRect
        {
            public int Left, Top, Right, Bottom;
        }
        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out WinRect rect);

        // 日志写入的“安全包装”：诊断绝不能影响正常功能，任何失败都静默忽略
        private static void WriteTraceSafe(string message)
        {
            try { PowerPointAddIn.ThisAddIn.WriteTrace(message); } catch { }
        }

        // 记录当前覆盖层所依附的放映窗口句柄，便于翻页/定时刷新时重新定位，
        // 以及检测该窗口是否仍存在（演讲者视图关闭或窗口重建时句柄会失效）。
        public IntPtr OwnerHwnd { get; set; }

        // 上一次“有效定位”的结果，用于在换页过渡、窗口几何暂不可得时，
        // 仍能停留在正确位置并可见（避免退回屏幕尺寸/1px 而闪退到屏幕外导致“看不见”）。
        public int LastGoodLeft, LastGoodTop, LastGoodWidth, LastGoodHeight;
        public bool HasLastGood = false;

        // 把 localhost 归一化为 127.0.0.1：
        // Windows 上 localhost 可能优先解析到 IPv6 的 ::1，而很多本地教学/开发服务器
        // 只监听 IPv4(127.0.0.1)。导航主文档时会因“::1 失败→回退 127.0.0.1”而成功，
        // 但随后页面发起的大量“懒加载分块(动态 import 的 .async.js / chunk.css / 图片)”
        // 并发请求，容易落在 ::1 这条失败链路上、连接被重置，Chromium 将其归为
        // ERR_CACHE_READ_FAILURE —— 表现为“主包能加载、分块资源加载失败”，正常浏览器却正常。
        // 强制走 IPv4(127.0.0.1) 可彻底消除该双栈竞态。
        private static string NormalizeUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return url;
            try
            {
                var uri = new Uri(url);
                if (uri.Host.Equals("localhost", StringComparison.OrdinalIgnoreCase))
                {
                    var builder = new UriBuilder(uri) { Host = "127.0.0.1" };
                    return builder.ToString();
                }
            }
            catch { }
            return url;
        }

        /// <summary>
        /// 判断“将要导航的目标 URL”是否与当前已加载的 URL 等价（按归一化后的字符串比较）。
        /// 关键：CurrentUrl 保存的是 NormalizeUrl 后的地址（如 localhost 已改写为 127.0.0.1），
        /// 而调用方传入的可能是未归一化的原始地址。若直接用原始地址与 CurrentUrl 比较，
        /// 两者永远不相等，导致每次显示都重新导航 → 反复重载白屏（PowerPoint 浪费带宽，
        /// WPS 放映时更会因监控定时器高频触发而形成闪白屏循环）。故统一归一化后再比较。
        /// </summary>
        public bool IsCurrentUrl(string url)
        {
            return string.Equals(CurrentUrl, NormalizeUrl(url), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// 判断目标内容是否与当前已显示内容一致。
        /// HTML 用内容指纹比较，网址用归一化 URL 比较；两者绝不混用，否则会反复导航白屏。
        /// </summary>
        public bool IsCurrentContent(string url, string html, string htmlHash)
        {
            if (!string.IsNullOrEmpty(htmlHash))
                return string.Equals(CurrentHtmlHash, htmlHash, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(html);
            return string.IsNullOrEmpty(CurrentHtmlHash) && IsCurrentUrl(url);
        }

        /// <summary>
        /// 为 NavigateToString 注入 &lt;base&gt;，使内置 HTML 里的相对路径脚本/图片/样式
        /// 能正确解析：file:// 以 HTML 所在目录为基准，http(s) 以原网址为基准，
        /// 其余情况使用已映射的 http://pptaddin.local/（PPT 同目录资源）。
        /// CDN 的 https 绝对地址不受影响。
        /// </summary>
        private static string PrepareHtmlForNavigation(string html, string url)
        {
            if (string.IsNullOrEmpty(html)) return html;
            if (html.IndexOf("<base", StringComparison.OrdinalIgnoreCase) >= 0) return html;

            string baseHref = null;
            if (!string.IsNullOrEmpty(url))
            {
                if (url.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                {
                    try { baseHref = new Uri(new Uri(url), ".").AbsoluteUri; }
                    catch { }
                }
                else
                {
                    Uri absolute;
                    if (Uri.TryCreate(url, UriKind.Absolute, out absolute) &&
                        (absolute.Scheme == Uri.UriSchemeHttp || absolute.Scheme == Uri.UriSchemeHttps))
                        baseHref = absolute.AbsoluteUri;
                }
            }
            if (string.IsNullOrEmpty(baseHref)) baseHref = "http://pptaddin.local/";

            string tag = "<base href=\"" + baseHref.Replace("\"", "%22") + "\">";
            int head = html.IndexOf("<head", StringComparison.OrdinalIgnoreCase);
            if (head >= 0)
            {
                int gt = html.IndexOf('>', head);
                if (gt >= 0) return html.Insert(gt + 1, tag);
            }
            return tag + html;
        }

        /// <summary>
        /// 显示一段完整 HTML 源码。url 仍保留，用作相对资源的基准地址与回退地址。
        /// </summary>
        public void NavigateToContent(string url, string html, string htmlHash)
        {
            if (string.IsNullOrEmpty(html) || string.IsNullOrEmpty(htmlHash))
            {
                NavigateToUrl(url);
                return;
            }
            try
            {
                CurrentUrl = NormalizeUrl(url);
                CurrentHtmlHash = htmlHash;
                MapHtmlBaseFolder(CurrentUrl);
                string prepared = PrepareHtmlForNavigation(html, CurrentUrl);

                if (webView21.CoreWebView2 != null)
                {
                    webView21.CoreWebView2.NavigateToString(prepared);
                }
                else
                {
                    // 已注入 base，初始化完成后直接使用 prepared，不再二次处理。
                    _pendingHtml = prepared;
                    _pendingUrl = null;
                }
            }
            catch (Exception ex)
            {
                WriteTraceSafe($"[WebView2] 内置HTML导航失败: {ex.Message}");
                NavigateToUrl(url);
            }
        }

        /// <summary>
        /// 为内置 HTML 映射虚拟主机名，使代码里的
        /// http://pptaddin.local/xxx.png 能访问 PPT 同目录资源。
        /// </summary>
        private void MapHtmlBaseFolder(string url)
        {
            try
            {
                var core = webView21.CoreWebView2;
                if (core == null) return;

                string folder = null;
                if (!string.IsNullOrEmpty(url) && url.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                {
                    folder = Path.GetDirectoryName(new Uri(url).LocalPath);
                }
                else
                {
                    try { folder = PowerPointAddIn.Globals.ThisAddIn.Application.ActivePresentation.Path; } catch { }
                }
                if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return;

                core.SetVirtualHostNameToFolderMapping(
                    "pptaddin.local", folder,
                    Microsoft.Web.WebView2.Core.CoreWebView2HostResourceAccessKind.Allow);
                WriteTraceSafe($"[WebView2] 已映射内置HTML资源目录: {folder}");
            }
            catch (Exception ex)
            {
                // 旧版 WebView2 运行时不支持该 API 时仅影响相对资源，HTML 本体仍可显示。
                WriteTraceSafe($"[WebView2] 资源目录映射跳过: {ex.Message}");
            }
        }

        /// <summary>
        /// 把控制台/演讲者视图的控制指令以 JSON 消息发给网页。
        /// 网页可监听 window.chrome.webview 的 message 事件，并实现
        /// window.onPptAddinControl(evt) 做精确同步；未实现时使用内置回退行为。
        /// </summary>
        public void PostControlEvent(string command, int screenX, int screenY)
        {
            try
            {
                var core = webView21 == null ? null : webView21.CoreWebView2;
                if (core == null || string.IsNullOrEmpty(command)) return;

                int localX = -1, localY = -1;
                WinRect rect;
                if (GetWindowRect(Handle, out rect))
                {
                    localX = screenX - rect.Left;
                    localY = screenY - rect.Top;
                    if (localX < 0 || localY < 0 || localX > rect.Right - rect.Left || localY > rect.Bottom - rect.Top)
                    {
                        localX = -1;
                        localY = -1;
                    }
                }

                // command 来自白名单控制命令，这里仍做一次字符清理，避免破坏 JSON。
                string safeCommand = new string(command.Where(ch => char.IsLetterOrDigit(ch)).ToArray()).ToLowerInvariant();
                string json = string.Format(
                    "{{\"type\":\"pptaddin-control\",\"command\":\"{0}\",\"screenX\":{1},\"screenY\":{2},\"localX\":{3},\"localY\":{4}}}",
                    safeCommand, screenX, screenY, localX, localY);
                core.PostWebMessageAsJson(json);
            }
            catch (Exception ex)
            {
                WriteTraceSafe($"[WebView2] 控制消息发送失败: {ex.Message}");
            }
        }

        public void NavigateToUrl(string url)
        {
            try
            {
                url = NormalizeUrl(url);
                CurrentUrl = url;
                CurrentHtmlHash = null;
                _pendingHtml = null;
                if (webView21.CoreWebView2 != null)
                {
                    webView21.Source = new Uri(url);
                }
                else
                {
                    // 初始化尚未完成：记录待导航地址，InitializeAsync 完成后会补导航
                    _pendingUrl = url;
                }
            }
            catch (Exception ex)
            {
                PowerPointAddIn.ThisAddIn.WriteTrace($"[WebView2] 导航失败: {ex.Message} Url={url}");
                MessageBox.Show($"导航失败: {ex.Message}");
            }
        }

        public void AddWebView(string url, int width, int height)
        {
            AddWebViewContent(url, null, null, width, height);
        }

        /// <summary>首次创建覆盖层时显示内容（网址或内置 HTML）。</summary>
        public void AddWebViewContent(string url, string html, string htmlHash, int width, int height)
        {
            try
            {
                url = NormalizeUrl(url);

                // 本地文件：记录文件与同目录资源是否存在，便于诊断“资源加载失败”
                if (!string.IsNullOrEmpty(url) && url.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        string local = new Uri(url).LocalPath;
                        string dir = Path.GetDirectoryName(local);
                        WriteTraceSafe($"[添加网页] 本地文件={local} 存在={File.Exists(local)}");
                        if (File.Exists(local))
                        {
                            WriteTraceSafe($"[添加网页] 文件大小={new FileInfo(local).Length} 字节");
                            try
                            {
                                var siblings = Directory.GetFiles(dir).Take(30).Select(Path.GetFileName);
                                WriteTraceSafe("[添加网页] 同目录文件: " + string.Join(", ", siblings));
                            }
                            catch { }
                        }
                    }
                    catch { }
                }
                else if (!string.IsNullOrEmpty(html))
                {
                    WriteTraceSafe($"[添加网页] 内置HTML {html.Length}字符 基准地址={url}");
                }
                else
                {
                    WriteTraceSafe($"[添加网页] 远程地址={url}");
                }

                NavigateToContent(url, html, htmlHash);

                webView21.Width = width;
                webView21.Height = height;
                this.ClientSize = new System.Drawing.Size(width, height);
                webView21.Dock = DockStyle.Fill;
            }
            catch (Exception ex)
            {
                WriteTraceSafe($"[添加网页] 异常: {ex.Message} Url={url}");
                MessageBox.Show($"加载网页失败: {ex.Message}");
            }
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);

            if (this.Visible && webView21 != null && webView21.CoreWebView2 != null)
            {
            }
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try
                {
                    if (webView21 != null)
                    {
                        webView21.Dispose();
                    }
                }
                catch
                {
                    // 忽略清理错误
                }
            }
            base.Dispose(disposing);
        }
        /// <summary>
        /// 通过 PowerPoint COM 直接执行放映动作（翻页/退出）。
        /// 真机实验证明：放映窗口失焦时 PostMessage 的按键会被忽略，唯有 COM 调用有效，
        /// 且 COM 不抢走 WebView2 的键盘焦点，网页仍可继续输入。
        /// 返回 true 表示成功执行，false 表示当前无放映或 COM 不可用（调用方降级到 PostMessage）。
        /// </summary>
        private static bool ExecuteSlideShowAction(int vk)
        {
            try
            {
                var app = PowerPointAddIn.Globals.ThisAddIn.Application;
                if (app == null || app.SlideShowWindows.Count == 0) return false;
                var view = app.SlideShowWindows[1].View;
                switch (vk)
                {
                    case PPTAddinCommon.WebKeyHandoff.VK_ESCAPE:
                        view.Exit();
                        break;
                    case PPTAddinCommon.WebKeyHandoff.VK_RIGHT:
                    case PPTAddinCommon.WebKeyHandoff.VK_DOWN:
                    case PPTAddinCommon.WebKeyHandoff.VK_NEXT:     // PageDown
                        view.Next();
                        break;
                    case PPTAddinCommon.WebKeyHandoff.VK_LEFT:
                    case PPTAddinCommon.WebKeyHandoff.VK_UP:
                    case PPTAddinCommon.WebKeyHandoff.VK_PRIOR:    // PageUp
                        view.Previous();
                        break;
                    case PPTAddinCommon.WebKeyHandoff.VK_HOME:
                        view.First();
                        break;
                    case PPTAddinCommon.WebKeyHandoff.VK_END:
                        view.Last();
                        break;
                    default:
                        return false;
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        public void SetAsOverlayWindow(IntPtr parentHandle)
        {
            // 作为“拥有者窗口(owner)”附加到放映窗口，而不是 WS_CHILD 子窗口：
            // 拥有者窗口始终位于放映窗口之上、并随其移动/关闭；
            // 而 WS_CHILD 子窗口在跨“不同 DPI 的屏幕”时，其坐标会被父窗口的
            // DPI 上下文二次缩放，正是多显示器下网页“水平偏左”的根因。
            int style = GetWindowLong(this.Handle, GWL_STYLE);
            SetWindowLong(this.Handle, GWL_STYLE, style & ~WS_CHILD);

            // 设为放映窗口的拥有者（owner），保持置顶跟随
            SetWindowLongPtr(this.Handle, GWL_HWNDPARENT, parentHandle);
            OwnerHwnd = parentHandle;

            // 置顶 + 不激活
            int exStyle = GetWindowLong(this.Handle, GWL_EXSTYLE);
            SetWindowLong(this.Handle, GWL_EXSTYLE, exStyle | WS_EX_TOPMOST | WS_EX_NOACTIVATE);

            this.StartPosition = FormStartPosition.Manual;
        }

        private uint _lastDisplayDpi;

        /// <summary>
        /// 放映窗口所在显示器 DPI 变化时调用：通知 WebView2 重新计算设备缩放，
        /// 避免覆盖层跨到不同 DPI 的屏幕后网页模糊或尺寸不跟随。
        /// </summary>
        public bool RefreshDpiForMonitor()
        {
            try
            {
                IntPtr hwnd = OwnerHwnd != IntPtr.Zero ? OwnerHwnd : Handle;
                return PPTAddinCommon.WebDisplayHelper.RefreshWebViewDpi(
                    webView21, hwnd, ref _lastDisplayDpi);
            }
            catch { return false; }
        }
        // =====================================================================
        // 关键修复：WebView2 环境（Environment）必须在整个进程内【唯一共享】。
        //
        // 原实现是每个 WebBrowserForm 各自 CreateAsync 一个环境，却都指向同一个
        // userDataFolder。WebView2 明确规定：同一 user data folder 不能被多个环境
        // 同时使用。插件会为每个窗口(全屏/演讲者视图)、每张幻灯片各建一个 Form，
        // 于是出现多个环境争抢同一份缓存目录 —— 表现为：
        //   * 某些设备上网页“资源加载失败”(css/js/图片 404 或加载中断)，而正常浏览器没问题
        //   * 时好时坏、与设备性能和时序相关（正是“某些设备上可能会”的原因）
        // 现改为：静态方法惰性创建单一共享环境，所有 WebView2 控件复用它。
        // =====================================================================
        private static readonly object _environmentLock = new object();
        private static Task<Microsoft.Web.WebView2.Core.CoreWebView2Environment> _environmentTask;

        /// <summary>
        /// 获取进程内唯一共享的 WebView2 环境（线程安全、带失败重试）。
        /// </summary>
        private static Task<Microsoft.Web.WebView2.Core.CoreWebView2Environment> GetSharedEnvironmentAsync()
        {
            lock (_environmentLock)
            {
                // 已成功或正在创建中：直接复用
                if (_environmentTask != null && !_environmentTask.IsFaulted && !_environmentTask.IsCanceled)
                    return _environmentTask;

                // 上一次创建失败：清空以便后续重试
                _environmentTask = CreateEnvironmentAsync();
                return _environmentTask;
            }
        }

        private static async Task<Microsoft.Web.WebView2.Core.CoreWebView2Environment> CreateEnvironmentAsync()
        {
            string appDataPath = ResolveUserDataFolder();
            if (string.IsNullOrEmpty(appDataPath))
            {
                throw new Exception("无法创建 WebView2 用户数据目录（本地磁盘不可用或被权限阻止）。");
            }

            // 修复 ERR_CACHE_READ_FAILURE（日志中本地皮肤 PNG 等资源加载失败的根因）：
            // 上一故障期（多环境争抢同一 userDataFolder）在 Cache 里留下了损坏的缓存索引，
            // 由于之前改为“退出不再清空缓存”，这笔坏缓存被长期保留，导致每次命中都读取失败。
            // 这里只删除 HTTP 磁盘缓存子目录(Cache/GPUCache)，不删整个 userDataFolder，
            // 既清掉损坏索引，又保留 profile/cookie，且避免在浏览器运行期删整目录带来的风险。
            try
            {
                foreach (string sub in new[] { "Cache", "GPUCache", "Code Cache" })
                {
                    string subDir = Path.Combine(appDataPath, sub);
                    if (Directory.Exists(subDir))
                    {
                        Directory.Delete(subDir, true);
                        PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 已清理旧的磁盘缓存目录: {subDir}");
                    }
                }
            }
            catch (Exception cacheEx)
            {
                PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 清理旧缓存失败(忽略，不影响使用): {cacheEx.Message}");
            }

            Directory.CreateDirectory(appDataPath);

            // 权限设置仅作“尽力而为”：失败不影响后续创建（曾因 ACL 异常导致整窗白屏）。
            try
            {
                var directoryInfo = new DirectoryInfo(appDataPath);
                var directorySecurity = directoryInfo.GetAccessControl();
                directorySecurity.AddAccessRule(
                    new FileSystemAccessRule(
                        Environment.UserName,
                        FileSystemRights.FullControl,
                        InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit,
                        PropagationFlags.None,
                        AccessControlType.Allow));
                directoryInfo.SetAccessControl(directorySecurity);
            }
            catch (Exception aclEx)
            {
                PowerPointAddIn.ThisAddIn.WriteTrace($"[WebView2] 用户数据目录ACL设置失败(忽略，不影响使用): {aclEx.Message}");
            }

            // 与历史一致的运行参数（本地文件访问 / 关闭磁盘缓存 / 强制 HTTP/1.1）。
            // --disable-web-security：本地 file:// 页面通过 fetch/XHR/ES Module/Worker
            //   引用同目录资源时的同源策略拦截；--disable-cache：杜绝磁盘缓存索引损坏；
            // --disable-http2：强制 HTTP/1.1，避免某些本地服务器 HTTP/2 多路复用缺陷
            //   导致懒加载分块被截断（表现为 ERR_CACHE_READ_FAILURE）。
            string args = "--disable-web-security --allow-file-access-from-files --disable-cache --disable-http2";

            // 运行时选择：VSTO 读注册表设置（系统 / 用户自定义固定版）；
            // 便携版读 exe 同目录 webview2-portable.config（auto/custom/system）。
            var selection = WebView2RuntimeSettings.Select();
            string browserFolder = selection.Folder;
            string runtimeVer = TryRuntimeVersion(browserFolder);
            if (string.IsNullOrWhiteSpace(runtimeVer) && browserFolder != null)
            {
                // 选择阶段已做过校验，这里二次兜底：自定义/便携目录失效则直接回退系统。
                selection.Note = "WebView2 目录版本查询失败：" + browserFolder;
                browserFolder = null;
                runtimeVer = TryRuntimeVersion(null);
            }
            if (string.IsNullOrWhiteSpace(runtimeVer))
            {
                string detail = string.IsNullOrEmpty(_lastRuntimeDetectError) ? "" : " 检测详情：" + _lastRuntimeDetectError;
                string hint = IsLoaderMissing(_lastRuntimeDetectError)
                    ? "检测到 WebView2Loader.dll 加载失败：请确认程序目录完整（便携版需解压全部文件，含 runtimes 子目录）。"
                    : "请安装系统 WebView2，或在设置中指定固定版运行时目录。";
                throw new Exception("未检测到可用的 WebView2 运行时（系统运行时缺失，且自定义/便携目录不可用）。"
                    + hint + detail);
            }

            PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 开始创建 WebView2 环境, 数据目录={appDataPath}, 运行时={runtimeVer}, 目录={browserFolder ?? "(系统)"}, 参数={args}");

            Microsoft.Web.WebView2.Core.CoreWebView2Environment env;
            try
            {
                env = await Microsoft.Web.WebView2.Core.CoreWebView2Environment.CreateAsync(
                    userDataFolder: appDataPath,
                    browserExecutableFolder: browserFolder,
                    options: new Microsoft.Web.WebView2.Core.CoreWebView2EnvironmentOptions(args));
                WebView2RuntimeSettings.RecordOutcome(selection,
                    selection.CustomRequested && browserFolder != null,
                    false, env == null ? runtimeVer : env.BrowserVersionString, browserFolder, null);
            }
            catch (Exception createEx)
            {
                if (browserFolder == null) throw;
                // 自定义/便携运行时即使预检通过也可能创建失败：立即回退系统 WebView2 保底显示。
                PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 自定义/便携运行时创建失败，回退系统: {createEx.Message}");
                env = await Microsoft.Web.WebView2.Core.CoreWebView2Environment.CreateAsync(
                    userDataFolder: appDataPath,
                    browserExecutableFolder: null,
                    options: new Microsoft.Web.WebView2.Core.CoreWebView2EnvironmentOptions(args));
                WebView2RuntimeSettings.RecordOutcome(selection, false, true,
                    env == null ? null : env.BrowserVersionString, null,
                    "自定义/便携 WebView2 创建失败：" + createEx.Message);
            }

            PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 创建成功, 浏览器版本={env?.BrowserVersionString}");
            return env;
        }

        private static string _lastRuntimeDetectError;

        private static bool IsLoaderMissing(string error)
        {
            if (string.IsNullOrEmpty(error)) return false;
            return error.IndexOf("WebView2Loader", StringComparison.OrdinalIgnoreCase) >= 0
                || error.IndexOf("0x8007007E", StringComparison.OrdinalIgnoreCase) >= 0
                || error.IndexOf("找不到指定的模块", StringComparison.Ordinal) >= 0;
        }

        private static string TryRuntimeVersion(string folder)
        {
            _lastRuntimeDetectError = null;
            try
            {
                return Microsoft.Web.WebView2.Core.CoreWebView2Environment
                    .GetAvailableBrowserVersionString(folder);
            }
            catch (Exception ex)
            {
                _lastRuntimeDetectError = (folder ?? "系统") + ": " + ex.Message;
                PowerPointAddIn.ThisAddIn.WriteTrace($"[环境] 查询运行时版本失败({(folder ?? "系统")}): {ex.Message}");
                return null;
            }
        }

        /// <summary>设置变更后调用：下次放映会用新的运行时选择重建共享环境。</summary>
        public static void ResetSharedEnvironment()
        {
            lock (_environmentLock)
            {
                _environmentTask = null;
            }
        }

        /// <summary>
        /// 解析 WebView2 的 user data folder。必须位于本地磁盘；域环境可能把
        /// LocalApplicationData 重定向到网络盘（文件夹重定向），用网络路径会让
        /// 初始化失败、白屏。因此按可用性做多级回退：本地 AppData -> 程序目录 -> 系统 TEMP。
        /// </summary>
        private static string ResolveUserDataFolder()
        {
            var candidates = new List<string>();
            try { candidates.Add(Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "PowerPointAddIn", "WebView2Data")); } catch { }
            try { candidates.Add(Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory, "PowerPointAddIn_WebView2Data")); } catch { }
            try { candidates.Add(Path.Combine(
                Path.GetTempPath(), "PowerPointAddIn_WebView2Data")); } catch { }

            foreach (var dir in candidates)
            {
                try
                {
                    Directory.CreateDirectory(dir);
                    string probe = Path.Combine(dir, ".__probe");
                    File.WriteAllText(probe, "1");
                    File.Delete(probe);
                    return dir;
                }
                catch { }
            }
            return null;
        }

        /// <summary>
        /// 解析可选的“固定版本” WebView2 运行时目录。若程序同目录存在 WebView2Runtime\
        /// （解压后的固定版本，内含 WebView2Loader.dll 或 msedgewebview2.exe），优先使用，
        /// 使程序不依赖“目标电脑已安装系统 WebView2 运行时”——这是跨设备分发时
        /// “某些电脑装了也起不来”的最可靠解法。未附带则返回 null（回退系统运行时）。
        /// </summary>
        private static string ResolveBrowserExecutableFolder()
        {
            try
            {
                string root = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "WebView2Runtime");
                if (!Directory.Exists(root)) return null;
                var dirs = new List<string> { root };
                dirs.AddRange(Directory.GetDirectories(root));
                foreach (var d in dirs)
                {
                    if (File.Exists(Path.Combine(d, "WebView2Loader.dll")) ||
                        File.Exists(Path.Combine(d, "msedgewebview2.exe")))
                        return d;
                }
            }
            catch { }
            return null;
        }

        private static bool _initErrorShown = false;
        /// <summary>
        /// 把 WebView2 初始化失败明确提示给用户（只弹一次），并给出可操作建议，
        /// 避免“装了也白屏、却没有任何提示”的困惑。
        /// </summary>
        private static void ShowInitError(string detail)
        {
            PowerPointAddIn.ThisAddIn.WriteTrace($"[WebView2] 初始化失败(已提示用户): {detail}");
            if (_initErrorShown) return;
            _initErrorShown = true;
            try
            {
                MessageBox.Show(
                    "无法启动网页显示组件（WebView2）。\n\n" +
                    "常见原因：\n" +
                    "  1) 系统未安装 WebView2 运行时，或版本过低；\n" +
                    "  2) 缺少 Visual C++ 2015-2022 运行库（WebView2 依赖它）；\n" +
                    "  3) 被组策略禁用，或当前 Windows 版本过低。\n\n" +
                    "解决办法：\n" +
                    "  a) 安装 WebView2 运行时：\n     https://go.microsoft.com/fwlink/p/?LinkId=2124703\n" +
                    "  b) 安装 Visual C++ 运行库（x64 与 x86 都装）。\n\n" +
                    $"技术信息：{detail}",
                    "网页显示组件初始化失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch { }
        }

        private async void InitializeAsync()
        {
            try
            {
                var env = await GetSharedEnvironmentAsync();
                await webView21.EnsureCoreWebView2Async(env);

                var core = webView21.CoreWebView2;

                core.NavigationStarting += (s, e) =>
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[导航开始] {e.Uri}");
                core.ContentLoading += (s, e) =>
                    PowerPointAddIn.ThisAddIn.WriteTrace("[内容加载中]");
                core.DOMContentLoaded += (s, e) =>
                    PowerPointAddIn.ThisAddIn.WriteTrace("[DOM就绪]");
                core.NavigationCompleted += webView21_NavigationCompleted;
                core.NewWindowRequested += CoreWebView2_NewWindowRequested;
                core.WebResourceResponseReceived += CoreWebView2_WebResourceResponseReceived;

                // ESC 与方向键无条件交回放映窗口；PageUp/PageDown/Home/End 仅在网页
                // 没有文本输入焦点时交回（兼容翻页笔），字符/空格/回车/输入法留给网页。
                // 失焦时 PostMessage 会被 PowerPoint 忽略，改用 COM 直接翻页（见 ExecuteSlideShowAction）。
                PPTAddinCommon.WebKeyHandoff.Attach(
                    webView21, core,
                    () => OwnerHwnd,
                    vk => ExecuteSlideShowAction(vk),
                    msg => PowerPointAddIn.ThisAddIn.WriteTrace(msg));

                // 进程崩溃/无响应：“资源加载失败”的常见根因之一，必须捕获
                core.ProcessFailed += (s, e) =>
                {
                    PowerPointAddIn.ThisAddIn.WriteTrace(
                        $"[进程失败] 类型={e.ProcessFailedKind} 原因={e.Reason} 退出码={e.ExitCode} 进程={e.ProcessDescription}");
                    // 浏览器进程异常退出多为缺少 VC++ 运行库或被杀软拦截：提示一次
                    if (e.ProcessFailedKind == Microsoft.Web.WebView2.Core.CoreWebView2ProcessFailedKind.BrowserProcessExited)
                    {
                        ShowInitError($"WebView2 浏览器进程异常（{e.Reason}）。多为缺少 Visual C++ 运行库或被安全软件拦截。");
                    }
                };

                // 用 CDP 捕获浏览器控制台日志与网络失败
                // （浏览器里看到的 “Failed to load resource / CORS” 就来自这些事件）
                try
                {
                    await core.CallDevToolsProtocolMethodAsync("Runtime.enable", "{}");
                    await core.CallDevToolsProtocolMethodAsync("Log.enable", "{}");
                    await core.CallDevToolsProtocolMethodAsync("Network.enable", "{}");
                    PowerPointAddIn.ThisAddIn.WriteTrace("[诊断] CDP已启用(Runtime/Log/Network)");

                    var logRecv = core.GetDevToolsProtocolEventReceiver("Log.entryAdded");
                    logRecv.DevToolsProtocolEventReceived += (s, e) =>
                        PowerPointAddIn.ThisAddIn.WriteTrace($"[控制台Log] {e.ParameterObjectAsJson}");

                    var excRecv = core.GetDevToolsProtocolEventReceiver("Runtime.exceptionThrown");
                    excRecv.DevToolsProtocolEventReceived += (s, e) =>
                        PowerPointAddIn.ThisAddIn.WriteTrace($"[JS异常] {e.ParameterObjectAsJson}");

                    var failRecv = core.GetDevToolsProtocolEventReceiver("Network.loadingFailed");
                    failRecv.DevToolsProtocolEventReceived += (s, e) =>
                        PowerPointAddIn.ThisAddIn.WriteTrace($"[网络加载失败] {e.ParameterObjectAsJson}");

                    // 记录 localhost 的 HTTP 响应状态码：若服务器真的返回了 200 但该资源
                    // 随后又出现在“网络加载失败”里，说明响应在传输中途被截断/连接被重置；
                    // 若根本没有“网络响应”记录，说明请求根本没到达服务器（连接层问题）。
                    // 据此可区分“服务器侧”与“传输层”根因。
                    var respRecv = core.GetDevToolsProtocolEventReceiver("Network.responseReceived");
                    respRecv.DevToolsProtocolEventReceived += (s, e) =>
                    {
                        try
                        {
                            string json = e.ParameterObjectAsJson ?? "";
                            if (json.Contains("127.0.0.1") || json.Contains("localhost"))
                                PowerPointAddIn.ThisAddIn.WriteTrace($"[网络响应] {json}");
                        }
                        catch { }
                    };
                }
                catch (Exception cdpEx)
                {
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[诊断] CDP启用失败(仅影响诊断采集): {cdpEx.Message}");
                }

                // 注册控制桥（演讲者视图/大屏同步操控）
                try
                {
                    await core.AddScriptToExecuteOnDocumentCreatedAsync(ControlBridgeScript);
                    PowerPointAddIn.ThisAddIn.WriteTrace("[WebView2] 控制桥脚本已注册");
                }
                catch (Exception bridgeEx)
                {
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[WebView2] 控制桥注册失败: {bridgeEx.Message}");
                }

                PowerPointAddIn.ThisAddIn.WriteTrace("[WebView2] 控件初始化完成(共享环境)");

                // 若在初始化完成前就已经调用过 AddWebView/NavigateToUrl，此处补一次导航
                if (!string.IsNullOrEmpty(_pendingHtml))
                {
                    string html = _pendingHtml;
                    _pendingHtml = null;
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[补导航] 内置HTML {html.Length}字符");
                    core.NavigateToString(html);
                }
                else if (!string.IsNullOrEmpty(_pendingUrl))
                {
                    string pending = NormalizeUrl(_pendingUrl);
                    _pendingUrl = null;
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[补导航] {pending}");
                    core.Navigate(pending);
                }
            }
            catch (Exception ex)
            {
                ShowInitError(ex?.Message ?? ex?.ToString());
            }
        }

        // 初始化完成前待导航的 URL / HTML
        private string _pendingUrl;
        private string _pendingHtml;

        // 注入到每个网页的控制桥：网页可实现 onPptAddinControl 精确同步演讲者视图与放映大屏；
        // 未实现时使用内置的 DOM 点击/方向键回退行为，保证“同步操控”开箱即用。
        private const string ControlBridgeScript = @"
(function () {
    if (window.__pptaddinBridgeInstalled) return;
    window.__pptaddinBridgeInstalled = true;
    if (!window.chrome || !window.chrome.webview) return;
    window.chrome.webview.addEventListener('message', function (e) {
        var d = e.data;
        if (!d || d.type !== 'pptaddin-control') return;
        if (typeof window.onPptAddinControl === 'function') {
            window.onPptAddinControl(d);
            return;
        }
        var cmd = d.command;
        if (cmd === 'click' && typeof d.localX === 'number' && d.localX >= 0) {
            var el = document.elementFromPoint(d.localX, d.localY);
            if (el && typeof el.click === 'function') { el.click(); return; }
        }
        var key = null;
        if (cmd === 'next' || cmd === 'right') key = 'ArrowRight';
        else if (cmd === 'prev' || cmd === 'left') key = 'ArrowLeft';
        else if (cmd === 'first' || cmd === 'home') key = 'Home';
        else if (cmd === 'last' || cmd === 'end') key = 'End';
        if (key) document.dispatchEvent(new KeyboardEvent('keydown', { key: key, bubbles: true }));
    });
})();";

        /// <summary>
        /// 记录资源加载失败（4xx/5xx），便于排查“资源加载失败”的具体 URL。
        /// 日志：%LOCALAPPDATA%\PPT-Addin\webview.log
        /// </summary>
        private void CoreWebView2_WebResourceResponseReceived(
            object sender, Microsoft.Web.WebView2.Core.CoreWebView2WebResourceResponseReceivedEventArgs e)
        {
            try
            {
                var response = e.Response;
                if (response != null && response.StatusCode >= 400)
                {
                    string reason = null;
                    try { reason = response.ReasonPhrase; } catch { }
                    PowerPointAddIn.ThisAddIn.WriteTrace(
                        $"[资源失败] Status={response.StatusCode} {reason} Url={e.Request?.Uri} 方法={e.Request?.Method}");
                }
            }
            catch { }
        }
        private void CoreWebView2_NewWindowRequested(object sender,Microsoft.Web.WebView2.Core.CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            webView21.CoreWebView2.Navigate(e.Uri);
        }
        private void webView21_NavigationCompleted(object sender, Microsoft.Web.WebView2.Core.CoreWebView2NavigationCompletedEventArgs e)
        {
            try
            {
                if (!e.IsSuccess)
                {
                    // 记录失败详情：WebErrorStatus 能直接指明是被拦截、文件不存在还是网络问题
                    PowerPointAddIn.ThisAddIn.WriteTrace(
                        $"[WebView2] 导航失败 IsSuccess=false Status={e.WebErrorStatus} HttpStatus={e.HttpStatusCode} Url={CurrentUrl}");
                }
                else
                {
                    PowerPointAddIn.ThisAddIn.WriteTrace($"[WebView2] 导航成功 Url={CurrentUrl}");
                }
            }
            catch { }
        }
        
    }
}