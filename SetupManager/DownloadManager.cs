using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace PPTAddinSetup
{
    /// <summary>
    /// 下载状态机。UI 通过状态显示按钮可用性，下载器内部用事件驱动暂停/继续/取消。
    /// </summary>
    internal enum DownloadState
    {
        Idle,
        Downloading,
        Paused,
        Verifying,
        Completed,
        Failed,
        Cancelled
    }

    /// <summary>
    /// 下载进度快照：百分比、已收字节、总字节、实时速度（字节/秒）、已用时间、阶段说明。
    /// UI 只读取此对象，不直接访问下载器内部状态。
    /// </summary>
    internal class DownloadReport
    {
        public int Percent;
        public long BytesReceived;
        public long TotalBytes;
        public double SpeedBytesPerSecond;
        public TimeSpan Elapsed;
        public string Phase;
        public bool IsResume;
    }

    /// <summary>
    /// 可控制的 HTTP 下载器：支持暂停 / 继续 / 取消、断点续传（HTTP Range）、
    /// 实时速度计算、SHA256 校验、原子落地。供 WebView2 运行时与更新包下载共用。
    /// </summary>
    internal class ManagedDownloader
    {
        private readonly object _stateLock = new object();
        private CancellationTokenSource _cts;
        private ManualResetEventSlim _resumeGate;
        private HttpWebRequest _currentRequest;
        private DownloadState _state = DownloadState.Idle;

        public DownloadState State
        {
            get { lock (_stateLock) return _state; }
        }

        public bool IsBusy
        {
            get
            {
                var s = State;
                return s == DownloadState.Downloading || s == DownloadState.Paused || s == DownloadState.Verifying;
            }
        }

        private void SetState(DownloadState s)
        {
            lock (_stateLock) _state = s;
        }

        /// <summary>开始下载。此方法应在后台线程调用；progress 回调由调用方封送回 UI。</summary>
        public bool Download(string url, string dest, string sha256, Action<DownloadReport> progress)
        {
            Cancel(); // 若上一次任务仍在，先终止
            _cts = new CancellationTokenSource();
            _resumeGate = new ManualResetEventSlim(true);
            var token = _cts.Token;
            var temp = dest + ".partial";
            var sw = Stopwatch.StartNew();

            try
            {
                // 只接受 HTTPS 下载地址，防止明文 HTTP 被中间人替换安装包（本程序以管理员权限运行）。
                if (!IsHttpsUrl(url))
                    throw new InvalidOperationException(L10n.T("下载失败：只允许 HTTPS 地址， refusing insecure URL.",
                                                               "Download refused: HTTPS required."));

                SetState(DownloadState.Downloading);
                var dir = Path.GetDirectoryName(dest);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

                long existing = File.Exists(temp) ? new FileInfo(temp).Length : 0;
                long total = -1;
                bool isResume = false;
                HttpWebResponse resp = null;
                // 最多两次：第一次尝试断点续传；若服务器不支持或 Content-Range 不匹配，
                // 丢弃 partial 后不带 Range 重新完整下载。
                for (int attempt = 0; attempt < 2 && resp == null; attempt++)
                {
                    var req = (HttpWebRequest)WebRequest.Create(url);
                    req.Timeout = 30000;
                    req.ReadWriteTimeout = 30000;
                    req.UserAgent = "PPTAddin-SetupManager/1.0";
                    req.Accept = "*/*";
                    _currentRequest = req;
                    if (attempt == 0 && existing > 0) req.AddRange(existing); // 断点续传

                    HttpWebResponse candidate;
                    try
                    {
                        candidate = (HttpWebResponse)req.GetResponse();
                    }
                    catch (WebException wex) when (wex.Response is HttpWebResponse && attempt == 0 && existing > 0)
                    {
                        ((HttpWebResponse)wex.Response).Dispose();
                        existing = 0;
                        if (File.Exists(temp)) File.Delete(temp);
                        continue; // 第二次不带 Range 重试
                    }

                    if (candidate.StatusCode != HttpStatusCode.OK && candidate.StatusCode != HttpStatusCode.PartialContent)
                    {
                        candidate.Dispose();
                        throw new IOException("HTTP " + (int)candidate.StatusCode);
                    }

                    isResume = candidate.StatusCode == HttpStatusCode.PartialContent && existing > 0;
                    if (isResume)
                    {
                        // 服务器返回的 Content-Range 起始偏移必须与本地断点一致，
                        // 否则这次响应是从错误偏移开始的片段，丢弃 partial 重新完整下载。
                        string cr = candidate.Headers[HttpResponseHeader.ContentRange];
                        long start;
                        if (!TryParseContentRangeStart(cr, out start) || start != existing)
                        {
                            candidate.Dispose();
                            existing = 0;
                            if (File.Exists(temp)) File.Delete(temp);
                            continue; // 第二次不带 Range 重试
                        }
                    }
                    resp = candidate;
                }
                if (resp == null) throw new IOException("下载响应无效（多次重试失败）。");
                using (resp)
                {
                    if (!isResume) existing = 0;
                    long lengthHeader = resp.ContentLength;
                    total = isResume && lengthHeader > 0 ? existing + lengthHeader : lengthHeader;

                    var fileMode = isResume ? FileMode.Append : FileMode.Create;
                    using (var src = resp.GetResponseStream())
                    using (var fs = new FileStream(temp, fileMode, FileAccess.Write, FileShare.Read))
                    {
                        var buffer = new byte[81920];
                        long received = existing;
                        long lastBytes = existing;
                        long lastTicks = sw.ElapsedTicks;
                        double speed = 0;
                        int n;
                        while ((n = src.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            token.ThrowIfCancellationRequested();
                            // 暂停门：暂停时阻塞读取线程，取消时可立即退出
                            _resumeGate.Wait(Timeout.Infinite, token);

                            fs.Write(buffer, 0, n);
                            received += n;

                            var nowTicks = sw.ElapsedTicks;
                            double secs = (double)(nowTicks - lastTicks) / Stopwatch.Frequency;
                            if (secs >= 0.25)
                            {
                                double instant = (received - lastBytes) / secs;
                                speed = speed <= 0 ? instant : (speed * 0.7 + instant * 0.3); // 平滑
                                lastBytes = received;
                                lastTicks = nowTicks;
                            }
                            if (progress != null)
                            {
                                var report = new DownloadReport
                                {
                                    Percent = total > 0 ? (int)(received * 100 / total) : 0,
                                    BytesReceived = received,
                                    TotalBytes = total,
                                    SpeedBytesPerSecond = speed,
                                    Elapsed = sw.Elapsed,
                                    Phase = L10n.T("正在下载", "Downloading"),
                                    IsResume = isResume
                                };
                                progress(report);
                            }
                        }
                        fs.Flush(true);
                    }
                }

                token.ThrowIfCancellationRequested();
                SetState(DownloadState.Verifying);
                if (progress != null)
                    progress(new DownloadReport { Percent = 99, BytesReceived = total, TotalBytes = total, Elapsed = sw.Elapsed, Phase = L10n.T("校验文件完整性...", "Verifying integrity...") });

                if (!string.IsNullOrWhiteSpace(sha256))
                {
                    var actual = ComputeSha256(temp);
                    if (!string.Equals(actual, sha256.Trim(), StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException(L10n.T("SHA256 校验失败：期望 ", "SHA256 mismatch: expected ") + sha256 + L10n.T("，实际 ", ", got ") + actual);
                }

                if (File.Exists(dest)) File.Delete(dest);
                File.Move(temp, dest); // 原子落地
                SetState(DownloadState.Completed);
                if (progress != null)
                    progress(new DownloadReport { Percent = 100, BytesReceived = new FileInfo(dest).Length, TotalBytes = new FileInfo(dest).Length, Elapsed = sw.Elapsed, Phase = L10n.T("下载完成", "Download complete") });
                return true;
            }
            catch (OperationCanceledException)
            {
                SetState(DownloadState.Cancelled);
                if (progress != null)
                    progress(new DownloadReport { Phase = L10n.T("已取消，断点保留可继续", "Cancelled; partial file kept for resume") });
                return false;
            }
            catch (Exception ex)
            {
                SetState(DownloadState.Failed);
                if (progress != null)
                    progress(new DownloadReport { Phase = L10n.T("下载失败：", "Download failed: ") + ex.Message });
                return false;
            }
            finally
            {
                _currentRequest = null;
            }
        }

        /// <summary>暂停：阻塞读取线程，已下载部分保留在 .partial 文件中。</summary>
        public void Pause()
        {
            if (State == DownloadState.Downloading && _resumeGate != null)
            {
                _resumeGate.Reset();
                SetState(DownloadState.Paused);
            }
        }

        /// <summary>继续：放开暂停门；再次下载时会用 Range 从断点续传。</summary>
        public void Resume()
        {
            if (State == DownloadState.Paused && _resumeGate != null)
            {
                _resumeGate.Set();
                SetState(DownloadState.Downloading);
            }
        }

        /// <summary>取消：中止当前请求并使暂停立即退出；.partial 文件保留。</summary>
        public void Cancel()
        {
            try
            {
                if (_cts != null && !_cts.IsCancellationRequested) _cts.Cancel();
                if (_resumeGate != null) _resumeGate.Set();
                if (_currentRequest != null) _currentRequest.Abort();
            }
            catch { }
            if (IsBusy) SetState(DownloadState.Cancelled);
        }

        /// <summary>解析 Content-Range: bytes START-END/TOTAL 的起始偏移。</summary>
        private static bool TryParseContentRangeStart(string header, out long start)
        {
            start = 0;
            if (string.IsNullOrWhiteSpace(header)) return false;
            var m = System.Text.RegularExpressions.Regex.Match(header, @"^bytes\s+(\d+)-\d+/(?:\d+|\*)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (!m.Success) return false;
            return long.TryParse(m.Groups[1].Value, out start);
        }

        /// <summary>仅允许 https  scheme 的绝对 URL，拒绝 http/ftp/file 等不安全来源。</summary>
        internal static bool IsHttpsUrl(string url)
        {
            Uri uri;
            return !string.IsNullOrWhiteSpace(url) &&
                   Uri.TryCreate(url, UriKind.Absolute, out uri) &&
                   string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase);
        }

        public static string ComputeSha256(string path)
        {
            using (var sha = SHA256.Create())
            using (var fs = File.OpenRead(path))
            {
                var hash = sha.ComputeHash(fs);
                var sb = new StringBuilder(hash.Length * 2);
                foreach (var b in hash) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }

        /// <summary>把字节/秒格式化为可读速度。</summary>
        public static string FormatSpeed(double bytesPerSecond)
        {
            if (bytesPerSecond <= 0) return "-- KB/s";
            if (bytesPerSecond >= 1024 * 1024) return (bytesPerSecond / 1024 / 1024).ToString("0.00") + " MB/s";
            return (bytesPerSecond / 1024).ToString("0") + " KB/s";
        }

        /// <summary>把字节数格式化为可读大小。</summary>
        public static string FormatSize(long bytes)
        {
            if (bytes >= 102L * 1024 * 1024) return (bytes / 1024.0 / 1024 / 1024).ToString("0.00") + " GB";
            if (bytes >= 1024 * 1024) return (bytes / 1024.0 / 1024).ToString("0.00") + " MB";
            return (bytes / 1024.0).ToString("0") + " KB";
        }

        /// <summary>
        /// 用系统 expand.exe 解包固定版本运行时 CAB（微软推荐方式，避免资源管理器解包破坏目录结构）。
        /// 解包后校验 msedgewebview2.exe 是否存在，失败抛异常。
        /// </summary>
        public static void ExpandRuntimeCab(string cabPath, string targetDir)
        {
            if (!File.Exists(cabPath)) throw new FileNotFoundException(L10n.T("找不到运行时 CAB 包：", "Runtime CAB not found: ") + cabPath, cabPath);
            Directory.CreateDirectory(targetDir);
            try
            {
                var psi = new ProcessStartInfo("expand.exe", "\"" + cabPath + "\" -F:* \"" + targetDir + "\"")
                {
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };
                using (var p = Process.Start(psi))
                {
                    var stdout = p.StandardOutput.ReadToEnd();
                    var stderr = p.StandardError.ReadToEnd();
                    p.WaitForExit(300000);
                    if (p.ExitCode != 0)
                        throw new InvalidOperationException(L10n.T("expand 解包失败：", "expand failed: ") + stderr + " " + stdout);
                }
            }
            catch (InvalidOperationException) { throw; }
            catch (Exception ex)
            {
                throw new InvalidOperationException(L10n.T("解包运行时失败：", "Failed to expand runtime: ") + ex.Message, ex);
            }
            if (!File.Exists(Path.Combine(targetDir, "msedgewebview2.exe")))
                throw new InvalidOperationException(L10n.T("解包后未找到 msedgewebview2.exe，CAB 包可能不是 WebView2 固定版本运行时。",
                                                          "msedgewebview2.exe not found after expansion; the CAB may not be a WebView2 fixed-version runtime."));
        }
    }
}
