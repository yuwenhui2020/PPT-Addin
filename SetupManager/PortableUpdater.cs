using System;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace PPTAddinSetup
{
    /// <summary>
    /// 便携版下载源（参照 AhoChatA 的 GitHub 版本管理）：
    ///   · version.md / release.md 经 gh-proxy 加速读取，blob 页面 HTML 做纯文本兜底；
    ///   · 分段数值比较版本，缺失段视为 -1（1.0 &lt; 1.0.0 &lt; 1.10）；
    ///   · 下载链接指向 GitHub Releases 的 PPTAddinPortable-v&lt;版本&gt;.zip；
    ///   · 全部网络失败时静默返回，由调用方决定是否提示用户。
    /// </summary>
    internal class PortableUpdater
    {
        private const string Proxy = "https://gh-proxy.org/";
        private const string RepoBlob = "https://github.com/yuwenhui2020/PPT-Addin/blob/main/";
        private const string RepoRaw = "https://raw.githubusercontent.com/yuwenhui2020/PPT-Addin/main/";
        private const string ReleaseDownload = "https://github.com/yuwenhui2020/PPT-Addin/releases/download/";
        public const string ReleasesPage = "https://github.com/yuwenhui2020/PPT-Addin/releases";

        // 与仓库根目录 version.md、build.bat 打包文件名保持一致。
        public const string EmbeddedVersion = "1.0.0.11";
        private const string ZipAssetFormat = "PPTAddinPortable-v{0}.zip";

        /// <summary>本机内嵌版本；安装目录存在 version.txt 时优先取它。</summary>
        public static string CurrentVersion(string installDir)
        {
            try
            {
                var path = Path.Combine(installDir ?? "", "version.txt");
                if (File.Exists(path))
                {
                    var text = File.ReadAllText(path);
                    var v = FirstVersion(text);
                    if (!string.IsNullOrEmpty(v)) return v;
                }
            }
            catch { }
            return EmbeddedVersion;
        }

        /// <summary>按 . 分段数值比较；缺失段视为 -1，故 1.0 &lt; 1.0.0 &lt; 1.10。</summary>
        public static int CompareVersion(string a, string b)
        {
            var sa = SplitVersion(a);
            var sb = SplitVersion(b);
            var n = Math.Max(sa.Length, sb.Length);
            for (var i = 0; i < n; i++)
            {
                var av = i < sa.Length ? sa[i] : -1;
                var bv = i < sb.Length ? sb[i] : -1;
                if (av != bv) return av > bv ? 1 : -1;
            }
            return 0;
        }

        private static int[] SplitVersion(string v)
        {
            if (string.IsNullOrWhiteSpace(v)) return new int[0];
            var m = Regex.Match(v.Trim(), @"(\d+(?:\.\d+)*)");
            if (!m.Success) return new int[0];
            var parts = m.Groups[1].Value.Split('.');
            var result = new int[parts.Length];
            for (var i = 0; i < parts.Length; i++)
            {
                int n;
                result[i] = int.TryParse(parts[i], out n) ? n : 0;
            }
            return result;
        }

        /// <summary>读取仓库文本文件：先试 gh-proxy + blob，再试 raw；HTML 页面清洗为纯文本。</summary>
        public static string FetchText(string fileName)
        {
            var urls = new[]
            {
                Proxy + RepoBlob + fileName,
                Proxy + RepoRaw + fileName,
                RepoRaw + fileName
            };
            foreach (var url in urls)
            {
                try
                {
                    var text = HttpGetText(url, 9000);
                    var cleaned = CleanRemoteText(text);
                    if (!string.IsNullOrWhiteSpace(cleaned)) return cleaned;
                }
                catch { }
            }
            return null;
        }

        /// <summary>从 GitHub blob HTML / markdown 中提取文件内容文本。</summary>
        private static string CleanRemoteText(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            var s = raw.Trim();
            if (s.StartsWith("<", StringComparison.Ordinal) ||
                s.IndexOf("<html", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                var sb = new StringBuilder();
                foreach (Match td in Regex.Matches(s, @"<td[^>]*>(.*?)</td>",
                    RegexOptions.Singleline | RegexOptions.IgnoreCase))
                {
                    var t = Regex.Replace(td.Groups[1].Value, @"<[^>]+>", "");
                    t = WebUtility.HtmlDecode(t);
                    if (!string.IsNullOrWhiteSpace(t)) sb.AppendLine(t.Trim());
                }
                s = sb.ToString().Trim();
                if (string.IsNullOrWhiteSpace(s)) return null;
            }
            s = Regex.Replace(s, @"^```[a-zA-Z]*\s*", "", RegexOptions.Multiline);
            s = Regex.Replace(s, @"```\s*$", "", RegexOptions.Multiline);
            s = Regex.Replace(s, @"^\s*#+\s*", "", RegexOptions.Multiline);
            return s.Replace("\uFEFF", "").Trim();
        }

        private static string HttpGetText(string url, int timeoutMs)
        {
            var req = (HttpWebRequest)WebRequest.Create(url);
            req.Timeout = timeoutMs;
            req.ReadWriteTimeout = timeoutMs;
            req.UserAgent = "PPTAddin-SetupManager/1.0";
            req.Accept = "text/plain,text/markdown,*/*";
            using (var resp = (HttpWebResponse)req.GetResponse())
            {
                if (resp.StatusCode != HttpStatusCode.OK) return null;
                using (var reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8, true))
                    return reader.ReadToEnd();
            }
        }

        /// <summary>取远端最新版本号；无法识别时返回 null。</summary>
        public static string FetchVersion()
        {
            return FirstVersion(FetchText("version.md"));
        }

        /// <summary>取远端发行说明（截断到 400 字，避免弹窗过长）。</summary>
        public static string FetchReleaseNotes()
        {
            var notes = FetchText("release.md");
            if (string.IsNullOrWhiteSpace(notes)) return null;
            notes = notes.Trim();
            return notes.Length > 400 ? notes.Substring(0, 400) + "…" : notes;
        }

        private static string FirstVersion(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            var m = Regex.Match(text, @"(\d+(?:\.\d+){0,5})");
            return m.Success ? m.Groups[1].Value : null;
        }

        /// <summary>远端版本号 → gh-proxy 加速的 Releases ZIP 下载地址。</summary>
        public static string BuildDownloadUrl(string version)
        {
            var v = string.IsNullOrWhiteSpace(version) ? EmbeddedVersion : version.Trim();
            return Proxy + ReleaseDownload + "v" + v + "/" + string.Format(ZipAssetFormat, v);
        }

        /// <summary>ZIP 落地目录：当前用户本地AppData，避免安装目录只读。</summary>
        public static string DownloadDirectory()
        {
            var root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (string.IsNullOrEmpty(root)) root = Path.GetTempPath();
            var dir = Path.Combine(root, "PPT-Addin", "downloads");
            Directory.CreateDirectory(dir);
            return dir;
        }

        public static string ZipPath(string version)
        {
            var v = string.IsNullOrWhiteSpace(version) ? EmbeddedVersion : FirstVersion(version) ?? version.Trim();
            return Path.Combine(DownloadDirectory(), string.Format(ZipAssetFormat, v));
        }

        /// <summary>后台下载 ZIP；复用可暂停下载器，支持断点续传与实时进度。</summary>
        public static bool Download(string url, string version, Action<DownloadReport> progress, out string error)
        {
            error = null;
            try
            {
                if (string.IsNullOrWhiteSpace(url))
                    throw new InvalidOperationException("empty download url");
                var dest = ZipPath(version);
                var downloader = new ManagedDownloader();
                if (!downloader.Download(url, dest, null, progress))
                {
                    error = "download failed";
                    return false;
                }
                return File.Exists(dest) && new FileInfo(dest).Length > 0;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
