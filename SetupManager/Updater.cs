using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace PPTAddinSetup
{
    /// <summary>
    /// 自动更新引擎（借鉴 AhoChatA 的版本比较/节流/下载骨架，并补齐其缺失的校验与槽切换）。
    /// 版本清单为纯文本 JSON：{"version":"1.0.0.5","url":"...zip","sha256":"...","notes":"..."}
    /// 托管于 GitHub raw；失败时依次尝试 gh-proxy 与直连。
    /// </summary>
    internal class Updater
    {
        public delegate void ProgressCallback(int percent, string message);

        private const string RepoRaw = "https://raw.githubusercontent.com/yuwenhui2020/PPT-Addin/main/";
        private const string Proxy = "https://gh-proxy.org/";
        private const string ManifestName = "update.json";
        private const string CheckStampFile = "last_update_check.txt";
        private static readonly TimeSpan CheckInterval = TimeSpan.FromDays(1);

        private readonly string _installDir;
        private readonly SlotManager _slots;

        public Updater(string installDir)
        {
            _installDir = installDir;
            _slots = new SlotManager(installDir);
        }

        internal class UpdateInfo
        {
            public string Version;
            public string Url;
            public string Sha256;
            public string Notes;
        }

        /// <summary>版本比较：1.0 &lt; 1.0.0 &lt; 1.0.1 &lt; 1.1 &lt; 1.10，缺失段按 0 计。</summary>
        public static int CompareVersion(string a, string b)
        {
            var sa = SplitVersion(a);
            var sb = SplitVersion(b);
            var n = Math.Max(sa.Length, sb.Length);
            for (var i = 0; i < n; i++)
            {
                var av = i < sa.Length ? sa[i] : 0;
                var bv = i < sb.Length ? sb[i] : 0;
                if (av != bv) return av > bv ? 1 : -1;
            }
            return 0;
        }

        /// <summary>
        /// 严格版本号：仅接受 ^\d{1,5}(\.\d{1,5}){0,3}$。
        /// 拒绝含 \, /, .. 或任意文本的字符串，防止远端版本被拼进本地文件路径造成穿越。
        /// </summary>
        internal static bool IsValidVersion(string v)
        {
            return !string.IsNullOrWhiteSpace(v) &&
                   System.Text.RegularExpressions.Regex.IsMatch(v.Trim(), @"^\d{1,5}(\.\d{1,5}){0,3}$");
        }

        /// <summary>合法的 64 位小写十六进制 SHA256。</summary>
        internal static bool IsValidSha256(string s)
        {
            return !string.IsNullOrWhiteSpace(s) &&
                   System.Text.RegularExpressions.Regex.IsMatch(s.Trim(), @"^[0-9a-fA-F]{64}$");
        }

        private static int[] SplitVersion(string v)
        {
            // 只解析严格格式的版本号，避免从任意文本中截取数字（例如路径穿越字符串）。
            if (!IsValidVersion(v)) return new int[0];
            var parts = v.Trim().Split('.');
            var result = new int[parts.Length];
            for (var i = 0; i < parts.Length; i++) result[i] = int.Parse(parts[i]);
            return result;
        }

        /// <summary>读取远端版本清单；多 URL 兜底，全部失败返回 null（静默跳过，不打扰用户）。</summary>
        public UpdateInfo FetchManifest()
        {
            var urls = new[] { Proxy + RepoRaw + ManifestName, RepoRaw + ManifestName };
            foreach (var url in urls)
            {
                try
                {
                    var text = HttpGetText(url, 8000);
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    return ParseManifest(text);
                }
                catch { }
            }
            return null;
        }

        private static UpdateInfo ParseManifest(string json)
        {
            // 使用 .NET Framework 自带 JavaScriptSerializer，避免额外依赖
            var serializer = new System.Web.Script.Serialization.JavaScriptSerializer();
            var dict = serializer.DeserializeObject(json) as Dictionary<string, object>;
            if (dict == null) return null;
            var info = new UpdateInfo();
            object tmp;
            if (dict.TryGetValue("version", out tmp)) info.Version = CleanRemoteText(tmp as string);
            if (dict.TryGetValue("url", out tmp)) info.Url = CleanRemoteText(tmp as string);
            if (dict.TryGetValue("sha256", out tmp)) info.Sha256 = CleanRemoteText(tmp as string);
            if (dict.TryGetValue("notes", out tmp)) info.Notes = CleanRemoteText(tmp as string);

            // 拒绝畸形清单：版本必须严格合法，下载地址必须 HTTPS。
            // 这两项在下游会参与本地路径拼接与管理员权限下载，必须在此收紧。
            if (!IsValidVersion(info.Version)) return null;
            Uri parsed;
            if (!Uri.TryCreate(info.Url, UriKind.Absolute, out parsed) ||
                !string.Equals(parsed.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                return null;
            return info;
        }

        private static string CleanRemoteText(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            return s.Replace("\uFEFF", "").Replace("\u200B", "").Trim();
        }

        private static string HttpGetText(string url, int timeoutMs)
        {
            var req = (HttpWebRequest)WebRequest.Create(url);
            req.Timeout = timeoutMs;
            req.ReadWriteTimeout = timeoutMs;
            req.UserAgent = "PPTAddin-SetupManager/1.0";
            req.Accept = "application/json,text/plain,*/*";
            using (var resp = (HttpWebResponse)req.GetResponse())
            {
                if (resp.StatusCode != HttpStatusCode.OK) return null;
                using (var reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8, true))
                    return reader.ReadToEnd();
            }
        }

        /// <summary>是否到达自动检查时间（节流，默认每天一次）。</summary>
        public bool ShouldAutoCheck()
        {
            try
            {
                var path = Path.Combine(_installDir, CheckStampFile);
                if (!File.Exists(path)) return true;
                var ticksText = File.ReadAllText(path).Trim();
                long ticks;
                if (!long.TryParse(ticksText, out ticks)) return true;
                return DateTime.UtcNow - new DateTime(ticks, DateTimeKind.Utc) >= CheckInterval;
            }
            catch { return true; }
        }

        public void MarkChecked()
        {
            try
            {
                File.WriteAllText(Path.Combine(_installDir, CheckStampFile), DateTime.UtcNow.Ticks.ToString());
            }
            catch { }
        }

        /// <summary>
        /// 执行更新：下载到非激活槽 → 校验 SHA256 → 切换指针 → 改写注册表 Manifest。
        /// 返回新的激活槽名（A/B），失败抛异常。
        /// </summary>
        public string ApplyUpdate(UpdateInfo info, ProgressCallback progress)
        {
            if (info == null || string.IsNullOrEmpty(info.Url))
                throw new InvalidOperationException("update manifest has no download url");
            // 清单在解析时已校验版本与 URL；此处再次校验以防调用方直接构造 UpdateInfo。
            if (!IsValidVersion(info.Version))
                throw new InvalidOperationException("invalid version in update manifest");
            if (!IsValidSha256(info.Sha256))
                throw new InvalidOperationException("update manifest has no valid SHA256; refusing unverified package");

            var inactive = _slots.GetInactiveSlot();
            var pkgDir = Path.Combine(_installDir, "updates");
            Directory.CreateDirectory(pkgDir);
            // 文件名使用固定名，绝不拼接远端版本字符串（防止 "..\\" 造成路径穿越）。
            var zipPath = Path.GetFullPath(Path.Combine(pkgDir, "update-package.zip"));
            var pkgRoot = Path.GetFullPath(pkgDir) + Path.DirectorySeparatorChar;
            if (!zipPath.StartsWith(pkgRoot, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("resolved package path escapes update directory");

            DownloadFile(info.Url, zipPath, progress);
            // 管理员权限下强制校验哈希：无效/不匹配的包一律拒绝落地执行。
            var actual = ComputeSha256(zipPath);
            if (!string.Equals(actual, info.Sha256.Trim(), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("SHA256 mismatch: expected " + info.Sha256 + ", got " + actual);

            // 解压到非激活槽
            var targetSlot = _slots.SlotPath(inactive);
            if (Directory.Exists(targetSlot)) Directory.Delete(targetSlot, true);
            Directory.CreateDirectory(targetSlot);
            ExtractZip(zipPath, targetSlot, progress);

            if (!_slots.SlotIsUsable(inactive))
                throw new InvalidOperationException("updated slot is missing PowerPointAddIn.vsto or .dll");

            // 切换指针 + 版本 + 注册表 Manifest
            _slots.WriteVersion(info.Version);
            _slots.SetCurrentSlot(inactive);

            // 便携版不参与 A/B 槽切换，直接从新槽刷新根目录的 protable 文件夹。
            // 这样更新后的便携版与 VSTO 版版本一致，且不会影响正在运行的旧槽 DLL。
            try
            {
                string src = Path.Combine(targetSlot, "protable");
                if (Directory.Exists(src))
                {
                    string dst = Path.Combine(_installDir, "protable");
                    if (Directory.Exists(dst)) Directory.Delete(dst, true);
                    CopyDirectoryRecursive(src, dst, null);
                }
            }
            catch { }

            var manifest = RegistryWriter.BuildManifest(_slots.VstoPath(inactive));
            RegistryWriter.UpdateManifest(manifest);
            MarkChecked();

            // 清理旧包，保留上一槽用于回滚
            try { if (File.Exists(zipPath)) File.Delete(zipPath); } catch { }
            progress(100, "done");
            return inactive;
        }

        private static void DownloadFile(string url, string dest, ProgressCallback progress)
        {
            if (!ManagedDownloader.IsHttpsUrl(url))
                throw new InvalidOperationException("update download requires an HTTPS URL");
            var temp = dest + ".partial";
            var req = (HttpWebRequest)WebRequest.Create(url);
            req.Timeout = 30000;
            req.ReadWriteTimeout = 30000;
            req.UserAgent = "PPTAddin-SetupManager/1.0";
            using (var resp = (HttpWebResponse)req.GetResponse())
            {
                if (resp.StatusCode != HttpStatusCode.OK) throw new IOException("HTTP " + (int)resp.StatusCode);
                long total = resp.ContentLength;
                using (var src = resp.GetResponseStream())
                using (var fs = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    var buffer = new byte[81920];
                    long readTotal = 0;
                    int n;
                    while ((n = src.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        fs.Write(buffer, 0, n);
                        readTotal += n;
                        var pct = total > 0 ? (int)(readTotal * 100 / total) : 0;
                        if (progress != null)
                            progress(Math.Min(99, pct), "downloading " + readTotal / 1024 + " KB");
                    }
                }
            }
            if (File.Exists(dest)) File.Delete(dest);
            File.Move(temp, dest); // 原子落地
        }

        private static string ComputeSha256(string path)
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

        private static void ExtractZip(string zipPath, string target, ProgressCallback progress)
        {
            // 逐条解压并做 Zip Slip 防护：拒绝绝对路径、盘符、以及任何越出 target 的条目。
            // .NET 4.6.2 的 ExtractToDirectory 在部分版本对 "../" 处理并不严格，必须显式校验。
            var root = Path.GetFullPath(target);
            var rootPrefix = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            using (var archive = System.IO.Compression.ZipFile.OpenRead(zipPath))
            {
                long totalUncompressed = 0;
                const long MaxUncompressed = 512L * 1024 * 1024; // 解压炸弹上限 512MB
                const int MaxEntries = 20000;
                if (archive.Entries.Count > MaxEntries)
                    throw new InvalidDataException("update package has too many entries");
                foreach (var entry in archive.Entries)
                {
                    if (string.IsNullOrEmpty(entry.FullName)) continue;
                    var name = entry.FullName.Replace('/', Path.DirectorySeparatorChar);
                    if (Path.IsPathRooted(name) || name.Contains(":")) 
                        throw new InvalidDataException("unsafe entry in update package: " + entry.FullName);
                    var dest = Path.GetFullPath(Path.Combine(root, name));
                    if (!dest.StartsWith(rootPrefix, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("unsafe entry path (zip slip): " + entry.FullName);
                    totalUncompressed += entry.Length;
                    if (totalUncompressed > MaxUncompressed)
                        throw new InvalidDataException("update package exceeds size limit");
                    if (string.IsNullOrEmpty(entry.Name)) // 目录项
                    {
                        Directory.CreateDirectory(dest);
                        continue;
                    }
                    var dir = Path.GetDirectoryName(dest);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    using (var src = entry.Open())
                    using (var fs = new FileStream(dest, FileMode.Create, FileAccess.Write, FileShare.None))
                        src.CopyTo(fs);
                }
            }
            if (progress != null) progress(90, "extracted");
        }

        internal static void CopyDirectoryRecursive(string src, string dst, ProgressCallback progress)
        {
            var files = Directory.GetFiles(src, "*", SearchOption.AllDirectories);
            for (var i = 0; i < files.Length; i++)
            {
                var rel = files[i].Substring(src.TrimEnd(Path.DirectorySeparatorChar).Length).TrimStart(Path.DirectorySeparatorChar, '/');
                var dest = Path.Combine(dst, rel);
                var dir = Path.GetDirectoryName(dest);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.Copy(files[i], dest, true);
                if (progress != null && files.Length > 0)
                    progress(i * 100 / files.Length, "copying " + Path.GetFileName(files[i]));
            }
        }
    }
}
