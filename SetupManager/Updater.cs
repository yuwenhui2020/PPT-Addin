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

        private static int[] SplitVersion(string v)
        {
            if (string.IsNullOrWhiteSpace(v)) return new int[0];
            var m = System.Text.RegularExpressions.Regex.Match(v.Trim(), @"(\d+(?:\.\d+)*)");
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
            return string.IsNullOrEmpty(info.Version) ? null : info;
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
            var inactive = _slots.GetInactiveSlot();
            var pkgDir = Path.Combine(_installDir, "updates");
            Directory.CreateDirectory(pkgDir);
            var zipName = "pkg-" + (info.Version ?? "latest") + ".zip";
            var zipPath = Path.Combine(pkgDir, zipName);

            DownloadFile(info.Url, zipPath, progress);
            if (!string.IsNullOrEmpty(info.Sha256))
            {
                var actual = ComputeSha256(zipPath);
                if (!string.Equals(actual, info.Sha256.Trim(), StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("SHA256 mismatch: expected " + info.Sha256 + ", got " + actual);
            }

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
            // 使用 shell 无关的托管解压（.NET 4.6.2 内置 System.IO.Compression.FileSystem）
            System.IO.Compression.ZipFile.ExtractToDirectory(zipPath, target);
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
