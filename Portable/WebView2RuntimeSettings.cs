using System;
using System.Collections.Generic;
using System.IO;

namespace PPTAddinPortable
{
    internal enum WebView2Source { System, Custom, Portable }

    internal sealed class WebView2Selection
    {
        public WebView2Source Intended;
        public bool CustomRequested;
        public string Folder;
        public string RequestedPath;
        public string Note;
    }

    internal sealed class WebView2Report
    {
        public bool HasResult;
        public bool CustomRequested;
        public bool CustomSucceeded;
        public bool FallbackUsed;
        public string EffectiveFolder;
        public string Version;
        public string Detail;
        public DateTime Time;
    }

    /// <summary>
    /// 便携版 WebView2 运行时选择：读取 exe 同目录的 webview2-portable.config。
    /// 若配置文件不存在，则按旧行为（auto + WebView2Runtime 目录，未找到就用系统运行时）。
    /// mode=auto 按操作系统在 Win7_109 / Win7Plus 两个固定版目录间选择；
    /// mode=custom 使用 custom= 指定目录；mode=system 强制系统 Evergreen。
    /// 任何自定义/固定版目录无效或创建失败，都会自动回退系统运行时并记录原因。
    /// </summary>
    internal static class WebView2RuntimeSettings
    {
        public const string ConfigFileName = "webview2-portable.config";
        private static readonly bool LegacyOs = IsLegacyOsVersion();
        private static readonly object ReportLock = new object();
        private static WebView2Report _lastReport;

        public static string ConfigPath
        {
            get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileName); }
        }

        public static event Action ReportChanged;

        private static bool IsLegacyOsVersion()
        {
            try { return Environment.OSVersion.Version.Major < 10; }
            catch { return false; }
        }

        public static string NormalizePath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return null;
            string p = path.Trim().Trim('"');
            try { p = Environment.ExpandEnvironmentVariables(p); }
            catch { }
            if (!string.IsNullOrEmpty(p) && !Path.IsPathRooted(p))
                p = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, p);
            try { p = Path.GetFullPath(p); }
            catch { }
            return p;
        }

        private static string TryVersion(string folder)
        {
            try
            {
                return Microsoft.Web.WebView2.Core.CoreWebView2Environment
                    .GetAvailableBrowserVersionString(folder);
            }
            catch { return null; }
        }

        public static bool IsRuntimeFolder(string folder)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return false;
            return File.Exists(Path.Combine(folder, "msedgewebview2.exe")) ||
                   File.Exists(Path.Combine(folder, "WebView2Loader.dll"));
        }

        private static string FindRuntimeFolder(string path)
        {
            string root = NormalizePath(path);
            if (string.IsNullOrEmpty(root) || !Directory.Exists(root)) return null;
            if (IsRuntimeFolder(root)) return root;

            string[] preferred = LegacyOs
                ? new[] { "Win7_109", "Win7_109_x64", "Win7", "109" }
                : new[] { "Win7Plus", "Win7Plus_x64", "Latest", "Current" };
            foreach (string name in preferred)
            {
                string candidate = Path.Combine(root, name);
                if (IsRuntimeFolder(candidate)) return candidate;
            }
            try
            {
                foreach (string candidate in Directory.GetDirectories(root))
                    if (IsRuntimeFolder(candidate)) return candidate;
            }
            catch { }
            return null;
        }

        private static Dictionary<string, string> ReadConfig()
        {
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                if (!File.Exists(ConfigPath)) return values;
                foreach (string line in File.ReadAllLines(ConfigPath))
                {
                    string s = line == null ? string.Empty : line.Trim();
                    if (s.Length == 0 || s[0] == '#' || s[0] == ';') continue;
                    int pos = s.IndexOf('=');
                    if (pos <= 0) continue;
                    values[s.Substring(0, pos).Trim()] = s.Substring(pos + 1).Trim();
                }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[WebView2配置] 读取失败: " + ex.Message); }
            return values;
        }

        public static string GetConfigValue(string key, string fallback)
        {
            string v;
            return ReadConfig().TryGetValue(key, out v) ? v : fallback;
        }

        /// <summary>按配置文件选择 runtime 目录；未配置时保持兼容旧行为。</summary>
        public static WebView2Selection Select()
        {
            var config = ReadConfig();
            string mode;
            if (!config.TryGetValue("mode", out mode) || string.IsNullOrWhiteSpace(mode)) mode = "auto";
            mode = mode.Trim().ToLowerInvariant();

            var selection = new WebView2Selection { Intended = WebView2Source.System };
            if (mode == "system") return selection;

            string path;
            if (mode == "custom")
            {
                selection.CustomRequested = true;
                selection.Intended = WebView2Source.Custom;
                config.TryGetValue("custom", out path);
                selection.RequestedPath = path;
            }
            else
            {
                selection.Intended = WebView2Source.Portable;
                string key = LegacyOs ? "win7" : "win7plus";
                if (!config.TryGetValue(key, out path) || string.IsNullOrWhiteSpace(path))
                    path = LegacyOs ? @"WebView2Runtime\Win7_109" : @"WebView2Runtime\Win7Plus";
                selection.RequestedPath = path;
            }

            string folder = FindRuntimeFolder(selection.RequestedPath);
            if (folder == null)
            {
                selection.Note = "配置的 WebView2 目录不存在或不完整：" + (NormalizePath(selection.RequestedPath) ?? "<空>");
                return selection;
            }
            string version = TryVersion(folder);
            if (string.IsNullOrWhiteSpace(version))
            {
                selection.Note = "配置的 WebView2 目录无法加载：" + folder;
                return selection;
            }
            selection.Folder = folder;
            return selection;
        }

        public static void RecordOutcome(WebView2Selection selection, bool customSucceeded,
            bool fallbackUsed, string version, string effectiveFolder, string reason)
        {
            var report = new WebView2Report
            {
                HasResult = true,
                CustomRequested = selection != null && selection.CustomRequested,
                CustomSucceeded = customSucceeded,
                FallbackUsed = fallbackUsed,
                EffectiveFolder = effectiveFolder,
                Version = string.IsNullOrWhiteSpace(version) ? null : version.Trim(),
                Detail = string.IsNullOrWhiteSpace(reason)
                    ? (selection == null ? null : selection.Note)
                    : reason,
                Time = DateTime.Now
            };
            lock (ReportLock) _lastReport = report;
            PortableTrace.WriteLine("[WebView2] " + Describe(false).Replace("\n", " | "));
            try
            {
                Action handler = ReportChanged;
                if (handler != null) handler();
            }
            catch { }
        }

        public static WebView2Report LastReport
        {
            get { lock (ReportLock) return _lastReport; }
        }

        public static string Describe(bool chinese)
        {
            WebView2Report r = LastReport;
            if (r == null || !r.HasResult)
                return chinese
                    ? "尚未放映：放映一次后可查看 WebView2 实际来源。"
                    : "No slide show yet: run a show once to see which WebView2 was used.";
            string ver = string.IsNullOrEmpty(r.Version) ? "" : (chinese ? "（版本 " + r.Version + "）" : " (v" + r.Version + ")");
            if (r.CustomRequested && r.CustomSucceeded && !r.FallbackUsed)
                return chinese ? "WebView2：用户自定义目录已生效" + ver + "\n" + (r.EffectiveFolder ?? "")
                               : "WebView2: custom folder WORKED" + ver + "\n" + (r.EffectiveFolder ?? "");
            if (r.FallbackUsed || (r.CustomRequested && !r.CustomSucceeded))
                return chinese ? "WebView2：自定义/便携目录失败，已回退系统保底显示" + ver + "\n原因：" + (r.Detail ?? "未知")
                               : "WebView2: custom/portable folder FAILED; system fallback" + ver + "\nReason: " + (r.Detail ?? "unknown");
            return chinese ? "WebView2：系统运行时" + ver : "WebView2: system runtime" + ver;
        }

        /// <summary>配置文件不存在时写出带注释的默认模板，便于用户直接编辑。</summary>
        public static void EnsureConfigFile()
        {
            try
            {
                if (File.Exists(ConfigPath)) return;
                string text =
                    "# PPTAddin Portable - WebView2 runtime selection\n" +
                    "# mode: auto | custom | system\n" +
                    "mode=auto\n" +
                    "win7=WebView2Runtime\\Win7_109\n" +
                    "win7plus=WebView2Runtime\\Win7Plus\n" +
                    "custom=\n";
                File.WriteAllText(ConfigPath, text);
            }
            catch (Exception ex) { PortableTrace.WriteLine("[WebView2配置] 写入模板失败: " + ex.Message); }
        }
    }
}
