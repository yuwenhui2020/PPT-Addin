using System;
using System.IO;
using Microsoft.Win32;

namespace PowerPointAddIn
{
    /// <summary>WebView2 运行时来源：系统 Evergreen / 用户自定义固定版 / 包内固定版。</summary>
    internal enum WebView2Source { System, Custom, Portable }

    /// <summary>一次运行时选择的结果（尚未真正创建环境）。</summary>
    internal sealed class WebView2Selection
    {
        public WebView2Source Intended;
        public bool CustomRequested;
        public string Folder;
        public string RequestedPath;
        public string Note;
    }

    /// <summary>放映后可读的运行时实际生效报告，持久化到注册表供设置界面展示。</summary>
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
    /// VSTO 插件的 WebView2 运行时选择设置。运行时 DLL 会被 PowerPoint 临时复制，
    /// 因此用户选择必须保存在注册表而不是程序目录；设置项与上次放映结果都放在
    /// HKCU\Software\PPTAddin\WebView2 下，任务窗格的设置界面直接读取展示。
    /// </summary>
    internal static class WebView2RuntimeSettings
    {
        private const string PrefKey = @"Software\PPTAddin\WebView2";
        private static readonly bool LegacyOs = IsLegacyOsVersion();

        public static event Action ReportChanged;

        private static bool IsLegacyOsVersion()
        {
            try { return Environment.OSVersion.Version.Major < 10; }
            catch { return false; }
        }

        private static string Read(string name)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(PrefKey))
                    return key == null ? null : key.GetValue(name) as string;
            }
            catch { return null; }
        }

        private static void Write(string name, object value, RegistryValueKind kind)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(PrefKey))
                    key.SetValue(name, value, kind);
            }
            catch { }
        }

        private static bool ReadFlag(string name)
        {
            string v = Read(name);
            return v == "1";
        }

        public static bool UseCustom
        {
            get { return ReadFlag("UseCustom"); }
        }

        public static string CustomPath
        {
            get { return Read("CustomPath") ?? string.Empty; }
        }

        public static void Save(bool useCustom, string path)
        {
            Write("UseCustom", useCustom ? "1" : "0", RegistryValueKind.String);
            Write("CustomPath", path ?? string.Empty, RegistryValueKind.String);
        }

        /// <summary>规范化用户填写的路径：去引号、展开环境变量、转绝对路径。</summary>
        public static string NormalizePath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return null;
            string p = path.Trim().Trim('"');
            try { p = Environment.ExpandEnvironmentVariables(p); }
            catch { }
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

        /// <summary>判断目录是否像固定版 WebView2 运行时（含浏览器可执行文件）。</summary>
        public static bool IsRuntimeFolder(string folder)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return false;
            return File.Exists(Path.Combine(folder, "msedgewebview2.exe")) ||
                   File.Exists(Path.Combine(folder, "WebView2Loader.dll"));
        }

        /// <summary>
        /// 用户可能选择 WebView2Runtime 父目录（里面含 Win7_109 / Win7Plus 两个子目录），
        /// 也可能直接选择某固定版目录；这里统一解析到真正可用的目录。
        /// </summary>
        public static string FindRuntimeFolder(string path)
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

        /// <summary>按当前设置选择 browserExecutableFolder；Folder 为 null 表示用系统运行时。</summary>
        public static WebView2Selection Select()
        {
            var selection = new WebView2Selection { Intended = WebView2Source.System };
            if (!UseCustom) return selection;

            selection.CustomRequested = true;
            selection.Intended = WebView2Source.Custom;
            selection.RequestedPath = CustomPath;

            string folder = FindRuntimeFolder(CustomPath);
            if (folder == null)
            {
                selection.Note = "自定义 WebView2 目录不存在或缺少 msedgewebview2.exe：" + (NormalizePath(CustomPath) ?? "<空>");
                return selection;
            }
            string version = TryVersion(folder);
            if (string.IsNullOrWhiteSpace(version))
            {
                selection.Note = "自定义 WebView2 目录无法加载（版本查询为空）：" + folder;
                return selection;
            }
            selection.Folder = folder;
            return selection;
        }

        /// <summary>记录一次放映使用的运行时结果，设置界面与托盘提示都读这里。</summary>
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
            SetReport(report);
        }

        public static WebView2Report LastReport
        {
            get
            {
                try
                {
                    if (Read("LastHasResult") != "1") return null;
                    DateTime t;
                    if (!DateTime.TryParse(Read("LastTime"), out t)) t = DateTime.MinValue;
                    return new WebView2Report
                    {
                        HasResult = true,
                        CustomRequested = ReadFlag("LastCustomRequested"),
                        CustomSucceeded = ReadFlag("LastCustomSucceeded"),
                        FallbackUsed = ReadFlag("LastFallbackUsed"),
                        EffectiveFolder = Read("LastEffectiveFolder"),
                        Version = Read("LastVersion"),
                        Detail = Read("LastDetail"),
                        Time = t
                    };
                }
                catch { return null; }
            }
        }

        private static void SetReport(WebView2Report r)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(PrefKey))
                {
                    key.SetValue("LastHasResult", "1", RegistryValueKind.String);
                    key.SetValue("LastCustomRequested", r.CustomRequested ? "1" : "0", RegistryValueKind.String);
                    key.SetValue("LastCustomSucceeded", r.CustomSucceeded ? "1" : "0", RegistryValueKind.String);
                    key.SetValue("LastFallbackUsed", r.FallbackUsed ? "1" : "0", RegistryValueKind.String);
                    key.SetValue("LastEffectiveFolder", r.EffectiveFolder ?? string.Empty, RegistryValueKind.String);
                    key.SetValue("LastVersion", r.Version ?? string.Empty, RegistryValueKind.String);
                    key.SetValue("LastDetail", r.Detail ?? string.Empty, RegistryValueKind.String);
                    key.SetValue("LastTime", r.Time.ToString("s"), RegistryValueKind.String);
                }
            }
            catch { }
            try
            {
                Action handler = ReportChanged;
                if (handler != null) handler();
            }
            catch { }
        }

        /// <summary>任务窗格上的一行摘要，放映结束后即时更新。</summary>
        public static string DescribeShort(bool chinese)
        {
            WebView2Report r = LastReport;
            if (r == null || !r.HasResult)
                return chinese ? "WebView2：尚未放映（默认系统运行时）" : "WebView2: no show yet (system default)";
            if (r.CustomRequested && r.CustomSucceeded && !r.FallbackUsed)
                return chinese ? "WebView2：自定义运行时已生效 " : "WebView2: custom runtime WORKED";
            if (r.CustomRequested)
                return chinese ? "WebView2：自定义失败，已回退系统保底显示" : "WebView2: custom failed, system fallback";
            return chinese ? "WebView2：系统运行时" : "WebView2: system runtime";
        }

        /// <summary>把结果格式化成设置界面的中文/英文提示。</summary>
        public static string Describe(bool chinese)
        {
            WebView2Report r = LastReport;
            if (r == null || !r.HasResult)
                return chinese
                    ? "尚未放映：保存设置后请放映一次，以确认所选 WebView2 是否生效。"
                    : "No slide show yet: run a show once to verify the selected WebView2 runtime.";

            string ver = string.IsNullOrEmpty(r.Version) ? "" : (chinese ? "（版本 " + r.Version + "）" : " (v" + r.Version + ")");
            string time = r.Time == DateTime.MinValue ? "" : r.Time.ToString("yyyy-MM-dd HH:mm");
            if (r.CustomRequested && r.CustomSucceeded && !r.FallbackUsed)
                return chinese
                    ? "上次放映：用户自定义 WebView2 已生效" + ver + "。\n目录：" + (r.EffectiveFolder ?? "系统") + "\n时间：" + time
                    : "Last show: custom WebView2 WORKED" + ver + ".\nFolder: " + (r.EffectiveFolder ?? "system") + "\nTime: " + time;
            if (r.CustomRequested)
                return chinese
                    ? "上次放映：用户自定义 WebView2 失败，已回退系统 WebView2 保底显示" + ver + "。\n原因：" + (r.Detail ?? "未知") + "\n时间：" + time
                    : "Last show: custom WebView2 FAILED; fell back to the system WebView2" + ver + ".\nReason: " + (r.Detail ?? "unknown") + "\nTime: " + time;
            return chinese
                ? "上次放映：使用系统 WebView2" + ver + "。\n时间：" + time
                : "Last show: system WebView2 used" + ver + ".\nTime: " + time;
        }
    }
}
