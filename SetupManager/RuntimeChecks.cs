using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace PPTAddinSetup
{
    /// <summary>
    /// Win7/WebView2 兼容性判定的确定性规则层，全部为纯函数，便于单测与审计。
    /// 关键事实：WebView2 对 Windows 7 / 8 / 8.1 的最高支持版本为 109.0.1518.78；
    /// Evergreen（自动更新）运行时在这些系统上会升级到不受支持的版本导致插件失效，
    /// 因此 Win7 必须安装 Fixed Version 109。
    /// </summary>
    internal static class RuntimeChecks
    {
        public const int WebView2MaxLegacyBuild = 109;
        public const int NetFx462Release = 394802;
        public const string WebView2ClientGuid = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";

        internal class OsInfo
        {
            public Version Version;
            public bool IsWin7;
            public bool IsWin8Or81;
            public bool IsLegacy;   // Win7/8/8.1：WebView2 受 109 上限约束
            public string Display;
        }

        internal class WebView2Info
        {
            public bool Installed;
            public Version Version;
            public string VersionText;
        }

        /// <summary>判定操作系统。Environment.OSVersion 在低版本上即真实内核版本。</summary>
        public static OsInfo GetOsInfo()
        {
            var v = Environment.OSVersion.Version;
            var info = new OsInfo { Version = v, Display = Environment.OSVersion.VersionString };
            info.IsWin7 = v.Major == 6 && v.Minor == 1;
            info.IsWin8Or81 = (v.Major == 6 && (v.Minor == 2 || v.Minor == 3));
            info.IsLegacy = info.IsWin7 || info.IsWin8Or81;
            return info;
        }

        /// <summary>
        /// WebView2 是否兼容当前系统。
        /// 规则：未安装 → 不兼容（需安装）；
        ///       旧系统(Win7/8/8.1) 且主版本 &gt; 109 → 不兼容（Evergreen 升过头，需回退到 109 固定版）；
        ///       Win10+ → 任意已安装版本均兼容。
        /// </summary>
        public static bool IsWebView2Compatible(OsInfo os, WebView2Info wv)
        {
            if (os == null || wv == null || !wv.Installed || wv.Version == null) return false;
            if (os.IsLegacy) return wv.Version.Major <= WebView2MaxLegacyBuild;
            return true;
        }

        /// <summary>从注册表读取 WebView2 Evergreen 运行时版本（HKLM 32/64 + HKCU）。</summary>
        public static WebView2Info DetectWebView2()
        {
            var result = new WebView2Info();
            var paths = new[]
            {
                @"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid,
                @"SOFTWARE\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid
            };
            Version best = null;
            try
            {
                // 64/32 位 HKLM
                foreach (var path in paths)
                {
                    using (var key = Registry.LocalMachine.OpenSubKey(path))
                    {
                        var pv = key != null ? key.GetValue("pv") as string : null;
                        var parsed = ParseVersion(pv);
                        if (parsed != null && (best == null || parsed > best)) best = parsed;
                    }
                }
                // 每用户安装
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid))
                {
                    var pv = key != null ? key.GetValue("pv") as string : null;
                    var parsed = ParseVersion(pv);
                    if (parsed != null && (best == null || parsed > best)) best = parsed;
                }
            }
            catch
            {
                // 注册表访问失败视为未检出
            }
            if (best != null)
            {
                result.Installed = true;
                result.Version = best;
                result.VersionText = best.ToString();
            }
            return result;
        }

        /// <summary>.NET Framework 4.6.2（Release=394802）及以上是否已安装。</summary>
        public static bool IsNetFx462Installed()
        {
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"))
                {
                    if (key == null) return false;
                    var release = key.GetValue("Release");
                    return release is int && (int)release >= NetFx462Release;
                }
            }
            catch
            {
                return false;
            }
        }

        public static Version ParseVersion(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            var m = System.Text.RegularExpressions.Regex.Match(text.Trim(), @"(\d+(?:\.\d+){0,3})");
            if (!m.Success) return null;
            Version v;
            return Version.TryParse(m.Groups[1].Value, out v) ? v : null;
        }

        /// <summary>Office/WPS 是否安装（读 COM 加载项注册表根键是否存在）。</summary>
        public static bool IsOfficeInstalled()
        {
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                {
                    if (key != null) return true;
                }
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\15.0\PowerPoint\InstallRoot"))
                {
                    if (key != null) return true;
                }
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\16.0\PowerPoint\InstallRoot"))
                {
                    if (key != null) return true;
                }
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Microsoft\Office\16.0\PowerPoint\InstallRoot"))
                {
                    if (key != null) return true;
                }
            }
            catch { }
            return false;
        }

        public static bool IsWpsInstalled()
        {
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Kingsoft\Office"))
                {
                    if (key != null) return true;
                }
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Kingsoft\Office"))
                {
                    if (key != null) return true;
                }
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Kingsoft\Office"))
                {
                    if (key != null) return true;
                }
            }
            catch { }
            return false;
        }

        /// <summary>计算默认安装目录：Program Files\PPTAddin（优先 x64，其次 x86，最后本地）。</summary>
        public static string GetDefaultInstallDir()
        {
            var pf64 = Environment.GetEnvironmentVariable("ProgramFiles");
            var pf86 = Environment.GetEnvironmentVariable("ProgramFiles(x86)");
            var local = Environment.GetEnvironmentVariable("ProgramData");
            string target = null;
            if (!string.IsNullOrEmpty(pf64))
            {
                var candidate = Path.Combine(pf64, "PPTAddin");
                if (IsWritableOrCreatable(candidate)) target = candidate;
            }
            if (target == null && !string.IsNullOrEmpty(pf86))
            {
                var candidate = Path.Combine(pf86, "PPTAddin");
                if (IsWritableOrCreatable(candidate)) target = candidate;
            }
            if (target == null && !string.IsNullOrEmpty(local))
                target = Path.Combine(local, "PPTAddin");
            return target ?? Path.Combine(Path.GetPathRoot(Environment.SystemDirectory) ?? "C:\\", "PPTAddin");
        }

        private static bool IsWritableOrCreatable(string dir)
        {
            try
            {
                if (Directory.Exists(dir)) return true;
                // 以管理员运行时可创建；此处仅判断是否可写父目录，避免误判
                var parent = Path.GetDirectoryName(dir);
                if (string.IsNullOrEmpty(parent) || !Directory.Exists(parent)) return false;
                var probe = Path.Combine(parent, ".pptaddin_write_probe_" + Guid.NewGuid().ToString("N"));
                using (var fs = File.Create(probe)) { }
                File.Delete(probe);
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
