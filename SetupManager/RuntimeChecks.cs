using System;
using System.Collections.Generic;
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
            // —— 系统 Evergreen 运行时 ——
            public bool Installed;
            public Version Version;
            public string VersionText;
            public string Source;          // "Evergreen" / "None"
            public string Architecture;    // x86 / x64 / arm64（从注册表路径推断）
            public string InstallPath;     // 运行时安装路径（注册表 location，如有）

            // —— 随包携带的固定版本（便携版）——
            public bool PortableInstalled;
            public Version PortableVersion;
            public string PortableVersionText;
            public string PortableDir;     // 含 msedgewebview2.exe 的目录

            /// <summary>有效运行时：优先便携固定版，其次系统 Evergreen。</summary>
            public Version EffectiveVersion { get { return PortableInstalled ? PortableVersion : Version; } }
            public string EffectiveVersionText { get { return PortableInstalled ? PortableVersionText : VersionText; } }
            public string EffectiveSource { get { return PortableInstalled ? "Fixed(portable)" : (Installed ? "Evergreen" : "None"); } }
            public bool HasAny { get { return Installed || PortableInstalled; } }
        }

        /// <summary>建议动作码，供 UI 显示与安装控制使用。</summary>
        internal static class WebView2Action
        {
            public const string Ok = "ok";
            public const string InstallEvergreen = "install-evergreen";
            public const string InstallFixed109 = "install-fixed109";
            public const string ReplaceLegacyEvergreen = "replace-legacy-evergreen";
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
        /// WebView2 是否兼容当前系统。优先采用便携固定版；没有时用系统 Evergreen。
        /// 规则：无可用运行时 → 不兼容（需安装）；
        ///       旧系统(Win7/8/8.1) 且主版本 &gt; 109 → 不兼容（Evergreen 升过头，需回退到 109 固定版）；
        ///       Win10+ → 任意已安装版本均兼容。
        /// </summary>
        public static bool IsWebView2Compatible(OsInfo os, WebView2Info wv)
        {
            if (os == null || wv == null) return false;
            var v = wv.EffectiveVersion;
            if (v == null) return false;
            if (os.IsLegacy) return v.Major <= WebView2MaxLegacyBuild;
            return true;
        }

        /// <summary>
        /// 给出 WebView2 的处理建议动作码。便携版存在时优先信任便携版（确定性、不写注册表）。
        /// </summary>
        public static string GetWebView2Action(OsInfo os, WebView2Info wv)
        {
            if (os == null || wv == null) return WebView2Action.InstallEvergreen;
            if (wv.PortableInstalled && wv.PortableVersion != null)
                return (os.IsLegacy && wv.PortableVersion.Major > WebView2MaxLegacyBuild)
                    ? WebView2Action.InstallFixed109 : WebView2Action.Ok;
            if (!wv.Installed || wv.Version == null)
                return os.IsLegacy ? WebView2Action.InstallFixed109 : WebView2Action.InstallEvergreen;
            if (os.IsLegacy && wv.Version.Major > WebView2MaxLegacyBuild)
                return WebView2Action.ReplaceLegacyEvergreen;
            return WebView2Action.Ok;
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
                        if (parsed != null && (best == null || parsed > best))
                        {
                            best = parsed;
                            result.Architecture = path.IndexOf("WOW6432Node", StringComparison.OrdinalIgnoreCase) >= 0 ? "x86" : "x64";
                            result.InstallPath = key.GetValue("location") as string;
                        }
                    }
                }
                // 每用户安装
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid))
                {
                    var pv = key != null ? key.GetValue("pv") as string : null;
                    var parsed = ParseVersion(pv);
                    if (parsed != null && (best == null || parsed > best))
                    {
                        best = parsed;
                        result.Architecture = "per-user";
                        result.InstallPath = key.GetValue("location") as string;
                    }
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
                result.Source = "Evergreen";
            }
            else
            {
                result.Source = "None";
            }
            return result;
        }

        /// <summary>
        /// 完整检测：系统 Evergreen + 随包携带的固定版本运行时。
        /// 便携目录按优先级扫描：安装目录 → 各槽 → 源目录（构建产物）。
        /// 固定版本不写注册表，只能通过目录中的 msedgewebview2.exe 文件版本识别。
        /// </summary>
        public static WebView2Info DetectWebView2Full(string sourceDir, string installDir)
        {
            var info = DetectWebView2();
            var roots = new List<string>();
            if (!string.IsNullOrEmpty(installDir))
            {
                roots.Add(Path.Combine(installDir, "WebView2Runtime"));
                roots.Add(Path.Combine(installDir, "slots", "A", "WebView2Runtime"));
                roots.Add(Path.Combine(installDir, "slots", "B", "WebView2Runtime"));
            }
            if (!string.IsNullOrEmpty(sourceDir))
                roots.Add(Path.Combine(sourceDir, "WebView2Runtime"));

            foreach (var root in roots)
            {
                string foundDir;
                Version foundVer;
                if (TryDetectPortableAt(root, out foundDir, out foundVer))
                {
                    info.PortableInstalled = true;
                    info.PortableDir = foundDir;
                    info.PortableVersion = foundVer;
                    info.PortableVersionText = foundVer.ToString();
                    break;
                }
            }
            return info;
        }

        private static bool TryDetectPortableAt(string root, out string foundDir, out Version foundVer)
        {
            foundDir = null;
            foundVer = null;
            if (string.IsNullOrEmpty(root) || !Directory.Exists(root)) return false;
            var candidates = new List<string> { root };
            try { candidates.AddRange(Directory.GetDirectories(root)); } catch { }
            foreach (var dir in candidates)
            {
                var exe = Path.Combine(dir, "msedgewebview2.exe");
                if (!File.Exists(exe)) continue;
                try
                {
                    var fvi = FileVersionInfo.GetVersionInfo(exe);
                    var parsed = ParseVersion(fvi.FileVersion ?? fvi.ProductVersion);
                    if (parsed == null) continue;
                    foundDir = dir;
                    foundVer = parsed;
                    return true;
                }
                catch { }
            }
            return false;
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

        /// <summary>
        /// 计算默认安装目录：默认 D:\Program Files\PPTAddin。
        /// 教学电脑常开启 C 盘自动还原，装在 C 盘的升级会在重启后丢失；D 盘不受还原影响。
        /// 目录名与相对路径保持不变，仅把默认盘符改为 D。D 盘不可用时按 x64 → x86 →
        /// D:\PPTAddin → 原 C/系统盘方案依次回退，用户仍可在界面里自选任意目录。
        /// </summary>
        public static string GetDefaultInstallDir()
        {
            // 1) 首选：D 盘 Program Files\PPTAddin
            foreach (string parent in new[] { @"D:\Program Files", @"D:\Program Files (x86)", @"D:\" })
            {
                if (!Directory.Exists(Path.GetPathRoot(parent))) continue;
                string candidate = Path.Combine(parent, "PPTAddin");
                if (IsWritableOrCreatable(candidate)) return candidate;
            }

            // 2) D 盘完全不可用时才回退到原有方案（保持老机器可安装）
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
