using System;
using System.Collections.Generic;
using Microsoft.Win32;

namespace PPTAddinSetup
{
    /// <summary>
    /// 注册表写入层：把 VSTO 加载项注册到 Microsoft PowerPoint 与 WPS 演示的所有已知位置。
    /// Manifest 指向当前激活槽的 PowerPointAddIn.vsto，A/B 切换时仅需改写 Manifest。
    /// </summary>
    internal static class RegistryWriter
    {
        public const string AddinName = "PowerPointAddIn";
        public const string FriendlyName = "PPT Web Add-in";
        public const string Description = "Web pages, QR code, symbols, web console and WPS support";

        private const string OfficeAddinRel = @"SOFTWARE\Microsoft\Office\PowerPoint\Addins\" + AddinName;

        // WPS 加载项白名单/注册位置（多个版本布局）
        private static readonly string[] WpsWhitelistKeys =
        {
            @"SOFTWARE\Kingsoft\Office\WPP\AddinsWL",
            @"SOFTWARE\Kingsoft\Office\6.0\wpp\AddinsWL",
            @"SOFTWARE\Kingsoft\Office\WPS\AddinsWL",
            @"SOFTWARE\Wow6432Node\Kingsoft\Office\WPP\AddinsWL"
        };

        internal class WriteResult
        {
            public int Succeeded;
            public int Failed;
            public List<string> Messages = new List<string>();
        }

        /// <summary>为当前用户注册（HKCU），无需管理员权限。</summary>
        public static WriteResult RegisterCurrentUser(string manifest)
        {
            var r = new WriteResult();
            WriteOfficeAddin(Registry.CurrentUser, OfficeAddinRel, manifest, r);
            foreach (var path in WpsWhitelistKeys)
            {
                // 仅 HKCU 布局写入当前用户
                if (path.StartsWith(@"SOFTWARE\Kingsoft", StringComparison.OrdinalIgnoreCase))
                    WriteWpsWhitelist(Registry.CurrentUser, path, r);
            }
            return r;
        }

        /// <summary>注册到系统级 HKLM（32/64 位），需要管理员权限。</summary>
        public static WriteResult RegisterMachine(string manifest)
        {
            var r = new WriteResult();
            WriteOfficeAddin(Registry.LocalMachine, OfficeAddinRel, manifest, r);
            WriteOfficeAddin(Registry.LocalMachine, @"SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\" + AddinName, manifest, r);
            foreach (var path in WpsWhitelistKeys)
                WriteWpsWhitelist(Registry.LocalMachine, path, r);
            return r;
        }

        private static void WriteOfficeAddin(RegistryKey root, string path, string manifest, WriteResult r)
        {
            try
            {
                using (var key = root.CreateSubKey(path, true))
                {
                    if (key == null) { r.Failed++; r.Messages.Add("无法创建 " + root.Name + "\\" + path); return; }
                    key.SetValue("FriendlyName", FriendlyName, RegistryValueKind.String);
                    key.SetValue("Description", Description, RegistryValueKind.String);
                    key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);   // 3 = 启动加载
                    key.SetValue("CommandLineSafe", 1, RegistryValueKind.DWord);
                    key.SetValue("Manifest", manifest, RegistryValueKind.String);
                    r.Succeeded++;
                }
            }
            catch (Exception ex)
            {
                r.Failed++;
                r.Messages.Add(root.Name + "\\" + path + " : " + ex.Message);
            }
        }

        private static void WriteWpsWhitelist(RegistryKey root, string path, WriteResult r)
        {
            try
            {
                using (var key = root.CreateSubKey(path, true))
                {
                    if (key == null) { r.Failed++; return; }
                    key.SetValue(AddinName, "", RegistryValueKind.String);
                    r.Succeeded++;
                }
            }
            catch
            {
                r.Failed++;
            }
        }

        /// <summary>仅更新所有注册位置的 Manifest 值（供 A/B 切换调用）。</summary>
        public static int UpdateManifest(string manifest)
        {
            var count = 0;
            var rootsAndPaths = new List<Tuple<RegistryKey, string>>
            {
                Tuple.Create(Registry.CurrentUser, OfficeAddinRel),
                Tuple.Create(Registry.LocalMachine, OfficeAddinRel),
                Tuple.Create(Registry.LocalMachine, @"SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\" + AddinName)
            };
            foreach (var pair in rootsAndPaths)
            {
                try
                {
                    using (var key = pair.Item1.OpenSubKey(pair.Item2, true))
                    {
                        if (key != null)
                        {
                            key.SetValue("Manifest", manifest, RegistryValueKind.String);
                            count++;
                        }
                    }
                }
                catch { }
            }
            return count;
        }

        /// <summary>删除所有注册（HKCU + HKLM 32/64 + WPS 白名单）。</summary>
        public static WriteResult Unregister()
        {
            var r = new WriteResult();
            var officePaths = new[]
            {
                OfficeAddinRel,
                @"SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\" + AddinName
            };
            try
            {
                Registry.CurrentUser.DeleteSubKeyTree(OfficeAddinRel, false);
                r.Succeeded++;
            }
            catch { r.Failed++; }
            foreach (var p in officePaths)
            {
                try { Registry.LocalMachine.DeleteSubKeyTree(p, false); r.Succeeded++; }
                catch { r.Failed++; }
            }
            foreach (var path in WpsWhitelistKeys)
            {
                foreach (var root in new[] { Registry.CurrentUser, Registry.LocalMachine })
                {
                    try
                    {
                        using (var key = root.OpenSubKey(path, true))
                        {
                            if (key != null) { key.DeleteValue(AddinName, false); r.Succeeded++; }
                        }
                    }
                    catch { r.Failed++; }
                }
            }
            return r;
        }

        /// <summary>读取当前 Manifest，判断注册在哪个槽。</summary>
        public static string ReadManifest()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(OfficeAddinRel))
                    return key != null ? key.GetValue("Manifest") as string : null;
            }
            catch { return null; }
        }

        /// <summary>写入"添加/删除程序"卸载项，便于在系统设置中卸载/修复。</summary>
        public static bool WriteUninstallEntry(string installDir, string version, string uninstallCmd, string qqUrl)
        {
            const string path = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PPTAddin";
            try
            {
                using (var key = Registry.LocalMachine.CreateSubKey(path, true))
                {
                    if (key == null) return false;
                    key.SetValue("DisplayName", FriendlyName, RegistryValueKind.String);
                    key.SetValue("DisplayVersion", version, RegistryValueKind.String);
                    key.SetValue("Publisher", "yuwenhui2020", RegistryValueKind.String);
                    key.SetValue("InstallLocation", installDir, RegistryValueKind.String);
                    key.SetValue("UninstallString", uninstallCmd, RegistryValueKind.String);
                    key.SetValue("DisplayIcon", System.IO.Path.Combine(installDir, "SetupManager.exe"), RegistryValueKind.String);
                    key.SetValue("NoModify", 0, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 0, RegistryValueKind.DWord);
                    if (!string.IsNullOrEmpty(qqUrl)) key.SetValue("URLInfoAbout", qqUrl, RegistryValueKind.String);
                    return true;
                }
            }
            catch { return false; }
        }

        public static void RemoveUninstallEntry()
        {
            try
            {
                Registry.LocalMachine.DeleteSubKeyTree(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PPTAddin", false);
                Registry.LocalMachine.DeleteSubKeyTree(@"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\PPTAddin", false);
            }
            catch { }
        }

        /// <summary>生成 VSTO Manifest URI。路径中的反斜杠保留（VSTO 约定）。</summary>
        public static string BuildManifest(string vstoPath)
        {
            return "file:///" + vstoPath + "|vstolocal";
        }
    }
}
