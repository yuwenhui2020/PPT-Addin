using System;
using System.IO;
using System.Text;
using Microsoft.Win32;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版开机自启动（抗 C 盘还原方案）。
    ///
    /// 设计要点（务必保留）：
    /// 1. 启用时：在便携版同目录生成 ASCII 脚本 enable-autostart.cmd（可重复运行，用于系统还原后
    ///    重新写入注册表），并把 "\"exe\" /autostart" 写入 HKCU Run 键。用户应先关闭系统还原再启用。
    /// 2. 取消时：【不改动注册表】——C 盘还原会把注册表改动回滚，删 Run 键并不可靠。
    ///    改为在同目录生成无后缀哨兵文件“删除我恢复自启动”。只要该文件存在，
    ///    带 /autostart 参数由注册表拉起的进程就会立刻退出（开机不自启动）。
    /// 3. 再次启用时删除哨兵文件即可恢复；脚本仍在目录里，可随时手工运行补回注册表项。
    /// 4. 人工双击便携版（不带 /autostart）时忽略哨兵，保证用户仍能随时打开控制面板。
    /// </summary>
    internal static class PortableAutoStart
    {
        private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        public const string RunValueName = "PPTAddinPortable";
        public const string SentinelFileName = "删除我恢复自启动";
        public const string ScriptFileName = "enable-autostart.cmd";
        public const string AutostartArgument = "/autostart";

        private static string AppDirectory
        {
            get { return AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar); }
        }

        private static string SentinelPath { get { return Path.Combine(AppDirectory, SentinelFileName); } }
        private static string ScriptPath { get { return Path.Combine(AppDirectory, ScriptFileName); } }
        private static string ExePath { get { return Path.Combine(AppDirectory, "PPTAddinPortable.exe"); } }

        public static bool HasRegistryEntry()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunKeyPath, false))
                {
                    object value = key == null ? null : key.GetValue(RunValueName);
                    return value != null && value.ToString().IndexOf("PPTAddinPortable", StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch { return false; }
        }

        public static bool IsSuppressed()
        {
            try { return File.Exists(SentinelPath); }
            catch { return false; }
        }

        public static bool IsEnabled()
        {
            return HasRegistryEntry() && !IsSuppressed();
        }

        /// <summary>注册表拉起的进程是否应当直接退出（开机不自启动）。</summary>
        public static bool ShouldSuppressLaunch(string[] args)
        {
            if (args == null) return false;
            bool autostart = false;
            foreach (string arg in args)
            {
                if (string.Equals(arg, AutostartArgument, StringComparison.OrdinalIgnoreCase)) autostart = true;
            }
            return autostart && IsSuppressed();
        }

        public static void Enable()
        {
            try
            {
                WriteScript();
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RunKeyPath))
                {
                    if (key != null)
                        key.SetValue(RunValueName, "\"" + ExePath + "\" " + AutostartArgument, RegistryValueKind.String);
                }
                if (File.Exists(SentinelPath)) File.Delete(SentinelPath);
                PortableTrace.WriteLine("[自启动] 已启用，脚本=" + ScriptPath);
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[自启动] 启用失败: " + ex.Message);
                throw;
            }
        }

        /// <summary>
        /// 取消自启动：仅生成哨兵文件，不删除注册表 Run 键（防止 C 盘还原后行为反转）。
        /// 仅当注册表项确实存在（此前启用成功）时才生成哨兵。
        /// </summary>
        public static void Disable()
        {
            try
            {
                if (HasRegistryEntry())
                {
                    if (!File.Exists(SentinelPath)) File.WriteAllText(SentinelPath, string.Empty, Encoding.UTF8);
                    PortableTrace.WriteLine("[自启动] 已取消（哨兵文件已生成，注册表未改动）");
                }
                else if (File.Exists(SentinelPath))
                {
                    File.Delete(SentinelPath);
                }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[自启动] 取消失败: " + ex.Message); }
        }

        public static string ScriptFilePath { get { return ScriptPath; } }
        public static string SentinelFilePath { get { return SentinelPath; } }

        private static void WriteScript()
        {
            // 批处理内容保持 ASCII（路径占位用 %~dp0），避免不同代码页下中文注释乱码。
            string content =
                "@echo off\r\n" +
                "reg add \"HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run\" /v PPTAddinPortable /t REG_SZ /d \"\\\"%~dp0PPTAddinPortable.exe\\\" /autostart\" /f\r\n" +
                "echo PPTAddin Portable autostart entry restored.\r\n";
            File.WriteAllText(ScriptPath, content, new ASCIIEncoding());
        }
    }
}
