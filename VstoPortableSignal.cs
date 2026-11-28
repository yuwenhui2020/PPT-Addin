using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading;

namespace PowerPointAddIn
{
    /// <summary>
    /// VSTO 插件 → 便携版的“我正在运行”信号。
    ///
    /// 因为同时安装便携版与 VSTO 版时容易双层生效（同一个放映页出现两份网页覆盖层），
    /// 插件在 Startup 时持有命名互斥体并周期性刷新心跳文件；便携版检测到任一信号有效时
    /// 自动暂停自己的实时网页覆盖层。信号在 Shutdown 时释放/删除；若 PowerPoint 异常退出，
    /// 互斥体会由系统自动释放，心跳文件也会在 120 秒后被判为过期，便携版自动恢复。
    ///
    /// 注意：信号名必须与便携版 VstoSignal 中的常量保持一致。
    /// </summary>
    internal static class VstoPortableSignal
    {
        public const string MutexName = @"Local\PPTAddin_VstoRunning";
        public const string SignalFileName = "vsto-running.signal";
        private const int HeartbeatMs = 30000;

        private static Mutex _mutex;
        private static System.Threading.Timer _heartbeat;
        private static readonly List<string> WrittenFiles = new List<string>();

        public static void Start()
        {
            try
            {
                bool createdNew;
                _mutex = new Mutex(true, MutexName, out createdNew);
                if (!createdNew)
                {
                    // 同名信号已存在（另一个 PowerPoint 实例）：本实例无需重复写心跳。
                    _mutex.Dispose();
                    _mutex = null;
                    return;
                }

                Heartbeat();
                _heartbeat = new System.Threading.Timer(HeartbeatCallback, null, HeartbeatMs, HeartbeatMs);
                ThisAddIn.WriteTrace("[互斥] 已向便携版释放 VSTO 运行信号");
            }
            catch (Exception ex)
            {
                ThisAddIn.WriteTrace("[互斥] 释放信号失败: " + ex.Message);
            }
        }

        public static void Stop()
        {
            try
            {
                if (_heartbeat != null) { _heartbeat.Dispose(); _heartbeat = null; }
                foreach (string file in WrittenFiles)
                {
                    try { if (File.Exists(file)) File.Delete(file); } catch { }
                }
                WrittenFiles.Clear();
                if (_mutex != null)
                {
                    try { _mutex.ReleaseMutex(); } catch { }
                    _mutex.Dispose();
                    _mutex = null;
                }
                ThisAddIn.WriteTrace("[互斥] 已撤销 VSTO 运行信号");
            }
            catch (Exception ex) { ThisAddIn.WriteTrace("[互斥] 撤销信号失败: " + ex.Message); }
        }

        private static void HeartbeatCallback(object state) { Heartbeat(); }

        private static void Heartbeat()
        {
            string content = string.Format("VSTO|{0}|{1:O}", System.Diagnostics.Process.GetCurrentProcess().Id, DateTime.UtcNow);
            foreach (string dir in SignalDirectories())
            {
                try
                {
                    if (!Directory.Exists(dir)) continue;
                    string file = Path.Combine(dir, SignalFileName);
                    File.WriteAllText(file, content);
                    if (!WrittenFiles.Contains(file)) WrittenFiles.Add(file);
                }
                catch { }
            }
        }

        private static IEnumerable<string> SignalDirectories()
        {
            var dirs = new List<string>();
            try
            {
                string assemblyDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                Add(dirs, assemblyDir);
                // A/B 双槽布局：从 <install>\slots\A 上溯到 <install>，便携版检查同一父目录。
                if (!string.IsNullOrEmpty(assemblyDir))
                {
                    var dirInfo = new DirectoryInfo(assemblyDir);
                    if (dirInfo.Parent != null &&
                        string.Equals(dirInfo.Parent.Name, "slots", StringComparison.OrdinalIgnoreCase) &&
                        dirInfo.Parent.Parent != null)
                        Add(dirs, dirInfo.Parent.Parent.FullName);
                }
            }
            catch { }
            try
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                Add(dirs, Path.Combine(local, "PPT-Addin"));
            }
            catch { }
            // 默认安装位置（D 盘优先），以及历史 C 盘位置。
            Add(dirs, @"D:\Program Files\PPTAddin");
            Add(dirs, @"C:\Program Files\PPTAddin");
            return dirs;
        }

        private static void Add(List<string> dirs, string dir)
        {
            if (string.IsNullOrEmpty(dir)) return;
            foreach (string existing in dirs)
                if (string.Equals(existing, dir, StringComparison.OrdinalIgnoreCase)) return;
            dirs.Add(dir);
        }
    }
}
