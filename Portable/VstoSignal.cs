using System;
using System.IO;
using System.Threading;

namespace PPTAddinPortable
{
    /// <summary>
    /// VSTO 插件 ↔ 便携版互斥信号。
    ///
    /// VSTO 插件启动（且未被禁用）时：
    ///   1) 持有一个命名互斥体 Local\PPTAddin_VstoRunning（进程退出/崩溃后系统自动释放）；
    ///   2) 周期性写心跳文件 vsto-running.signal（防跨会话/跨用户场景互斥体不可见）。
    /// 便携版检测到任一信号有效时，不再显示实时网页覆盖层，避免 VSTO 与便携版双层生效。
    ///
    /// 信号文件超过 120 秒未刷新视为过期（VSTO 进程异常退出后的兜底），便携版恢复正常显示。
    /// </summary>
    internal static class VstoSignal
    {
        public const string MutexName = @"Local\PPTAddin_VstoRunning";
        public const string SignalFileName = "vsto-running.signal";
        public const int StaleSeconds = 120;

        /// <summary>VSTO 插件是否正在运行（互斥体优先，其次心跳文件）。</summary>
        public static bool IsVstoRunning()
        {
            if (HasMutex()) return true;
            return HasFreshSignalFile();
        }

        private static bool HasMutex()
        {
            try
            {
                using (Mutex m = Mutex.OpenExisting(MutexName))
                {
                    // 互斥体由 VSTO 进程持有不释放：WaitOne(0) 会返回 false（被其它线程/进程占用），
                    // 这正说明 VSTO 仍在运行；若能拿到所有权则说明无人持有（异常退出已被系统释放）。
                    try
                    {
                        bool acquired = m.WaitOne(0);
                        if (acquired) { m.ReleaseMutex(); return false; }
                        return true;
                    }
                    catch (AbandonedMutexException)
                    {
                        // VSTO 进程崩溃遗留：系统已释放所有权，不应再视为运行中。
                        try { m.ReleaseMutex(); } catch { }
                        return false;
                    }
                }
            }
            catch { return false; }
        }

        private static bool HasFreshSignalFile()
        {
            foreach (string dir in CandidateDirectories())
            {
                try
                {
                    string file = Path.Combine(dir, SignalFileName);
                    if (!File.Exists(file)) continue;
                    var info = new FileInfo(file);
                    if (DateTime.Now - info.LastWriteTime <= TimeSpan.FromSeconds(StaleSeconds))
                        return true;
                }
                catch { }
            }
            return false;
        }

        /// <summary>
        /// 便携版检查的信号位置：自身目录、pptaddin 父目录、默认安装目录（D 优先）、
        /// 以及本地 AppData（老版本/自定义目录安装的 VSTO）。
        /// </summary>
        public static string[] CandidateDirectories()
        {
            var dirs = new System.Collections.Generic.List<string>();
            try
            {
                string app = AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
                Add(dirs, app);
                Add(dirs, Path.GetDirectoryName(app));
            }
            catch { }
            try
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                Add(dirs, Path.Combine(local, "PPT-Addin"));
            }
            catch { }
            Add(dirs, @"D:\Program Files\PPTAddin");
            Add(dirs, @"C:\Program Files\PPTAddin");
            return dirs.ToArray();
        }

        private static void Add(System.Collections.Generic.List<string> dirs, string dir)
        {
            if (string.IsNullOrEmpty(dir)) return;
            foreach (string existing in dirs)
                if (string.Equals(existing, dir, StringComparison.OrdinalIgnoreCase)) return;
            dirs.Add(dir);
        }
    }
}
