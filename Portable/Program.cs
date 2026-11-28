using System;
using System.Threading;
using System.Windows.Forms;

namespace PPTAddinPortable
{
    internal static class Program
    {
        // 单实例互斥：便携版只允许运行一个托盘进程，避免重复订阅 COM 事件、重复覆盖层。
        private static Mutex _singleInstance;

        [STAThread]
        private static void Main(string[] args)
        {
            // 哨兵文件“删除我恢复自启动”存在时，由注册表 /autostart 拉起的进程直接退出，
            // 从而在不改动注册表的前提下实现开机不自启动（对抗 C 盘自动还原）。
            if (PortableAutoStart.ShouldSuppressLaunch(args)) return;

            bool createdNew;
            _singleInstance = new Mutex(true, @"Local\PPTAddinPortableSingleInstance", out createdNew);
            if (!createdNew)
            {
                // 已有实例在运行：直接把命令行交给它处理（新版本可扩展），然后退出。
                _singleInstance.Dispose();
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                Application.Run(new MainForm(args));
            }
            catch (Exception ex)
            {
                PortableTrace.WriteLine("[便携版] 主循环异常: " + ex);
            }
            finally
            {
                try { _singleInstance.ReleaseMutex(); } catch { }
                _singleInstance.Dispose();
            }
        }
    }
}
