using System;
using System.Security.Principal;
using System.Windows.Forms;

namespace PPTAddinSetup
{
    internal static class Program
    {
        /// <summary>
        /// 应用入口。UAC 提权由 app.manifest 的 requireAdministrator 保证；
        /// 此处再做一次运行时检测，防止 manifest 被绕过时给出明确提示。
        /// 支持命令行静默参数：/install /uninstall /repair /update /rollback /check
        /// </summary>
        [STAThread]
        private static void Main(string[] args)
        {
            if (!IsAdministrator())
            {
                // manifest 正常时不会走到这里；仅作为兜底
                MessageBox.Show(
                    L10n.T("请以管理员身份运行本程序（右键 → 以管理员身份运行）。",
                           "Please run this program as Administrator (right-click → Run as administrator)."),
                    L10n.T("需要管理员权限", "Administrator required"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var sourceDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
            var installDir = ResolveInstallDir(sourceDir);
            var app = new MainForm(sourceDir, installDir, args);
            Application.Run(app);
        }

        private static string ResolveInstallDir(string sourceDir)
        {
            // 若本程序已位于安装目录，则直接使用；否则用默认 Program Files\PPTAddin
            var currentFile = System.IO.Path.Combine(sourceDir, "current.txt");
            if (System.IO.File.Exists(currentFile)) return sourceDir;
            return RuntimeChecks.GetDefaultInstallDir();
        }

        public static bool IsAdministrator()
        {
            try
            {
                var identity = WindowsIdentity.GetCurrent();
                var principal = new WindowsPrincipal(identity);
                return principal.IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch { return false; }
        }
    }
}
