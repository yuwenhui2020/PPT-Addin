using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using UpProgress = PPTAddinSetup.Updater.ProgressCallback;

namespace PPTAddinSetup
{
    /// <summary>
    /// 安装/卸载/修复执行器。包含原 安装工具.bat 的全部能力：
    /// 运行库自检与静默安装、VSTO 注册（PPT+WPS）、Web 控制台端口 urlacl/防火墙初始化。
    /// </summary>
    internal class InstallEngine
    {
        private readonly string _installDir;
        private readonly string _sourceDir;   // 构建产物所在目录
        private readonly SlotManager _slots;
        private readonly List<string> _log = new List<string>();

        public InstallEngine(string installDir, string sourceDir)
        {
            _installDir = installDir;
            _sourceDir = sourceDir;
            _slots = new SlotManager(installDir);
        }

        public IReadOnlyList<string> Log { get { return _log; } }

        private void LogLine(string s)
        {
            _log.Add(s);
        }

        /// <summary>安装：复制插件到 A 槽 → 注册 → 端口初始化 → 卸载项。</summary>
        public bool Install(UpProgress progress, out string error)
        {
            error = null;
            try
            {
                if (!File.Exists(Path.Combine(_sourceDir, "PowerPointAddIn.vsto")))
                {
                    error = L10n.T("构建产物中缺少 PowerPointAddIn.vsto，请把安装程序与插件文件放在一起。",
                                   "PowerPointAddIn.vsto not found next to the setup. Keep the setup together with the package files.");
                    return false;
                }

                progress(5, L10n.T("准备安装目录...", "Preparing install directory..."));
                Directory.CreateDirectory(_installDir);
                _slots.EnsureSlotDirectories();

                // 把管理工具自身复制到安装目录，便于日后从"添加/删除程序"启动卸载/修复
                try
                {
                    var self = System.Reflection.Assembly.GetExecutingAssembly().Location;
                    if (!string.IsNullOrEmpty(self) && !string.Equals(Path.GetFullPath(self),
                            Path.GetFullPath(Path.Combine(_installDir, "SetupManager.exe")), StringComparison.OrdinalIgnoreCase))
                        File.Copy(self, Path.Combine(_installDir, "SetupManager.exe"), true);
                }
                catch { }

                progress(15, L10n.T("复制插件文件到槽 A...", "Copying add-in files to slot A..."));
                _slots.CopyPackageToSlot(_sourceDir, "A", (p, m) => progress(15 + p / 4, m));
                _slots.SetCurrentSlot("A");
                _slots.WriteVersion(ReadSourceVersion());

                // 运行库自检（已安装则跳过，缺失则给出提示并尝试静默安装）
                progress(45, L10n.T("检测运行库...", "Checking runtime..."));
                EnsureRuntimes((p, m) => progress(45 + p / 5, m));

                progress(60, L10n.T("注册 COM 加载项...", "Registering COM add-in..."));
                var manifest = RegistryWriter.BuildManifest(_slots.VstoPath("A"));
                var cu = RegistryWriter.RegisterCurrentUser(manifest);
                LogLine(L10n.T("当前用户注册：成功 {0} 项，失败 {1} 项", "Per-user registration: {0} ok, {1} failed", cu.Succeeded, cu.Failed));
                var lm = RegistryWriter.RegisterMachine(manifest);
                LogLine(L10n.T("系统级注册：成功 {0} 项，失败 {1} 项", "Machine-wide registration: {0} ok, {1} failed", lm.Succeeded, lm.Failed));

                progress(75, L10n.T("初始化 Web 控制台端口...", "Initializing web console ports..."));
                InitializePorts();

                progress(90, L10n.T("写入卸载信息...", "Writing uninstall entry..."));
                var uninstallCmd = "\"" + Path.Combine(_installDir, "SetupManager.exe") + "\" /uninstall";
                RegistryWriter.WriteUninstallEntry(_installDir, _slots.GetCurrentVersion(), uninstallCmd,
                    "https://github.com/yuwenhui2020/PPT-Addin");

                InstallWebConsoleShortcut();
                progress(100, L10n.T("安装完成", "Installation complete"));
                LogLine(L10n.T("安装完成，请重启 PowerPoint / WPS。", "Done. Restart PowerPoint / WPS to activate."));
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                LogLine(L10n.T("安装失败：", "Install failed: ") + ex.Message);
                return false;
            }
        }

        /// <summary>修复：先卸载注册，再完整重装（保留运行库）。</summary>
        public bool Repair(UpProgress progress, out string error)
        {
            LogLine(L10n.T("修复：先卸载现有注册...", "Repair: removing existing registration..."));
            RegistryWriter.Unregister();
            return Install(progress, out error);
        }

        /// <summary>卸载：删除注册（含 WPS）、卸载项、Web 控制台规则；默认保留安装目录供重装/回滚。</summary>
        public bool Uninstall(bool removeFiles, UpProgress progress, out string error)
        {
            error = null;
            try
            {
                progress(20, L10n.T("删除 COM 注册...", "Removing COM registration..."));
                var r = RegistryWriter.Unregister();
                LogLine(L10n.T("注销：成功 {0} 项，失败 {1} 项", "Unregistration: {0} ok, {1} failed", r.Succeeded, r.Failed));
                progress(50, L10n.T("删除卸载项...", "Removing uninstall entry..."));
                RegistryWriter.RemoveUninstallEntry();
                progress(70, L10n.T("清理 Web 控制台端口规则...", "Cleaning web console port rules..."));
                RemovePorts();
                if (removeFiles)
                {
                    progress(85, L10n.T("删除安装目录...", "Removing install directory..."));
                    TryDeleteDir(_installDir);
                }
                progress(100, L10n.T("卸载完成", "Uninstall complete"));
                LogLine(L10n.T("卸载完成，请重启 PowerPoint / WPS。", "Done. Restart PowerPoint / WPS."));
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        /// <summary>回滚：把指针切回另一槽并改写 Manifest。</summary>
        public string Rollback(UpProgress progress)
        {
            var old = _slots.GetCurrentSlot();
            var back = old == "A" ? "B" : "A";
            if (!_slots.SlotIsUsable(back))
                throw new InvalidOperationException(L10n.T("另一槽没有可用的插件文件，无法回滚。", "The other slot has no usable add-in files; cannot roll back."));
            progress(50, L10n.T("切换回槽 " + back + "...", "Switching back to slot " + back + "..."));
            _slots.SetCurrentSlot(back);
            RegistryWriter.UpdateManifest(RegistryWriter.BuildManifest(_slots.VstoPath(back)));
            progress(100, L10n.T("已回滚到槽 " + back, "Rolled back to slot " + back));
            LogLine(L10n.T("已回滚到槽 ", "Rolled back to slot ") + back);
            return back;
        }

        private string ReadSourceVersion()
        {
            var vf = Path.Combine(_sourceDir, "version.txt");
            if (File.Exists(vf)) return File.ReadAllText(vf).Trim();
            return "1.0.0.0";
        }

        /// <summary>运行库自检；缺失时尝试用随包 runtime\ 目录静默安装。</summary>
        private void EnsureRuntimes(UpProgress progress)
        {
            progress(0, L10n.T(".NET Framework 4.6.2...", ".NET Framework 4.6.2..."));
            if (!RuntimeChecks.IsNetFx462Installed())
            {
                LogLine(L10n.T(".NET Framework 4.6.2 未安装，尝试静默安装...", ".NET Framework 4.6.2 missing, trying silent install..."));
                TrySilentInstall(Path.Combine(_sourceDir, "runtime", "NDP462-KB3151800-x86-x64-AllOS-ENU.exe"), "/q /norestart");
            }

            progress(30, L10n.T("WebView2 运行时...", "WebView2 Runtime..."));
            var os = RuntimeChecks.GetOsInfo();
            var wv = RuntimeChecks.DetectWebView2();
            var compatible = RuntimeChecks.IsWebView2Compatible(os, wv);
            if (!compatible)
            {
                if (os.IsLegacy && wv.Installed && wv.Version.Major > RuntimeChecks.WebView2MaxLegacyBuild)
                {
                    LogLine(L10n.T("检测到 WebView2 " + wv.VersionText + "，但在 Win7/8/8.1 上只支持到 109；需安装 Fixed Version 109。",
                                   "WebView2 " + wv.VersionText + " detected, but Win7/8/8.1 only support up to 109; install Fixed Version 109."));
                    TrySilentInstall(Path.Combine(_sourceDir, "runtime", "WebView2Fixed109.exe"), "/silent /install");
                }
                else if (!wv.Installed)
                {
                    LogLine(L10n.T("未检测到 WebView2，尝试静默安装...", "WebView2 not found, trying silent install..."));
                    var pkg = Path.Combine(_sourceDir, "runtime", "MicrosoftEdgeWebView2RuntimeInstallerX64.exe");
                    if (!File.Exists(pkg)) pkg = Path.Combine(_sourceDir, "runtime", "MicrosoftEdgeWebview2Setup.exe");
                    TrySilentInstall(pkg, "/silent /install");
                }
            }

            progress(60, L10n.T(".NET 8 桌面运行库...", ".NET 8 Desktop Runtime..."));
            // 仅 独立放映程序 需要 .NET 8；缺失不阻断插件安装，仅记录
            var dotnet8Pkg = Path.Combine(_sourceDir, "runtime", "windowsdesktop-runtime-8.0.16-win-x64.exe");
            if (File.Exists(dotnet8Pkg) && !IsDotNet8DesktopInstalled())
                TrySilentInstall(dotnet8Pkg, "/install /quiet /norestart");

            progress(100, L10n.T("运行库检测完毕", "Runtime check finished"));
        }

        private static bool IsDotNet8DesktopInstalled()
        {
            try
            {
                var dirs = Directory.GetDirectories(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "dotnet", "shared", "Microsoft.WindowsDesktop.App"));
                foreach (var d in dirs)
                    if (File.Exists(Path.Combine(d, "PresentationCore.dll"))) return true;
            }
            catch { }
            return false;
        }

        private void TrySilentInstall(string exe, string args)
        {
            if (!File.Exists(exe))
            {
                LogLine(L10n.T("未找到运行库安装包：", "Runtime package not found: ") + exe);
                return;
            }
            try
            {
                var psi = new ProcessStartInfo(exe, args) { UseShellExecute = false, CreateNoWindow = true };
                var p = Process.Start(psi);
                if (p != null)
                {
                    p.WaitForExit(300000);
                    LogLine(L10n.T("安装 ", "Installed ") + Path.GetFileName(exe) + L10n.T("，退出码 ", ", exit code ") + p.ExitCode);
                }
            }
            catch (Exception ex)
            {
                LogLine(L10n.T("静默安装失败：", "Silent install failed: ") + ex.Message);
            }
        }

        private static readonly int[] ConsolePorts = { 8887, 8888, 8889, 8890, 8891, 8892 };

        private void InitializePorts()
        {
            foreach (var port in ConsolePorts)
            {
                RunNetsh("http delete urlacl url=http://+:" + port + "/");
                RunNetsh("http add urlacl url=http://+:" + port + "/ user=\"" + Environment.UserDomainName + "\\" + Environment.UserName + "\"");
                var rule = "RemoteControl_" + port;
                RunNetsh("advfirewall firewall delete rule name=\"" + rule + "\"");
                RunNetsh("advfirewall firewall add rule name=\"" + rule + "\" dir=in action=allow protocol=TCP localport=" + port);
            }
            LogLine(L10n.T("Web 控制台端口 8887-8892 已初始化。", "Web console ports 8887-8892 initialized."));
        }

        private void RemovePorts()
        {
            foreach (var port in ConsolePorts)
            {
                RunNetsh("http delete urlacl url=http://+:" + port + "/");
                RunNetsh("advfirewall firewall delete rule name=\"RemoteControl_" + port + "\"");
            }
        }

        private void RunNetsh(string args)
        {
            try
            {
                var psi = new ProcessStartInfo("netsh", args)
                {
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };
                using (var p = Process.Start(psi))
                {
                    if (p != null) p.WaitForExit(15000);
                }
            }
            catch { }
        }

        private void InstallWebConsoleShortcut()
        {
            // WebConsole/index.html 已随插件复制到槽目录；此处仅记录路径供用户打开
            var wc = Path.Combine(_slots.SlotPath("A"), "WebConsole", "index.html");
            if (File.Exists(wc)) LogLine(L10n.T("Web 控制台页面：", "Web console page: ") + wc);
        }

        private static void TryDeleteDir(string dir)
        {
            try { if (Directory.Exists(dir)) Directory.Delete(dir, true); }
            catch { }
        }
    }
}
