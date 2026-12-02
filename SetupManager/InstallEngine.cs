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

                // 便携版独立于 A/B 槽，固定在 <pptaddin>\protable，便于与 VSTO 版区分。
                InstallPortable();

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
                    progress(80, L10n.T("删除便携版目录...", "Removing portable edition folder..."));
                    TryDeleteDir(Path.Combine(_installDir, "protable"));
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

        /// <summary>
        /// 安装便携版到 <安装目录>\protable。便携版不参与 A/B 槽切换，
        /// 因此单独存放；缺包时仅记录日志，不阻断 VSTO 插件安装。
        /// </summary>
        private void InstallPortable()
        {
            try
            {
                string source = Path.Combine(_sourceDir, "protable");
                if (!Directory.Exists(source) || !File.Exists(Path.Combine(source, "PPTAddinPortable.exe")))
                {
                    LogLine(L10n.T("未找到便携版目录 protable，跳过。", "Portable folder protable not found, skipped."));
                    return;
                }
                string target = Path.Combine(_installDir, "protable");
                if (Directory.Exists(target)) Directory.Delete(target, true);
                Updater.CopyDirectoryRecursive(source, target, null);
                LogLine(L10n.T("便携版已安装到：", "Portable edition installed to: ") + target);
            }
            catch (Exception ex)
            {
                LogLine(L10n.T("便携版安装失败（不影响 VSTO 插件）：", "Portable install failed (VSTO unaffected): ") + ex.Message);
            }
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

        /// <summary>
        /// 下载并安装 WebView2 运行时。mode="portable" 时把固定版本 CAB 解包到 WebView2Runtime 目录
        /// （随插件部署，无需系统安装）；mode="system" 时下载 Evergreen 引导程序并静默安装。
        /// 返回是否成功；进度与日志通过回调反馈给 UI。
        /// </summary>
        public bool InstallWebView2(string mode, string url, string sha256,
            UpProgress progress, Action<DownloadReport> downloadProgress,
            Func<ManagedDownloader> downloaderFactory, out string error)
        {
            error = null;
            var os = RuntimeChecks.GetOsInfo();
            var isPortable = string.Equals(mode, "portable", StringComparison.OrdinalIgnoreCase);
            try
            {
                if (isPortable)
                {
                    // 便携版：下载 CAB → expand → 放入安装目录与各槽的 WebView2Runtime
                    var cacheDir = Path.Combine(_installDir, "cache");
                    Directory.CreateDirectory(cacheDir);
                    var cab = Path.Combine(cacheDir, "WebView2FixedRuntime.cab");
                    progress(10, L10n.T("下载固定版本运行时...", "Downloading fixed-version runtime..."));
                    var dl = downloaderFactory();
                    if (File.Exists(url))
                    {
                        // 本地 CAB：直接复制，不走 HTTP 下载
                        File.Copy(url, cab, true);
                        if (downloadProgress != null)
                            downloadProgress(new DownloadReport { Percent = 100, BytesReceived = new FileInfo(cab).Length, TotalBytes = new FileInfo(cab).Length, Phase = L10n.T("已使用本地 CAB", "Using local CAB") });
                    }
                    else if (!dl.Download(url, cab, sha256, downloadProgress))
                    {
                        error = L10n.T("固定版本运行时下载未完成。", "Fixed-version runtime download did not complete.");
                        return false;
                    }
                    progress(70, L10n.T("解包固定版本运行时...", "Expanding fixed-version runtime..."));
                    var runtimeRoot = Path.Combine(_installDir, "WebView2Runtime");
                    ManagedDownloader.ExpandRuntimeCab(cab, runtimeRoot);
                    // 同步到两个槽，保证 A/B 更新后仍可用
                    foreach (var slot in new[] { "A", "B" })
                    {
                        var slotRuntime = Path.Combine(_slots.SlotPath(slot), "WebView2Runtime");
                        if (!Directory.Exists(slotRuntime)) Directory.CreateDirectory(slotRuntime);
                        Updater.CopyDirectoryRecursive(runtimeRoot, slotRuntime, null);
                    }
                    // 微软要求：固定版本运行时目录需授权给 ALL APPLICATION PACKAGES /
                    // ALL RESTRICTED APPLICATION PACKAGES，否则 Win10+ 上 WebView2 初始化会失败。
                    GrantFixedRuntimeAcl(runtimeRoot);
                    var ver = RuntimeChecks.DetectWebView2Full(_sourceDir, _installDir).PortableVersionText;
                    progress(100, L10n.T("便携运行时已部署：", "Portable runtime deployed: ") + ver);
                    LogLine(L10n.T("便携 WebView2 运行时已部署到 ", "Portable WebView2 runtime deployed to ") + runtimeRoot);
                    try { File.Delete(cab); } catch { }
                    return true;
                }
                else
                {
                    // 系统版：下载 Evergreen 引导程序 → 静默安装。
                    // 下载物会以管理员权限静默执行，故强制只从微软官方域名获取。
                    if (!IsTrustedBootstrapperUrl(url))
                        throw new InvalidOperationException(L10n.T("WebView2 引导程序地址不受信任，只允许微软官方域名。",
                                                                   "Untrusted WebView2 bootstrapper URL; only Microsoft domains are allowed."));
                    var runtimeDir = Path.Combine(_sourceDir, "runtime");
                    if (!Directory.Exists(runtimeDir)) Directory.CreateDirectory(runtimeDir);
                    var exe = Path.Combine(runtimeDir, "MicrosoftEdgeWebview2Setup.exe");
                    progress(10, L10n.T("下载 WebView2 引导程序...", "Downloading WebView2 bootstrapper..."));
                    var dl = downloaderFactory();
                    if (!dl.Download(url, exe, sha256, downloadProgress))
                    {
                        error = L10n.T("WebView2 引导程序下载未完成。", "WebView2 bootstrapper download did not complete.");
                        return false;
                    }
                    progress(70, L10n.T("静默安装 WebView2...", "Silently installing WebView2..."));
                    TrySilentInstall(exe, "/silent /install");
                    var after = RuntimeChecks.DetectWebView2();
                    if (!after.Installed)
                    {
                        error = L10n.T("安装后未检测到 WebView2 运行时。", "WebView2 runtime not detected after installation.");
                        return false;
                    }
                    if (os.IsLegacy && after.Version.Major > RuntimeChecks.WebView2MaxLegacyBuild)
                    {
                        error = L10n.T("旧系统上 Evergreen 版本超过 109，请改用便携固定版。", "Evergreen version exceeds 109 on legacy OS; use portable fixed version instead.");
                        return false;
                    }
                    progress(100, L10n.T("WebView2 已安装：", "WebView2 installed: ") + after.VersionText);
                    LogLine(L10n.T("系统 WebView2 运行时已安装：", "System WebView2 runtime installed: ") + after.VersionText);
                    return true;
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                LogLine(L10n.T("WebView2 安装失败：", "WebView2 install failed: ") + ex.Message);
                return false;
            }
        }

        /// <summary>
        /// 引导程序会被静默执行，只允许来自微软官方域名（go.microsoft.com / download.microsoft.com 等）
        /// 的 HTTPS 地址，防止用户被诱导粘贴恶意 EXE 链接后以管理员权限执行。
        /// </summary>
        internal static bool IsTrustedBootstrapperUrl(string url)
        {
            if (!ManagedDownloader.IsHttpsUrl(url)) return false;
            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri)) return false;
            var host = uri.Host.ToLowerInvariant();
            return host == "go.microsoft.com" || host == "download.microsoft.com" ||
                   host == "aka.ms" || host.EndsWith(".microsoft.com");
        }

        private static void GrantFixedRuntimeAcl(string dir)
        {
            foreach (var sid in new[] { "*S-1-15-2-2", "*S-1-15-2-1" })
            {
                RunNetshless("icacls", "\"" + dir + "\" /grant " + sid + ":(OI)(CI)(RX) /T /Q");
            }
        }

        private static void RunNetshless(string exe, string args)
        {
            try
            {
                var psi = new ProcessStartInfo(exe, args) { UseShellExecute = false, CreateNoWindow = true };
                using (var p = Process.Start(psi))
                {
                    if (p != null) p.WaitForExit(120000);
                }
            }
            catch { }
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
