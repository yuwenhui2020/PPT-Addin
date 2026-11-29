using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PPTAddinSetup
{
    /// <summary>
    /// 安装管理工具主界面：安装 / 卸载 / 修复 / 检查更新 / A-B 切换 / 回滚。
    /// 所有文案通过 L10n 双语渲染，语言可即时切换。
    /// </summary>
    internal class MainForm : Form
    {
        private readonly string _sourceDir;
        private string _installDir;
        private readonly string[] _args;
        private bool _busy;

        private Label _lblTitle, _lblInstallDir, _lblEnv, _lblStatus, _lblVersion, _lblLang;
        private Label _lblWvTitle, _lblWvSpeed, _lblWvMode, _lblWvUrl, _lblWvHint;
        private Label _lblPortTitle, _lblPortInfo, _lblPortUrl, _lblPortSpeed;
        private TextBox _txtInstallDir, _txtLog, _txtWvUrl, _txtPortUrl;
        private Button _btnBrowse, _btnInstall, _btnRepair, _btnUninstall, _btnUpdate, _btnRollback, _btnLang, _btnCheck;
        private Button _btnWvDetect, _btnWvInstall, _btnWvPause, _btnWvResume, _btnWvCancel, _btnWvBrowseCab;
        private Button _btnPortCheck, _btnPortDownload, _btnPortFolder, _btnPortReleases;
        private CheckBox _chkRemoveFiles;
        private ComboBox _cmbLang, _cmbWvMode;
        private ProgressBar _progress, _wvProgress, _portProgress;
        private ManagedDownloader _downloader;
        private bool _wvBusy;
        private bool _portBusy;
        private bool _applyingLanguage;
        private string _portVersion;

        public MainForm(string sourceDir, string installDir, string[] args)
        {
            _sourceDir = sourceDir;
            _installDir = installDir;
            _args = args ?? new string[0];
            InitializeComponent();
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            ApplyLanguage();
            RefreshEnvironment();
            HandleSilentArgs();
        }

        private void InitializeComponent()
        {
            this.Text = "PPTAddin Setup Manager";
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.ClientSize = new Size(760, 970);
            this.Font = new Font("Segoe UI", 9F);
            this.BackColor = Color.FromArgb(245, 246, 248);

            _lblTitle = new Label { Left = 20, Top = 16, Width = 720, Height = 30, Font = new Font("Segoe UI", 16F, FontStyle.Bold), ForeColor = Color.FromArgb(32, 48, 72) };
            this.Controls.Add(_lblTitle);

            _lblLang = new Label { Left = 20, Top = 54, Width = 90, Height = 24, TextAlign = ContentAlignment.MiddleLeft };
            _cmbLang = new ComboBox { Left = 110, Top = 51, Width = 120, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbLang.Items.Add("中文");
            _cmbLang.Items.Add("English");
            _cmbLang.SelectedIndex = L10n.IsChinese ? 0 : 1;
            _cmbLang.SelectedIndexChanged += (s, e) =>
            {
                if (_applyingLanguage) return;
                L10n.Language = _cmbLang.SelectedIndex == 0 ? "zh" : "en";
                ApplyLanguage();
            };
            this.Controls.Add(_lblLang);
            this.Controls.Add(_cmbLang);

            _btnLang = new Button { Left = 245, Top = 50, Width = 90, Height = 26 };
            _btnLang.Click += (s, e) => { ApplyLanguage(); RefreshEnvironment(); };
            this.Controls.Add(_btnLang);

            _lblInstallDir = new Label { Left = 20, Top = 92, Width = 110, Height = 24, TextAlign = ContentAlignment.MiddleLeft };
            _txtInstallDir = new TextBox { Left = 135, Top = 89, Width = 520, Height = 26 };
            _txtInstallDir.Text = _installDir;
            _btnBrowse = new Button { Left = 665, Top = 88, Width = 75, Height = 28 };
            _btnBrowse.Click += BtnBrowse_Click;
            this.Controls.Add(_lblInstallDir);
            this.Controls.Add(_txtInstallDir);
            this.Controls.Add(_btnBrowse);

            _lblEnv = new Label { Left = 20, Top = 128, Width = 720, Height = 92, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(10, 8, 10, 8), Font = new Font("Consolas", 9F) };
            this.Controls.Add(_lblEnv);

            _lblVersion = new Label { Left = 20, Top = 230, Width = 720, Height = 22, ForeColor = Color.FromArgb(90, 90, 90) };
            this.Controls.Add(_lblVersion);

            _btnInstall = MakeButton(20, 262, "Install", 130);
            _btnInstall.Click += BtnInstall_Click;
            _btnRepair = MakeButton(160, 262, "Repair", 130);
            _btnRepair.Click += BtnRepair_Click;
            _btnUninstall = MakeButton(300, 262, "Uninstall", 130);
            _btnUninstall.Click += BtnUninstall_Click;
            _btnUpdate = MakeButton(440, 262, "Check update", 150);
            _btnUpdate.Click += BtnUpdate_Click;
            _btnCheck = MakeButton(600, 262, "Refresh env", 140);
            _btnCheck.Click += (s, e) => RefreshEnvironment();

            _btnRollback = MakeButton(20, 302, "Rollback A/B", 150);
            _btnRollback.Click += BtnRollback_Click;

            _chkRemoveFiles = new CheckBox { Left = 185, Top = 305, Width = 300, Height = 24 };
            this.Controls.Add(_chkRemoveFiles);

            _progress = new ProgressBar { Left = 20, Top = 344, Width = 720, Height = 18, Style = ProgressBarStyle.Continuous };
            this.Controls.Add(_progress);

            // ——— WebView2 管理与安装控制 ———
            _lblWvTitle = new Label { Left = 20, Top = 375, Width = 720, Height = 22, Font = new Font("Segoe UI", 11F, FontStyle.Bold), ForeColor = Color.FromArgb(32, 48, 72) };
            this.Controls.Add(_lblWvTitle);

            _lblWvMode = new Label { Left = 20, Top = 402, Width = 110, Height = 22, TextAlign = ContentAlignment.MiddleLeft };
            _cmbWvMode = new ComboBox { Left = 130, Top = 399, Width = 250, Height = 24, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbWvMode.Items.Add("system");
            _cmbWvMode.Items.Add("portable");
            _cmbWvMode.SelectedIndex = 0;
            _cmbWvMode.SelectedIndexChanged += CmbWvMode_SelectedIndexChanged;
            this.Controls.Add(_lblWvMode);
            this.Controls.Add(_cmbWvMode);

            _lblWvUrl = new Label { Left = 20, Top = 430, Width = 110, Height = 22, TextAlign = ContentAlignment.MiddleLeft };
            _txtWvUrl = new TextBox { Left = 130, Top = 427, Width = 500, Height = 24 };
            _btnWvBrowseCab = new Button { Left = 640, Top = 426, Width = 100, Height = 26 };
            _btnWvBrowseCab.Click += BtnWvBrowseCab_Click;
            this.Controls.Add(_lblWvUrl);
            this.Controls.Add(_txtWvUrl);
            this.Controls.Add(_btnWvBrowseCab);

            _lblWvHint = new Label { Left = 20, Top = 456, Width = 720, Height = 30, ForeColor = Color.FromArgb(100, 100, 100), Font = new Font("Segoe UI", 8F) };
            this.Controls.Add(_lblWvHint);

            _btnWvDetect = new Button { Left = 20, Top = 490, Width = 110, Height = 28 };
            _btnWvDetect.Click += (s, e) => RefreshEnvironment();
            _btnWvInstall = new Button { Left = 140, Top = 490, Width = 130, Height = 28 };
            _btnWvInstall.Click += BtnWvInstall_Click;
            _btnWvPause = new Button { Left = 282, Top = 490, Width = 90, Height = 28 };
            _btnWvPause.Click += (s, e) => { if (_downloader != null) _downloader.Pause(); UpdateWvButtons(); };
            _btnWvResume = new Button { Left = 382, Top = 490, Width = 90, Height = 28 };
            _btnWvResume.Click += (s, e) => { if (_downloader != null) _downloader.Resume(); UpdateWvButtons(); };
            _btnWvCancel = new Button { Left = 482, Top = 490, Width = 90, Height = 28 };
            _btnWvCancel.Click += (s, e) => { if (_downloader != null) _downloader.Cancel(); UpdateWvButtons(); };
            this.Controls.Add(_btnWvDetect);
            this.Controls.Add(_btnWvInstall);
            this.Controls.Add(_btnWvPause);
            this.Controls.Add(_btnWvResume);
            this.Controls.Add(_btnWvCancel);

            _wvProgress = new ProgressBar { Left = 20, Top = 526, Width = 720, Height = 14, Style = ProgressBarStyle.Continuous };
            this.Controls.Add(_wvProgress);
            _lblWvSpeed = new Label { Left = 20, Top = 544, Width = 720, Height = 22, ForeColor = Color.FromArgb(50, 100, 140) };
            this.Controls.Add(_lblWvSpeed);

            // ——— 便携版 GitHub 下载 ———
            _lblPortTitle = new Label { Left = 20, Top = 575, Width = 720, Height = 22, Font = new Font("Segoe UI", 11F, FontStyle.Bold), ForeColor = Color.FromArgb(32, 48, 72) };
            this.Controls.Add(_lblPortTitle);

            _lblPortInfo = new Label { Left = 20, Top = 601, Width = 720, Height = 22, ForeColor = Color.FromArgb(90, 90, 90) };
            this.Controls.Add(_lblPortInfo);

            _lblPortUrl = new Label { Left = 20, Top = 629, Width = 110, Height = 22, TextAlign = ContentAlignment.MiddleLeft };
            _txtPortUrl = new TextBox { Left = 130, Top = 626, Width = 610, Height = 24 };
            this.Controls.Add(_lblPortUrl);
            this.Controls.Add(_txtPortUrl);

            _btnPortCheck = new Button { Left = 20, Top = 658, Width = 120, Height = 28 };
            _btnPortCheck.Click += BtnPortCheck_Click;
            _btnPortDownload = new Button { Left = 150, Top = 658, Width = 140, Height = 28 };
            _btnPortDownload.Click += BtnPortDownload_Click;
            _btnPortFolder = new Button { Left = 300, Top = 658, Width = 130, Height = 28 };
            _btnPortFolder.Click += (s, e) => OpenPath(PortableUpdater.DownloadDirectory());
            _btnPortReleases = new Button { Left = 440, Top = 658, Width = 130, Height = 28 };
            _btnPortReleases.Click += (s, e) => OpenPath(PortableUpdater.ReleasesPage);
            this.Controls.Add(_btnPortCheck);
            this.Controls.Add(_btnPortDownload);
            this.Controls.Add(_btnPortFolder);
            this.Controls.Add(_btnPortReleases);

            _portProgress = new ProgressBar { Left = 20, Top = 694, Width = 720, Height = 14, Style = ProgressBarStyle.Continuous };
            this.Controls.Add(_portProgress);
            _lblPortSpeed = new Label { Left = 20, Top = 712, Width = 720, Height = 22, ForeColor = Color.FromArgb(50, 100, 140) };
            this.Controls.Add(_lblPortSpeed);

            _txtLog = new TextBox { Left = 20, Top = 744, Width = 720, Height = 180, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, BackColor = Color.White, Font = new Font("Consolas", 9F) };
            this.Controls.Add(_txtLog);

            _lblStatus = new Label { Left = 20, Top = 934, Width = 720, Height = 24, ForeColor = Color.FromArgb(50, 120, 60) };
            this.Controls.Add(_lblStatus);
        }

        private Button MakeButton(int left, int top, string text, int width)
        {
            var b = new Button { Left = left, Top = top, Width = width, Height = 32, Text = text };
            this.Controls.Add(b);
            return b;
        }

        private void CmbWvMode_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_applyingLanguage) return;
            ApplyLanguage();
            UpdateWvUrlHint();
        }

        private void ApplyLanguage()
        {
            // 重入保护：语言切换会改写 ComboBox.Items，而 Items 改写会触发
            // SelectedIndexChanged，若不拦截会无限递归、卡死 UI 线程。
            if (_applyingLanguage) return;
            _applyingLanguage = true;
            try
            {
                _lblTitle.Text = L10n.T("PPT 插件 — 安装工具", "PPT Add-in — Setup Tool");
                _lblLang.Text = L10n.T("语言：", "Language:");
                _btnLang.Text = L10n.T("刷新文案", "Reapply");
                _lblInstallDir.Text = L10n.T("安装目录：", "Install folder:");
                _btnBrowse.Text = L10n.T("浏览...", "Browse...");
                _btnInstall.Text = L10n.T("安装", "Install");
                _btnRepair.Text = L10n.T("修复", "Repair");
                _btnUninstall.Text = L10n.T("卸载", "Uninstall");
                _btnUpdate.Text = L10n.T("检查更新", "Check update");
                _btnCheck.Text = L10n.T("刷新环境", "Refresh env");
                _btnRollback.Text = L10n.T("回滚到另一槽", "Rollback A/B");
                _chkRemoveFiles.Text = L10n.T("卸载时删除安装目录", "Delete install folder on uninstall");
                this.Text = L10n.T("PPT 插件安装工具（管理员）", "PPT Add-in Setup Tool (Administrator)");
                _lblStatus.Text = L10n.T("就绪。", "Ready.");
                // WebView2 管理面板
                _lblWvTitle.Text = L10n.T("WebView2 运行时管理", "WebView2 Runtime Management");
                _lblWvMode.Text = L10n.T("安装方式：", "Install mode:");
                // 改写 Items 会触发 SelectedIndexChanged，先解绑事件再改，避免递归（曾导致点“应用语言”后卡死）。
                _cmbWvMode.SelectedIndexChanged -= CmbWvMode_SelectedIndexChanged;
                try
                {
                    _cmbWvMode.Items[0] = L10n.T("系统安装（Evergreen，自动更新）", "System (Evergreen, auto-update)");
                    _cmbWvMode.Items[1] = L10n.T("便携内置（固定版，随插件部署）", "Portable (fixed version, deployed with add-in)");
                }
                finally
                {
                    _cmbWvMode.SelectedIndexChanged += CmbWvMode_SelectedIndexChanged;
                }
                _lblWvUrl.Text = L10n.T("下载地址：", "Download URL:");
                _btnWvBrowseCab.Text = L10n.T("选择本地CAB", "Pick local CAB");
                _btnWvDetect.Text = L10n.T("刷新检测", "Re-detect");
                _btnWvInstall.Text = L10n.T("下载并安装", "Download & install");
                _btnWvPause.Text = L10n.T("暂停", "Pause");
                _btnWvResume.Text = L10n.T("继续", "Resume");
                _btnWvCancel.Text = L10n.T("取消", "Cancel");
                // 便携版 GitHub 下载面板
                _lblPortTitle.Text = L10n.T("便携版下载（GitHub）", "Portable edition download (GitHub)");
                _lblPortInfo.Text = L10n.T("本机版本：", "Local version: ") + PortableUpdater.CurrentVersion(_installDir) +
                                    "    " + L10n.T("可通过 version.md / release.md 检查 GitHub 上的新版本并下载 ZIP 压缩包。",
                                                   "version.md / release.md on GitHub are used to check for a newer ZIP package.");
                _lblPortUrl.Text = L10n.T("下载链接：", "Download URL:");
                if (string.IsNullOrWhiteSpace(_txtPortUrl.Text))
                    _txtPortUrl.Text = PortableUpdater.BuildDownloadUrl(PortableUpdater.EmbeddedVersion);
                _btnPortCheck.Text = L10n.T("检查版本", "Check version");
                _btnPortDownload.Text = L10n.T("下载便携版", "Download portable");
                _btnPortFolder.Text = L10n.T("打开下载目录", "Open folder");
                _btnPortReleases.Text = L10n.T("GitHub 发布页", "GitHub releases");
                UpdateWvUrlHint();
                UpdatePortButtons();
            }
            finally
            {
                _applyingLanguage = false;
            }
        }

        private void UpdateWvUrlHint()
        {
            if (_lblWvHint == null) return;
            _lblWvHint.Text = _cmbWvMode.SelectedIndex == 1
                ? L10n.T("便携版：填写 Microsoft Update Catalog 的固定版 CAB 下载地址，或点“选择本地CAB”。Win7/8/8.1 必须用 109.0.1518.78 固定版。",
                         "Portable: paste a fixed-version CAB URL from Microsoft Update Catalog, or pick a local CAB. Win7/8/8.1 require fixed version 109.0.1518.78.")
                : L10n.T("系统版：默认使用微软官方 Evergreen 引导程序在线安装；也可粘贴其它 bootstrapper 地址。",
                         "System: uses the official Microsoft Evergreen bootstrapper by default; you may paste another bootstrapper URL.");
        }

        private static readonly string DefaultBootstraperUrl = "https://go.microsoft.com/fwlink/p/?LinkId=2124703";

        private void BtnWvBrowseCab_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Filter = L10n.T("WebView2 CAB 包 (*.cab)|*.cab|所有文件 (*.*)|*.*", "WebView2 CAB (*.cab)|*.cab|All files (*.*)|*.*");
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    _txtWvUrl.Text = dlg.FileName; // 本地文件：DownloadManager 会识别 file:// 之外的本地路径
                    _cmbWvMode.SelectedIndex = 1;
                }
            }
        }

        private void RefreshEnvironment()
        {
            var os = RuntimeChecks.GetOsInfo();
            var wv = RuntimeChecks.DetectWebView2Full(_sourceDir, _installDir);
            var compatible = RuntimeChecks.IsWebView2Compatible(os, wv);
            var net = RuntimeChecks.IsNetFx462Installed();
            var office = RuntimeChecks.IsOfficeInstalled();
            var wps = RuntimeChecks.IsWpsInstalled();
            var slots = new SlotManager(_installDir);
            var current = slots.GetCurrentSlot();
            var version = slots.GetCurrentVersion();

            var lines = new List<string>
            {
                L10n.T("系统：", "OS: ") + os.Display,
                L10n.T(".NET Framework 4.6.2：", ".NET Framework 4.6.2: ") + (net ? L10n.T("已安装", "installed") : L10n.T("未安装", "missing")),
                L10n.T("WebView2（系统）：", "WebView2 (system): ") + (wv.Installed ? wv.VersionText + " (" + wv.Architecture + ")" : L10n.T("未安装", "missing")),
                L10n.T("WebView2（便携）：", "WebView2 (portable): ") + (wv.PortableInstalled ? wv.PortableVersionText + "  " + wv.PortableDir : L10n.T("未部署", "not deployed")) +
                    "    " + L10n.T("有效运行时：", "Effective: ") + wv.EffectiveVersionText + (compatible ? "  [OK]" : "  [" + L10n.T("不兼容", "incompatible") + "]"),
                L10n.T("Office：", "Office: ") + (office ? L10n.T("已检测到", "detected") : L10n.T("未检测到", "not detected")) +
                    "    " + L10n.T("WPS：", "WPS: ") + (wps ? L10n.T("已检测到", "detected") : L10n.T("未检测到", "not detected"))
            };
            if (os.IsLegacy)
                lines.Add("  ! " + L10n.T("旧系统：WebView2 最高支持 109（Fixed Version），Evergreen 自动更新会导致插件失效。",
                                          "Legacy OS: WebView2 is supported only up to 109 (Fixed Version); Evergreen auto-update will break the add-in."));
            _lblEnv.Text = string.Join(Environment.NewLine, lines);
            _lblVersion.Text = L10n.T("当前槽：", "Active slot: ") + current + "    " + L10n.T("版本：", "Version: ") + version +
                               "    " + L10n.T("源目录：", "Source: ") + _sourceDir;
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.SelectedPath = _txtInstallDir.Text;
                dlg.Description = L10n.T("选择安装目录（默认 D:\\Program Files\\PPTAddin）", "Choose install folder (default D:\\Program Files\\PPTAddin)");
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    _txtInstallDir.Text = dlg.SelectedPath;
            }
        }

        private void SetBusy(bool busy, string status)
        {
            _busy = busy;
            foreach (var c in new Control[] { _btnInstall, _btnRepair, _btnUninstall, _btnUpdate, _btnRollback, _btnBrowse, _btnCheck })
                c.Enabled = !busy;
            UpdatePortButtons();
            _lblStatus.Text = status;
            Application.DoEvents();
        }

        private void AppendLog(string s)
        {
            if (_txtLog.InvokeRequired) { _txtLog.Invoke(new Action(() => AppendLog(s))); return; }
            _txtLog.AppendText(s + Environment.NewLine);
        }

        private Updater.ProgressCallback Progress()
        {
            return (p, m) =>
            {
                if (_progress.InvokeRequired)
                    _progress.Invoke(new Action(() => { _progress.Value = Math.Max(0, Math.Min(100, p)); }));
                else
                    _progress.Value = Math.Max(0, Math.Min(100, p));
                if (!string.IsNullOrEmpty(m)) AppendLog(m);
            };
        }

        private void BtnInstall_Click(object sender, EventArgs e)
        {
            if (_busy) return;
            _installDir = _txtInstallDir.Text.Trim();
            SetBusy(true, L10n.T("正在安装...", "Installing..."));
            _txtLog.Clear();
            var engine = new InstallEngine(_installDir, _sourceDir);
            string err;
            var ok = engine.Install(Progress(), out err);
            foreach (var l in engine.Log) AppendLog(l);
            SetBusy(false, ok ? L10n.T("安装完成，请重启 PowerPoint / WPS。", "Installed. Restart PowerPoint / WPS.") : L10n.T("安装失败：", "Failed: ") + err);
            RefreshEnvironment();
        }

        private void BtnRepair_Click(object sender, EventArgs e)
        {
            if (_busy) return;
            _installDir = _txtInstallDir.Text.Trim();
            if (MessageBox.Show(L10n.T("修复会先卸载再重装插件（保留运行库），继续吗？", "Repair will uninstall then reinstall the add-in (runtime kept). Continue?"),
                    L10n.T("修复", "Repair"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            SetBusy(true, L10n.T("正在修复...", "Repairing..."));
            _txtLog.Clear();
            var engine = new InstallEngine(_installDir, _sourceDir);
            string err;
            var ok = engine.Repair(Progress(), out err);
            foreach (var l in engine.Log) AppendLog(l);
            SetBusy(false, ok ? L10n.T("修复完成。", "Repair complete.") : L10n.T("修复失败：", "Repair failed: ") + err);
            RefreshEnvironment();
        }

        private void BtnUninstall_Click(object sender, EventArgs e)
        {
            if (_busy) return;
            _installDir = _txtInstallDir.Text.Trim();
            if (MessageBox.Show(L10n.T("确定要卸载插件吗？", "Uninstall the add-in?"),
                    L10n.T("卸载", "Uninstall"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            SetBusy(true, L10n.T("正在卸载...", "Uninstalling..."));
            _txtLog.Clear();
            var engine = new InstallEngine(_installDir, _sourceDir);
            string err;
            var ok = engine.Uninstall(_chkRemoveFiles.Checked, Progress(), out err);
            foreach (var l in engine.Log) AppendLog(l);
            SetBusy(false, ok ? L10n.T("卸载完成。", "Uninstall complete.") : L10n.T("卸载失败：", "Uninstall failed: ") + err);
            RefreshEnvironment();
        }

        private async void BtnUpdate_Click(object sender, EventArgs e)
        {
            if (_busy) return;
            _installDir = _txtInstallDir.Text.Trim();
            SetBusy(true, L10n.T("正在检查更新...", "Checking for updates..."));
            _txtLog.Clear();
            try
            {
                var updater = new Updater(_installDir);
                // 网络请求放到后台线程，结果回到 UI 线程后再弹框，避免跨线程竞态
                var info = await Task.Run(() => updater.FetchManifest());
                if (info == null)
                {
                    AppendLog(L10n.T("无法获取更新信息（离线或网络错误），已跳过。", "Could not fetch update info (offline or network error); skipped."));
                    SetBusy(false, L10n.T("检查完成：无更新信息。", "Check done: no update info."));
                    return;
                }
                var local = new SlotManager(_installDir).GetCurrentVersion();
                var cmp = Updater.CompareVersion(info.Version, local);
                if (cmp <= 0)
                {
                    AppendLog(L10n.T("已是最新版本：", "Already up to date: ") + local);
                    SetBusy(false, L10n.T("已是最新版本。", "Up to date."));
                    return;
                }
                var notes = string.IsNullOrEmpty(info.Notes) ? "" : Environment.NewLine + L10n.T("更新说明：", "Notes: ") + info.Notes;
                var ask = MessageBox.Show(
                    L10n.T("发现新版本 ", "New version ") + info.Version +
                    L10n.T("，是否无干扰更新？\n（下载到备用槽，下次启动 PowerPoint 生效，可回滚）",
                           " available. Update without interruption?\n(Downloads to inactive slot, active next PowerPoint launch, rollback available)") + notes,
                    L10n.T("发现更新", "Update available"), MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (ask != DialogResult.Yes)
                {
                    SetBusy(false, L10n.T("已取消更新。", "Update cancelled."));
                    return;
                }
                var progress = Progress();
                var newSlot = await Task.Run(() => updater.ApplyUpdate(info, progress));
                AppendLog(L10n.T("更新完成，新槽：", "Update complete, new slot: ") + newSlot);
                SetBusy(false, L10n.T("已更新到槽 ", "Updated to slot ") + newSlot + L10n.T("，重启 PowerPoint 生效。", ", restart PowerPoint to activate."));
                RefreshEnvironment();
            }
            catch (Exception ex)
            {
                AppendLog(L10n.T("更新失败：", "Update failed: ") + ex.Message);
                SetBusy(false, L10n.T("更新失败：", "Update failed: ") + ex.Message);
            }
        }

        private void BtnRollback_Click(object sender, EventArgs e)
        {
            if (_busy) return;
            _installDir = _txtInstallDir.Text.Trim();
            SetBusy(true, L10n.T("正在回滚...", "Rolling back..."));
            try
            {
                var engine = new InstallEngine(_installDir, _sourceDir);
                var slot = engine.Rollback(Progress());
                foreach (var l in engine.Log) AppendLog(l);
                SetBusy(false, L10n.T("已回滚到槽 ", "Rolled back to slot ") + slot);
            }
            catch (Exception ex)
            {
                SetBusy(false, L10n.T("回滚失败：", "Rollback failed: ") + ex.Message);
            }
            RefreshEnvironment();
        }

        private void UpdateWvButtons()
        {
            if (_btnWvPause == null) return;
            var state = _downloader == null ? DownloadState.Idle : _downloader.State;
            _btnWvPause.Enabled = _wvBusy && state == DownloadState.Downloading;
            _btnWvResume.Enabled = _wvBusy && state == DownloadState.Paused;
            _btnWvCancel.Enabled = _wvBusy && (state == DownloadState.Downloading || state == DownloadState.Paused);
            _btnWvInstall.Enabled = !_wvBusy;
        }

        private void WvProgress(DownloadReport r)
        {
            if (_wvProgress.InvokeRequired)
            {
                _wvProgress.Invoke(new Action(() => WvProgress(r)));
                return;
            }
            _wvProgress.Value = Math.Max(0, Math.Min(100, r.Percent));
            _lblWvSpeed.Text = string.IsNullOrEmpty(r.Phase)
                ? r.Percent + "%  " + ManagedDownloader.FormatSize(r.BytesReceived) + " / " + ManagedDownloader.FormatSize(r.TotalBytes) + "  " + ManagedDownloader.FormatSpeed(r.SpeedBytesPerSecond)
                : r.Phase + (r.BytesReceived > 0 ? "  " + ManagedDownloader.FormatSize(r.BytesReceived) + "  " + ManagedDownloader.FormatSpeed(r.SpeedBytesPerSecond) : "");
            if (!string.IsNullOrEmpty(r.Phase)) AppendLog(r.Phase);
            UpdateWvButtons();
        }

        private async void BtnWvInstall_Click(object sender, EventArgs e)
        {
            if (_wvBusy) return;
            _installDir = _txtInstallDir.Text.Trim();
            var mode = _cmbWvMode.SelectedIndex == 1 ? "portable" : "system";
            var url = _txtWvUrl.Text.Trim();
            if (string.IsNullOrEmpty(url))
            {
                if (mode == "system") url = DefaultBootstraperUrl;
                else
                {
                    MessageBox.Show(L10n.T("便携模式需要填写固定版本 CAB 的下载地址或选择本地 CAB 文件。",
                                           "Portable mode requires a fixed-version CAB URL or a locally picked CAB file."),
                        L10n.T("缺少下载地址", "Missing download URL"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            var os = RuntimeChecks.GetOsInfo();
            if (os.IsLegacy && mode == "system")
            {
                var ask = MessageBox.Show(L10n.T("检测到旧系统（Win7/8/8.1）：WebView2 最高只支持 109，Evergreen 自动更新会升到不兼容版本。建议改用“便携内置”固定版。是否仍要继续系统安装？",
                                                  "Legacy OS detected (Win7/8/8.1): WebView2 is supported only up to 109; Evergreen auto-update will break. Portable fixed version is recommended. Continue with system install anyway?"),
                    L10n.T("兼容性提示", "Compatibility warning"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (ask != DialogResult.Yes) return;
            }

            _wvBusy = true;
            UpdateWvButtons();
            _txtLog.Clear();
            _wvProgress.Value = 0;
            _downloader = new ManagedDownloader();
            try
            {
                var engine = new InstallEngine(_installDir, _sourceDir);
                string err = null;
                // 用局部函数包装 out 参数，避免 lambda 捕获未赋值局部变量的编译错误
                Func<bool> run = () => engine.InstallWebView2(mode, url, null, Progress(), WvProgress, () => _downloader, out err);
                var ok = await Task.Run(run);
                foreach (var l in engine.Log) AppendLog(l);
                _lblStatus.Text = ok
                    ? L10n.T("WebView2 安装完成。", "WebView2 installed.")
                    : L10n.T("WebView2 安装失败：", "WebView2 install failed: ") + err;
            }
            catch (Exception ex)
            {
                _lblStatus.Text = L10n.T("WebView2 安装异常：", "WebView2 install error: ") + ex.Message;
            }
            finally
            {
                _wvBusy = false;
                UpdateWvButtons();
                RefreshEnvironment();
            }
        }

        private void UpdatePortButtons()
        {
            if (_btnPortCheck == null) return;
            var enabled = !_busy && !_portBusy;
            _btnPortCheck.Enabled = enabled;
            _btnPortDownload.Enabled = enabled;
            _btnPortFolder.Enabled = true;
            _btnPortReleases.Enabled = true;
        }

        private static void OpenPath(string path)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(path)) return;
                if (File.Exists(path) || Directory.Exists(path))
                    Process.Start("explorer.exe", "\"" + path + "\"");
                else
                    Process.Start(path);
            }
            catch (Exception ex)
            {
                try { MessageBox.Show(ex.Message, "Open", MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
            }
        }

        private void PortProgress(DownloadReport r)
        {
            if (_portProgress.InvokeRequired)
            {
                _portProgress.Invoke(new Action(() => PortProgress(r)));
                return;
            }
            _portProgress.Value = Math.Max(0, Math.Min(100, r.Percent));
            _lblPortSpeed.Text = string.IsNullOrEmpty(r.Phase)
                ? r.Percent + "%  " + ManagedDownloader.FormatSize(r.BytesReceived) + " / " + ManagedDownloader.FormatSize(r.TotalBytes) + "  " + ManagedDownloader.FormatSpeed(r.SpeedBytesPerSecond)
                : r.Phase;
        }

        private async void BtnPortCheck_Click(object sender, EventArgs e)
        {
            if (_busy || _portBusy) return;
            _portBusy = true;
            UpdatePortButtons();
            _txtLog.Clear();
            _lblStatus.Text = L10n.T("正在检查 GitHub 上的便携版版本...", "Checking GitHub for a newer portable build...");
            try
            {
                var remote = await Task.Run(() => PortableUpdater.FetchVersion());
                if (string.IsNullOrEmpty(remote))
                {
                    AppendLog(L10n.T("无法读取 GitHub 上的 version.md（离线或网络错误）。", "Could not read version.md from GitHub (offline or network error)."));
                    _lblStatus.Text = L10n.T("版本检查失败。", "Version check failed.");
                    return;
                }
                var notes = await Task.Run(() => PortableUpdater.FetchReleaseNotes());
                _portVersion = remote;
                var url = PortableUpdater.BuildDownloadUrl(remote);
                _txtPortUrl.Text = url;
                var local = PortableUpdater.CurrentVersion(_installDir);
                var cmp = PortableUpdater.CompareVersion(remote, local);
                _lblPortInfo.Text = L10n.T("本机版本：", "Local version: ") + local +
                                    "    " + L10n.T("GitHub 版本：", "GitHub version: ") + remote;
                AppendLog(L10n.T("GitHub 最新版本：", "Latest version on GitHub: ") + remote);
                if (!string.IsNullOrEmpty(notes)) AppendLog(L10n.T("更新说明：", "Notes: ") + notes);
                if (cmp > 0)
                {
                    var ask = MessageBox.Show(
                        L10n.T("发现便携版新版本 ", "New portable version ") + remote +
                        L10n.T("，是否下载 ZIP 压缩包？\n\n", ", download the ZIP package?\n\n") + (notes ?? ""),
                        L10n.T("便携版更新", "Portable update"), MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                    if (ask == DialogResult.Yes) await DownloadPortable(url, remote);
                    else _lblStatus.Text = L10n.T("已跳过下载。", "Download skipped.");
                }
                else
                {
                    _lblStatus.Text = L10n.T("便携版已是最新版本：", "Portable build is up to date: ") + local;
                }
            }
            catch (Exception ex)
            {
                AppendLog(L10n.T("版本检查异常：", "Version check error: ") + ex.Message);
                _lblStatus.Text = L10n.T("版本检查异常：", "Version check error: ") + ex.Message;
            }
            finally
            {
                _portBusy = false;
                UpdatePortButtons();
            }
        }

        private async void BtnPortDownload_Click(object sender, EventArgs e)
        {
            if (_busy || _portBusy) return;
            var url = _txtPortUrl.Text.Trim();
            if (string.IsNullOrWhiteSpace(url))
            {
                MessageBox.Show(L10n.T("请填写 GitHub Releases 的 ZIP 下载地址。", "Enter the GitHub Releases ZIP URL."),
                    L10n.T("缺少下载地址", "Missing download URL"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var version = string.IsNullOrEmpty(_portVersion) ? PortableUpdater.CurrentVersion(_installDir) : _portVersion;
            _portBusy = true;
            UpdatePortButtons();
            try { await DownloadPortable(url, version); }
            finally
            {
                _portBusy = false;
                UpdatePortButtons();
            }
        }

        private async Task DownloadPortable(string url, string version)
        {
            _portProgress.Value = 0;
            _lblPortSpeed.Text = "";
            _lblStatus.Text = L10n.T("正在下载便携版 ZIP...", "Downloading portable ZIP...");
            Action<DownloadReport> callback = r =>
            {
                try { BeginInvoke(new Action(() => PortProgress(r))); } catch { }
            };
            string error = null;
            var ok = await Task.Run(() => PortableUpdater.Download(url, version, callback, out error));
            if (ok)
            {
                var path = PortableUpdater.ZipPath(version);
                AppendLog(L10n.T("便携版压缩包已下载到：", "Portable ZIP saved to: ") + path);
                _lblStatus.Text = L10n.T("下载完成：", "Download complete: ") + path;
                if (MessageBox.Show(L10n.T("压缩包已下载完成，是否打开所在文件夹？", "ZIP downloaded. Open its folder?"),
                        L10n.T("下载完成", "Download complete"), MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    OpenPath(PortableUpdater.DownloadDirectory());
            }
            else
            {
                AppendLog(L10n.T("便携版下载失败：", "Portable download failed: ") + error);
                _lblStatus.Text = L10n.T("便携版下载失败：", "Portable download failed: ") + error;
            }
        }

        /// <summary>处理命令行静默参数，供系统"卸载"入口或脚本调用。</summary>
        private void HandleSilentArgs()
        {
            if (_args.Length == 0) return;
            var mode = _args[0].ToLowerInvariant();
            string err;
            switch (mode)
            {
                case "/install":
                {
                    var e2 = new InstallEngine(_installDir, _sourceDir);
                    e2.Install(Progress(), out err);
                    foreach (var l in e2.Log) AppendLog(l);
                    break;
                }
                case "/uninstall":
                {
                    var e2 = new InstallEngine(_installDir, _sourceDir);
                    e2.Uninstall(false, Progress(), out err);
                    break;
                }
                case "/repair":
                {
                    var e2 = new InstallEngine(_installDir, _sourceDir);
                    e2.Repair(Progress(), out err);
                    break;
                }
                case "/rollback":
                {
                    var e2 = new InstallEngine(_installDir, _sourceDir);
                    e2.Rollback(Progress());
                    break;
                }
            }
        }
    }
}
