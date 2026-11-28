using System;
using System.Collections.Generic;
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
        private TextBox _txtInstallDir, _txtLog;
        private Button _btnBrowse, _btnInstall, _btnRepair, _btnUninstall, _btnUpdate, _btnRollback, _btnLang, _btnCheck;
        private CheckBox _chkRemoveFiles;
        private ComboBox _cmbLang;
        private ProgressBar _progress;

        public MainForm(string sourceDir, string installDir, string[] args)
        {
            _sourceDir = sourceDir;
            _installDir = installDir;
            _args = args ?? new string[0];
            InitializeComponent();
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
            this.ClientSize = new Size(760, 620);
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

            _txtLog = new TextBox { Left = 20, Top = 375, Width = 720, Height = 200, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, BackColor = Color.White, Font = new Font("Consolas", 9F) };
            this.Controls.Add(_txtLog);

            _lblStatus = new Label { Left = 20, Top = 585, Width = 720, Height = 24, ForeColor = Color.FromArgb(50, 120, 60) };
            this.Controls.Add(_lblStatus);
        }

        private Button MakeButton(int left, int top, string text, int width)
        {
            var b = new Button { Left = left, Top = top, Width = width, Height = 32, Text = text };
            this.Controls.Add(b);
            return b;
        }

        private void ApplyLanguage()
        {
            _lblTitle.Text = L10n.T("PPT 插件 — 安装管理工具", "PPT Add-in — Setup Manager");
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
            this.Text = L10n.T("PPT 插件安装管理工具（管理员）", "PPT Add-in Setup Manager (Administrator)");
            _lblStatus.Text = L10n.T("就绪。", "Ready.");
        }

        private void RefreshEnvironment()
        {
            var os = RuntimeChecks.GetOsInfo();
            var wv = RuntimeChecks.DetectWebView2();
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
                L10n.T("WebView2：", "WebView2: ") + (wv.Installed ? wv.VersionText : L10n.T("未安装", "missing")) + (compatible ? "" : "  [" + L10n.T("不兼容，需处理", "incompatible, action needed") + "]"),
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
                dlg.Description = L10n.T("选择安装目录（默认 Program Files\\PPTAddin）", "Choose install folder (default Program Files\\PPTAddin)");
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    _txtInstallDir.Text = dlg.SelectedPath;
            }
        }

        private void SetBusy(bool busy, string status)
        {
            _busy = busy;
            foreach (var c in new Control[] { _btnInstall, _btnRepair, _btnUninstall, _btnUpdate, _btnRollback, _btnBrowse, _btnCheck })
                c.Enabled = !busy;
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
