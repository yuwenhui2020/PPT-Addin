using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PowerPointAddIn
{
    /// <summary>
    /// VSTO 插件的 WebView2 运行时设置界面。VSTO 运行时 DLL 会被 PowerPoint 临时复制，
    /// 所以不能在程序目录放配置；这里把选择写进注册表，让安装目录下的固定版运行时
    /// （Win7_109 / Win7Plus）也能被稳定引用。
    /// 放映一次后本界面直接显示"用户选择的运行时生效"或"失败已回退系统保底显示"。
    /// </summary>
    internal class WebView2SettingsForm : Form
    {
        private readonly RadioButton _rbSystem = new RadioButton();
        private readonly RadioButton _rbCustom = new RadioButton();
        private readonly TextBox _txtPath = new TextBox();
        private readonly Button _btnBrowse = new Button();
        private readonly Button _btnFind = new Button();
        private readonly Button _btnSave = new Button();
        private readonly Button _btnClose = new Button();
        private readonly Button _btnRefresh = new Button();
        private readonly Label _lblStatus = new Label();
        private readonly Label _lblHint = new Label();

        public WebView2SettingsForm()
        {
            PPTAddinCommon.AppIcon.ApplyTo(this);
            Text = AddinL10n.T("WebView2 设置", "WebView2 Settings");
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(640, 440);
            Font = new Font("微软雅黑", 9F);

            _rbSystem.Left = 20; _rbSystem.Top = 20; _rbSystem.Width = 260; _rbSystem.Height = 22;
            _rbSystem.Text = AddinL10n.T("使用系统 WebView2（Evergreen）", "Use system WebView2 (Evergreen)");
            _rbSystem.Checked = true;
            Controls.Add(_rbSystem);

            _rbCustom.Left = 20; _rbCustom.Top = 48; _rbCustom.Width = 260; _rbCustom.Height = 22;
            _rbCustom.Text = AddinL10n.T("使用用户自定义 WebView2（固定版目录）", "Use custom WebView2 (fixed-version folder)");
            _rbCustom.CheckedChanged += (s, e) => UpdatePathControls();
            Controls.Add(_rbCustom);

            _txtPath.Left = 42; _txtPath.Top = 78; _txtPath.Width = 450; _txtPath.Height = 21;
            Controls.Add(_txtPath);

            _btnBrowse.Left = 500; _btnBrowse.Top = 76; _btnBrowse.Width = 118; _btnBrowse.Height = 25;
            _btnBrowse.Text = AddinL10n.T("浏览目录...", "Browse folder...");
            _btnBrowse.Click += (s, e) =>
            {
                using (var dlg = new FolderBrowserDialog())
                {
                    dlg.Description = AddinL10n.T("选择 WebView2 固定版运行时目录（含 msedgewebview2.exe）",
                        "Pick a fixed-version WebView2 runtime folder (with msedgewebview2.exe)");
                    dlg.ShowNewFolderButton = false;
                    if (!string.IsNullOrEmpty(_txtPath.Text) && Directory.Exists(_txtPath.Text))
                        dlg.SelectedPath = _txtPath.Text;
                    if (dlg.ShowDialog(this) == DialogResult.OK) _txtPath.Text = dlg.SelectedPath;
                }
            };
            Controls.Add(_btnBrowse);

            _btnFind.Left = 42; _btnFind.Top = 108; _btnFind.Width = 576; _btnFind.Height = 26;
            _btnFind.Text = AddinL10n.T("自动查找已部署的固定版运行时（安装目录 / 程序目录 / LocalAppData）",
                "Find deployed fixed runtime (install folder / app folder / LocalAppData)");
            _btnFind.Click += (s, e) => AutoFindRuntime();
            Controls.Add(_btnFind);

            Label statusTitle = new Label
            {
                Left = 20, Top = 148, Width = 600, Height = 20,
                Text = AddinL10n.T("上次放映的 WebView2 状态", "WebView2 status after last slide show"),
                Font = new Font(Font, FontStyle.Bold)
            };
            Controls.Add(statusTitle);

            _lblStatus.Left = 20; _lblStatus.Top = 174; _lblStatus.Width = 600; _lblStatus.Height = 148;
            _lblStatus.BorderStyle = BorderStyle.FixedSingle;
            _lblStatus.BackColor = Color.White;
            _lblStatus.Padding = new Padding(8, 6, 8, 6);
            _lblStatus.AutoEllipsis = true;
            Controls.Add(_lblStatus);

            _lblHint.Left = 20; _lblHint.Top = 332; _lblHint.Width = 600; _lblHint.Height = 42;
            _lblHint.Text = AddinL10n.T(
                "选中自定义目录后，请放映一次返回本界面查看是否生效；若目录不可用时会自动回退系统 WebView2 保底显示。",
                "After selecting a custom folder, run a slide show once and return here: a failed custom runtime automatically falls back to the system WebView2.");
            Controls.Add(_lblHint);

            _btnRefresh.Left = 20; _btnRefresh.Top = 386; _btnRefresh.Width = 140; _btnRefresh.Height = 30;
            _btnRefresh.Text = AddinL10n.T("刷新状态", "Refresh status");
            _btnRefresh.Click += (s, e) => RefreshStatus();
            Controls.Add(_btnRefresh);

            _btnSave.Left = 330; _btnSave.Top = 386; _btnSave.Width = 140; _btnSave.Height = 30;
            _btnSave.Text = AddinL10n.T("保存设置", "Save settings");
            _btnSave.Click += (s, e) => SaveSettings();
            Controls.Add(_btnSave);

            _btnClose.Left = 480; _btnClose.Top = 386; _btnClose.Width = 140; _btnClose.Height = 30;
            _btnClose.Text = AddinL10n.T("关闭", "Close");
            _btnClose.Click += (s, e) => Close();
            Controls.Add(_btnClose);

            LoadSettings();
            RefreshStatus();
        }

        private void UpdatePathControls()
        {
            bool custom = _rbCustom.Checked;
            _txtPath.Enabled = custom;
            _btnBrowse.Enabled = custom;
            _btnFind.Enabled = custom;
        }

        private void LoadSettings()
        {
            bool custom = WebView2RuntimeSettings.UseCustom;
            _rbSystem.Checked = !custom;
            _rbCustom.Checked = custom;
            _txtPath.Text = WebView2RuntimeSettings.CustomPath;
            UpdatePathControls();
        }

        private void AutoFindRuntime()
        {
            var candidates = new System.Collections.Generic.List<string>();
            try { candidates.Add(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "WebView2Runtime")); }
            catch { }
            foreach (string drive in new[] { "D", "C" })
            {
                candidates.Add(Path.Combine(drive + @":\Program Files\PPTAddin", "WebView2Runtime"));
                candidates.Add(Path.Combine(drive + @":\Program Files (x86)\PPTAddin", "WebView2Runtime"));
                candidates.Add(Path.Combine(drive + @":\PPTAddin", "WebView2Runtime"));
            }
            try
            {
                candidates.Add(Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PPTAddin", "WebView2Runtime"));
            }
            catch { }

            foreach (string candidate in candidates)
            {
                string found = WebView2RuntimeSettings.FindRuntimeFolder(candidate);
                if (string.IsNullOrEmpty(found)) continue;
                _txtPath.Text = found;
                _rbCustom.Checked = true;
                MessageBox.Show(this,
                    AddinL10n.T("已找到固定版 WebView2：\n", "Found fixed WebView2 runtime:\n") + found,
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            MessageBox.Show(this,
                AddinL10n.T("未找到已部署的固定版运行时。可先用安装管理工具部署便携 WebView2，或手工浏览目录。",
                    "No deployed fixed runtime found. Deploy the portable WebView2 with the setup manager, or browse manually."),
                Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void SaveSettings()
        {
            bool custom = _rbCustom.Checked;
            string path = WebView2RuntimeSettings.NormalizePath(_txtPath.Text);
            if (custom && string.IsNullOrEmpty(path))
            {
                MessageBox.Show(this,
                    AddinL10n.T("请先选择或输入自定义 WebView2 目录。", "Pick or enter a custom WebView2 folder first."),
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            bool applied = Globals.ThisAddIn.ApplyWebView2Settings(custom, path);
            string message = applied
                ? AddinL10n.T("设置已保存，下一次放映将使用新的 WebView2 选择。",
                              "Settings saved; the next slide show will use the selected WebView2 runtime.")
                : AddinL10n.T("设置已保存，但当前正在放映或存在活动网页窗口；请关闭并重新打开 PowerPoint 后放映一次以生效。",
                              "Settings saved, but a slide show / overlay is active. Restart PowerPoint and run a show to apply.");
            MessageBox.Show(this, message, Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            RefreshStatus();
        }

        public void RefreshStatus()
        {
            try { _lblStatus.Text = WebView2RuntimeSettings.Describe(AddinL10n.IsChinese); }
            catch { }
        }

        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            RefreshStatus();
        }
    }
}
