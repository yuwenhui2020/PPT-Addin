using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Mso = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版的二维码与特殊符号工具：与 VSTO 插件的两个任务窗格功能等价。
    /// 便携版没有 Office 任务窗格宿主，因此用普通工具窗口承载同一批 UserControl。
    /// </summary>
    public partial class MainForm
    {
        private Form _qrToolWindow;
        private Form _symbolToolWindow;
        private Form _donateWindow;

        private void AddToolMenuItems(ContextMenuStrip menu)
        {
            menu.Items.Add(AppL10n.T("二维码生成器", "QR Code Generator"), null,
                (s, e) => ToggleQRCodePanel());
            menu.Items.Add(AppL10n.T("特殊符号", "Symbols"), null,
                (s, e) => ToggleSymbolPanel());
            menu.Items.Add(AppL10n.T("打赏作者", "Donate Author"), null,
                (s, e) => OpenDonateForm());
        }

        /// <summary>托盘菜单入口：复用同一个打赏窗口，重复点击时只前置，不叠加多个窗口。</summary>
        private void OpenDonateForm()
        {
            try
            {
                if (_donateWindow == null || _donateWindow.IsDisposed)
                    _donateWindow = new DonateForm();
                if (_donateWindow.Visible) _donateWindow.BringToFront();
                else _donateWindow.Show();
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 打开打赏窗口失败: " + ex.Message); }
        }

        internal void ToggleQRCodePanel()
        {
            try
            {
                if (_qrToolWindow == null || _qrToolWindow.IsDisposed)
                {
                    var panel = new QRCodePanel();
                    panel.AddQRCodeRequested += AddQRCodeToSlide;
                    _qrToolWindow = new Form
                    {
                        Text = AppL10n.T("二维码生成器", "QR Code Generator"),
                        Size = new Size(360, 460),
                        StartPosition = FormStartPosition.CenterScreen,
                        ShowInTaskbar = false,
                        MinimumSize = new Size(360, 460)
                    };
                    _qrToolWindow.Controls.Add(panel);
                    panel.Dock = DockStyle.Fill;
                }
                if (_qrToolWindow.Visible) _qrToolWindow.Hide();
                else { _qrToolWindow.Show(); _qrToolWindow.BringToFront(); }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 二维码面板失败: " + ex.Message); }
        }

        internal void ToggleSymbolPanel()
        {
            try
            {
                if (_symbolToolWindow == null || _symbolToolWindow.IsDisposed)
                {
                    var panel = new SymbolPanel();
                    panel.AddSymbolRequested += AddSymbolToSlide;
                    _symbolToolWindow = new Form
                    {
                        Text = AppL10n.T("特殊符号", "Symbols"),
                        Size = new Size(340, 460),
                        StartPosition = FormStartPosition.CenterScreen,
                        ShowInTaskbar = false,
                        MinimumSize = new Size(340, 460)
                    };
                    _symbolToolWindow.Controls.Add(panel);
                    panel.Dock = DockStyle.Fill;
                }
                if (_symbolToolWindow.Visible) _symbolToolWindow.Hide();
                else
                {
                    panelRefresh();
                    _symbolToolWindow.Show();
                    _symbolToolWindow.BringToFront();
                }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 符号面板失败: " + ex.Message); }
        }

        private void panelRefresh()
        {
            foreach (Control control in _symbolToolWindow.Controls)
            {
                var panel = control as SymbolPanel;
                if (panel != null) panel.RefreshSymbols();
            }
        }

        private void AddQRCodeToSlide(Bitmap image)
        {
            try
            {
                var slide = _pptApp != null && _pptApp.ActiveWindow != null
                    ? _pptApp.ActiveWindow.View.Slide : null;
                if (slide == null) return;

                // 唯一文件名 + finally 删除，避免 Path.GetTempFileName 遗留 .tmp 垃圾。
                string temp = Path.Combine(Path.GetTempPath(),
                    "pptaddin_portable_qr_" + Guid.NewGuid().ToString("N") + ".png");
                try
                {
                    image.Save(temp, System.Drawing.Imaging.ImageFormat.Png);
                    slide.Shapes.AddPicture(temp, Mso.MsoTriState.msoFalse,
                        Mso.MsoTriState.msoTrue, 100, 100, image.Width, image.Height);
                }
                finally
                {
                    try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 插入二维码失败: " + ex.Message); }
        }

        private void AddSymbolToSlide(string symbol, Font font)
        {
            try
            {
                var window = _pptApp == null ? null : _pptApp.ActiveWindow;
                if (window == null) return;
                if (window.Selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    var range = window.Selection.TextRange.InsertAfter(symbol);
                    range.Font.Name = font.Name;
                    range.Font.Size = font.Size;
                }
                else
                {
                    var textBox = window.View.Slide.Shapes.AddTextbox(
                        Mso.MsoTextOrientation.msoTextOrientationHorizontal, 100, 100, 50, 50);
                    textBox.TextFrame.TextRange.Text = symbol;
                    textBox.TextFrame.TextRange.Font.Name = font.Name;
                    textBox.TextFrame.TextRange.Font.Size = font.Size;
                    if (window.ViewType == PowerPoint.PpViewType.ppViewNormal)
                        textBox.TextFrame.TextRange.Select();
                }
            }
            catch (Exception ex) { PortableTrace.WriteLine("[便携版] 插入符号失败: " + ex.Message); }
        }

    }
}
