using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Office = Microsoft.Office.Core;


namespace PowerPointAddIn
{
    [ComVisible(true)]
    [Guid("E5A8C8F3-1D4B-4A9F-9E7C-6D3B2A1F0E9D")]
    public class Ribbon1 : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public Ribbon1()
        {
        }
        public void ToggleWebConsole(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.ToggleWebConsole();
        }
        public void TogglePanel(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.ToggleTaskPane();
        }
        public void EditWebViewCode(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.EditSelectedWebViewCode();
        }
        public void AddWebViewCode(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.AddWebViewCode();
        }
        public void ToggleQRCodePanel(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.ToggleQRCodePanel();
        }
        public void ToggleSymbolPanel(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.ToggleSymbolPanel();
        }
        public bool GetVisible(Office.IRibbonControl control)
        {
            return true; // 始终显示
        }

        // ---- 双语 getLabel 回调（由 Ribbon1.xml 的 getLabel 触发） ----
        public string GetTabLabel(Office.IRibbonControl control)
        {
            // 顶栏选项卡名称固定为「ppt网页插件」，不再显示默认的「加载项」。
            return AddinL10n.T("ppt网页插件", "PPT Web Add-in");
        }
        public string GetGroupInsertWebLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("添加网页", "Insert Web");
        }
        public string GetGroupWebControlLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("网页控制", "Web Control");
        }
        public string GetGroupQrcodeLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("二维码", "QR Code");
        }
        public string GetGroupSymbolsLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("特殊符号", "Symbols");
        }
        public string GetPanelButtonLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("面板开关", "Toggle Panel");
        }
        public string GetEditWebViewCodeLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("编辑网页代码", "Edit Web Code");
        }
        public string GetAddWebViewCodeLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("新建HTML占位符", "Insert HTML Placeholder");
        }
        public string GetWebConsoleButtonLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("Web控制台", "Web Console");
        }
        public string GetQrcodeButtonLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("添加二维码", "Add QR Code");
        }
        public string GetSymbolsButtonLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("添加符号", "Add Symbol");
        }
        public string GetGroupDonateLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("打赏作者", "Donate Author");
        }
        public string GetDonateButtonLabel(Office.IRibbonControl control)
        {
            return AddinL10n.T("打赏作者", "Donate Author");
        }

        /// <summary>打开小巧的打赏窗口，显示支付宝 / 微信收款二维码。</summary>
        public void DonateAuthor(Office.IRibbonControl control)
        {
            using (var form = new DonateForm())
                form.ShowDialog();
        }

        #region IRibbonExtensibility 成员

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("PowerPointAddIn.Ribbon1.xml");
        }

        #endregion

        #region 功能区回调
        //在此处创建回叫方法。有关添加回叫方法的详细信息，请访问 https://go.microsoft.com/fwlink/?LinkID=271226

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;
        }

        #endregion

        #region 帮助器

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        #endregion
    }
}
