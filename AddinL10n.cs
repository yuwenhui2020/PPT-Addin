using System;
using System.Globalization;
using Microsoft.Win32;

namespace PowerPointAddIn
{
    /// <summary>
    /// 插件本体双语支持。与安装管理工具共用注册表偏好键 HKCU\Software\PPTAddin\Language，
    /// 因此用户在安装管理工具里切换语言后，插件界面语言会保持一致；未设置时跟随系统界面语言。
    /// </summary>
    internal static class AddinL10n
    {
        private const string PrefKey = @"Software\PPTAddin";
        private const string PrefName = "Language";
        private static readonly bool IsChineseLang;

        static AddinL10n()
        {
            var lang = LoadPreference();
            if (string.IsNullOrEmpty(lang))
            {
                try
                {
                    var name = CultureInfo.CurrentUICulture != null ? CultureInfo.CurrentUICulture.Name : string.Empty;
                    lang = name.StartsWith("zh", StringComparison.OrdinalIgnoreCase) ? "zh" : "en";
                }
                catch { lang = "en"; }
            }
            IsChineseLang = lang == "zh";
        }

        private static string LoadPreference()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(PrefKey))
                {
                    var v = key != null ? key.GetValue(PrefName) as string : null;
                    return v == "zh" || v == "en" ? v : null;
                }
            }
            catch { return null; }
        }

        public static bool IsChinese { get { return IsChineseLang; } }

        public static string T(string zh, string en)
        {
            return IsChineseLang ? zh : en;
        }
    }
}
