using System;
using System.Globalization;
using Microsoft.Win32;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版双语层：与 VSTO 插件、SetupManager 共用 HKCU\Software\PPTAddin\Language。
    /// 未显式设置时跟随系统 UI 语言。
    /// </summary>
    internal static class AppL10n
    {
        private const string PrefKey = @"Software\PPTAddin";
        private const string PrefName = "Language";
        private static readonly bool IsChinese;

        static AppL10n()
        {
            string lang = LoadPreference();
            if (string.IsNullOrEmpty(lang))
            {
                try
                {
                    string name = CultureInfo.CurrentUICulture != null ? CultureInfo.CurrentUICulture.Name : string.Empty;
                    lang = name.StartsWith("zh", StringComparison.OrdinalIgnoreCase) ? "zh" : "en";
                }
                catch { lang = "en"; }
            }
            IsChinese = string.Equals(lang, "zh", StringComparison.OrdinalIgnoreCase);
        }

        private static string LoadPreference()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(PrefKey))
                {
                    string v = key == null ? null : key.GetValue(PrefName) as string;
                    return v == "zh" || v == "en" ? v : null;
                }
            }
            catch { return null; }
        }

        public static string T(string zh, string en) { return IsChinese ? zh : en; }

        public static string T(string formatZh, string formatEn, params object[] args)
        {
            try { return string.Format(T(formatZh, formatEn), args); }
            catch { return T(formatZh, formatEn); }
        }

        public static void SetLanguage(string lang)
        {
            if (lang != "zh" && lang != "en") return;
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(PrefKey))
                    key.SetValue(PrefName, lang, RegistryValueKind.String);
            }
            catch { }
        }

        public static string CurrentLanguage { get { return IsChinese ? "zh" : "en"; } }
    }
}
