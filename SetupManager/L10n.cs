using System;
using System.Globalization;
using Microsoft.Win32;

namespace PPTAddinSetup
{
    /// <summary>
    /// 双语支持（中/英）：默认识别系统界面语言，用户偏好写入注册表后可覆盖。
    /// 所有文案都通过成对的 T("中文", "English") 提供，避免漏译。
    /// </summary>
    internal static class L10n
    {
        private const string PrefKey = @"Software\PPTAddin";
        private const string PrefName = "Language";
        private static string _lang;

        static L10n()
        {
            _lang = LoadPreference();
            if (string.IsNullOrEmpty(_lang))
                _lang = DetectSystemLanguage();
        }

        private static string DetectSystemLanguage()
        {
            try
            {
                var ui = CultureInfo.CurrentUICulture != null ? CultureInfo.CurrentUICulture.Name : string.Empty;
                if (ui.StartsWith("zh", StringComparison.OrdinalIgnoreCase)) return "zh";
                if (ui.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return "en";
                var inst = CultureInfo.InstalledUICulture != null ? CultureInfo.InstalledUICulture.Name : string.Empty;
                return inst.StartsWith("zh", StringComparison.OrdinalIgnoreCase) ? "zh" : "en";
            }
            catch
            {
                return "en";
            }
        }

        private static string LoadPreference()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(PrefKey))
                {
                    var value = key != null ? key.GetValue(PrefName) as string : null;
                    if (value == "zh" || value == "en") return value;
                }
            }
            catch
            {
                // 注册表不可读时按系统语言处理
            }
            return null;
        }

        public static string Language
        {
            get { return _lang; }
            set
            {
                if (value != "zh" && value != "en") return;
                _lang = value;
                try
                {
                    using (var key = Registry.CurrentUser.CreateSubKey(PrefKey))
                    {
                        if (key != null) key.SetValue(PrefName, value, RegistryValueKind.String);
                    }
                }
                catch
                {
                    // 写偏好失败不影响本次会话
                }
            }
        }

        public static bool IsChinese { get { return _lang == "zh"; } }

        /// <summary>按当前语言在中文与英文之间选择。</summary>
        public static string T(string zh, string en)
        {
            return IsChinese ? zh : en;
        }

        /// <summary>带格式化参数的双语文本，等价于 string.Format(T(zh,en), args)。</summary>
        public static string T(string zh, string en, params object[] args)
        {
            var format = IsChinese ? zh : en;
            try { return args != null && args.Length > 0 ? string.Format(format, args) : format; }
            catch { return format; }
        }
    }
}
