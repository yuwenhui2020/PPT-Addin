using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版诊断日志。日志路径：%LOCALAPPDATA%\PPT-Addin\portable.log
    /// 日志失败绝不影响放映功能，任何异常都静默忽略。
    /// 写入时自动脱敏访问码，并做大小轮转，避免日志文件无限膨胀或泄露凭据。
    /// </summary>
    internal static class PortableTrace
    {
        private static readonly object Lock = new object();
        private const long MaxLogBytes = 5L * 1024 * 1024; // 5MB 后归档
        private static readonly Regex CodePattern = new Regex(@"([?&]code=)[^&\s""')]+", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static readonly string LogFilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "PPT-Addin", "portable.log");

        private static string Mask(string message)
        {
            if (string.IsNullOrEmpty(message)) return message;
            try { return CodePattern.Replace(message, "$1***"); }
            catch { return message; }
        }

        private static void RotateIfNeeded()
        {
            try
            {
                if (File.Exists(LogFilePath) && new FileInfo(LogFilePath).Length > MaxLogBytes)
                {
                    var backup = LogFilePath + ".old";
                    if (File.Exists(backup)) File.Delete(backup);
                    File.Move(LogFilePath, backup);
                }
            }
            catch { }
        }

        public static void WriteLine(string message)
        {
            try
            {
                lock (Lock)
                {
                    RotateIfNeeded();
                    string dir = Path.GetDirectoryName(LogFilePath);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    string line = string.Format("{0:yyyy-MM-dd HH:mm:ss} {1}{2}", DateTime.Now, Mask(message), Environment.NewLine);
                    File.AppendAllText(LogFilePath, line, Encoding.UTF8);
                }
            }
            catch { }
        }
    }
}
