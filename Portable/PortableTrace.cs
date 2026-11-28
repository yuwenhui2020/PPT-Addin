using System;
using System.IO;
using System.Text;

namespace PPTAddinPortable
{
    /// <summary>
    /// 便携版诊断日志。日志路径：%LOCALAPPDATA%\PPT-Addin\portable.log
    /// 日志失败绝不影响放映功能，任何异常都静默忽略。
    /// </summary>
    internal static class PortableTrace
    {
        private static readonly object Lock = new object();

        public static readonly string LogFilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "PPT-Addin", "portable.log");

        public static void WriteLine(string message)
        {
            try
            {
                lock (Lock)
                {
                    string dir = Path.GetDirectoryName(LogFilePath);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    string line = string.Format("{0:yyyy-MM-dd HH:mm:ss} {1}{2}", DateTime.Now, message, Environment.NewLine);
                    File.AppendAllText(LogFilePath, line, Encoding.UTF8);
                }
            }
            catch { }
        }
    }
}
