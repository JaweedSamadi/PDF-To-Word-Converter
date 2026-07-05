using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace PdfToWordConverter.Services
{
    public static class LoggingService
    {
        private static readonly object _lock = new object();
        private static string _path = AppSettingsManager.DefaultLogFilePath;

        public static string CurrentPath
        {
            get { return _path; }
        }

        public static void Configure(string path)
        {
            _path = AppSettingsManager.NormalizeLogPath(path);
            EnsureLogDirectory();
        }

        public static void Info(string msg) { Write("INFO ", msg, null); }
        public static void Warning(string msg) { Write("WARN ", msg, null); }
        public static void Error(string msg, Exception ex = null) { Write("ERROR", msg, ex); }

        private static void Write(string level, string msg, Exception ex)
        {
            try
            {
                EnsureLogDirectory();
                var sb = new StringBuilder();
                sb.AppendFormat("[{0:yyyy-MM-dd HH:mm:ss}] [{1}] {2}{3}",
                    DateTime.Now, level, msg ?? "", Environment.NewLine);
                if (ex != null)
                {
                    sb.AppendLine("  " + ex.GetType().Name + ": " + ex.Message);
                    if (!string.IsNullOrWhiteSpace(ex.StackTrace))
                        sb.AppendLine(ex.StackTrace);
                    if (ex.InnerException != null)
                        sb.AppendLine("  Inner: " + ex.InnerException.GetType().Name + ": " + ex.InnerException.Message);
                }

                lock (_lock)
                    File.AppendAllText(_path, sb.ToString(), Encoding.UTF8);
            }
            catch (Exception logEx)
            {
                Debug.WriteLine("Logging failed: " + logEx);
            }
        }

        private static void EnsureLogDirectory()
        {
            string dir = Path.GetDirectoryName(_path);
            if (!string.IsNullOrWhiteSpace(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);
        }
    }
}
