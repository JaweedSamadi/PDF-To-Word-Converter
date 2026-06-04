using System;
using System.IO;
using System.Text;

namespace PdfToWordConverter.Services
{
    public static class LoggingService
    {
        private static readonly object _lock = new object();
        private static string _path = "log.txt";

        public static void Configure(string path)
        {
            if (!string.IsNullOrWhiteSpace(path)) _path = path;
        }

        public static void Info(string msg)    => Write("INFO ", msg, null);
        public static void Warning(string msg) => Write("WARN ", msg, null);
        public static void Error(string msg, Exception ex = null) => Write("ERROR", msg, ex);

        private static void Write(string level, string msg, Exception ex)
        {
            try
            {
                var sb = new StringBuilder();
                sb.AppendFormat("[{0:yyyy-MM-dd HH:mm:ss}] [{1}] {2}\n",
                    DateTime.Now, level, msg);
                if (ex != null)
                {
                    sb.AppendLine("  " + ex.GetType().Name + ": " + ex.Message);
                    if (ex.StackTrace != null)
                        sb.AppendLine(ex.StackTrace);
                    if (ex.InnerException != null)
                        sb.AppendLine("  Inner: " + ex.InnerException.Message);
                }
                lock (_lock) File.AppendAllText(_path, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }
    }
}
