using System;
using System.IO;

namespace UnifiedCalendarWidget.Services
{
    /// <summary>
    /// Logger simples em arquivo local (%LocalAppData%\UnifiedCalendarWidget\widget.log)
    /// para diagnosticar o provedor COM em segundo plano sem armazenar segredos ou tokens.
    /// </summary>
    internal static class WidgetDiagnostics
    {
        private static readonly object LogLock = new();
        private const long MaxLogBytes = 200 * 1024;

        public static string LogFilePath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "UnifiedCalendarWidget",
            "widget.log");

        public static void Log(string category, string message)
        {
            string line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [{category}] {message}";
            System.Diagnostics.Debug.WriteLine(line);

            try
            {
                string path = LogFilePath;
                string? dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                lock (LogLock)
                {
                    if (File.Exists(path) && new FileInfo(path).Length > MaxLogBytes)
                    {
                        File.WriteAllText(path, string.Empty);
                    }

                    File.AppendAllText(path, line + Environment.NewLine);
                }
            }
            catch
            {
                // Nunca falha o provedor COM por erro de log
            }
        }
    }
}
