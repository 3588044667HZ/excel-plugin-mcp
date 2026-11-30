using System;
using System.IO;

namespace ExcelMcpServer.Logging
{
    /// <summary>
    /// File logger writing to %APPDATA%\ExcelMcpServer\Logs\excelmcp.log.
    /// Rotates to .bak when the file exceeds 5 MB. All writes are serialized.
    /// </summary>
    public sealed class FileMcpLogger : IMcpLogger
    {
        private const long MaxLogFileBytes = 5L * 1024 * 1024;

        private readonly object _sync = new object();
        private readonly string _filePath;

        public FileMcpLogger() : this(null)
        {
        }

        public FileMcpLogger(string logDirectory)
        {
            if (string.IsNullOrWhiteSpace(logDirectory))
            {
                logDirectory = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "ExcelMcpServer", "Logs");
            }

            Directory.CreateDirectory(logDirectory);
            _filePath = Path.Combine(logDirectory, "excelmcp.log");
        }

        public string FilePath => _filePath;

        public void Debug(string message) => Write("DEBUG", message, null);

        public void Info(string message) => Write("INFO", message, null);

        public void Warn(string message) => Write("WARN", message, null);

        public void Error(string message, Exception exception = null) => Write("ERROR", message, exception);

        private void Write(string level, string message, Exception exception)
        {
            lock (_sync)
            {
                try
                {
                    RotateIfNeeded();
                    var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {message}";
                    if (exception != null)
                    {
                        line += Environment.NewLine + exception;
                    }

                    File.AppendAllText(_filePath, line + Environment.NewLine);
                }
                catch
                {
                    // Logging must never break the add-in.
                }
            }
        }

        private void RotateIfNeeded()
        {
            var fi = new FileInfo(_filePath);
            if (fi.Exists && fi.Length > MaxLogFileBytes)
            {
                var backup = _filePath + ".bak";
                try
                {
                    if (File.Exists(backup))
                    {
                        File.Delete(backup);
                    }

                    File.Move(_filePath, backup);
                }
                catch
                {
                    // Keep writing to the original file if rotation fails.
                }
            }
        }
    }
}
