using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace ExcelImagePreview.Diagnostics;

internal sealed class LocalDiagnosticLog : IDiagnosticLog
{
    private const long MaxLogBytes = 512 * 1024;
    private readonly object _sync = new object();
    private readonly string _logPath;

    internal LocalDiagnosticLog(string? logPath = null)
    {
        _logPath = logPath ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ExcelImagePreview",
            "diagnostics.log");
    }

    public void Info(string message) => WriteLine("INFO", message, null);

    public void Error(string message, Exception? exception = null) => WriteLine("ERROR", message, exception);

    private void WriteLine(string level, string message, Exception? exception)
    {
        try
        {
            lock (_sync)
            {
                var directory = Path.GetDirectoryName(_logPath);
                if (!string.IsNullOrEmpty(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                if (File.Exists(_logPath) && new FileInfo(_logPath).Length > MaxLogBytes)
                {
                    File.WriteAllText(_logPath, string.Empty, Encoding.UTF8);
                }

                var timestamp = DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz", CultureInfo.InvariantCulture);
                var line = exception is null
                    ? $"[{timestamp}] [{level}] {message}"
                    : $"[{timestamp}] [{level}] {message} | {exception.GetType().Name}: {exception.Message}";

                File.AppendAllText(_logPath, line + Environment.NewLine, Encoding.UTF8);
            }
        }
        catch
        {
            // Logging must never disrupt Excel or preview rendering.
        }
    }
}
