using System.IO;

namespace OfficeAiChat.AddIn.Services;

/// <summary>
/// Writes daily technical error logs under %LOCALAPPDATA%\OfficeAiChat\logs\ and prunes logs older than 7 days.
/// </summary>
internal static class DiagnosticsLogger
{
    private static readonly string LogDirectory = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "OfficeAiChat",
        "logs");

    private static readonly object LogGate = new();
    private static bool _prunedThisSession;

    public static void LogError(string context, Exception ex) =>
        Write($"{context}: {ex.GetType().Name} - {ex.Message}");

    /// <summary>A plain diagnostic line (no exception), e.g. what an agy command printed.</summary>
    public static void LogInfo(string message) => Write(message);

    private static void Write(string text)
    {
        try
        {
            lock (LogGate)
            {
                Directory.CreateDirectory(LogDirectory);
                PruneOldLogsOnceLocked();

                var logFile = Path.Combine(LogDirectory, $"addin_{DateTime.UtcNow:yyyyMMdd}.log");
                File.AppendAllText(logFile, $"[{DateTime.UtcNow:O}] {text}{Environment.NewLine}");
            }
        }
        catch
        {
            // Ignore logging failures.
        }
    }

    private static void PruneOldLogsOnceLocked()
    {
        if (_prunedThisSession)
        {
            return;
        }

        _prunedThisSession = true;
        var cutoff = DateTime.UtcNow.AddDays(-7);
        foreach (var file in Directory.GetFiles(LogDirectory, "addin_*.log"))
        {
            try
            {
                if (File.GetLastWriteTimeUtc(file) < cutoff)
                {
                    File.Delete(file);
                }
            }
            catch
            {
                // Skip locked log file.
            }
        }
    }
}
