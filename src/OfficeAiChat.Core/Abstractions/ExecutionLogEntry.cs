using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Abstractions;

/// <summary>Severity / lifecycle states for a structured AI execution log entry.</summary>
public static class ExecutionLogLevel
{
    public const string Info = "info";
    public const string Running = "running";
    public const string Success = "success";
    public const string Warn = "warn";
    public const string Error = "error";
}

/// <summary>Logical source category for an execution log entry.</summary>
public static class ExecutionLogCategory
{
    public const string Turn = "turn";
    public const string Mcp = "mcp";
    public const string Agent = "agent";
    public const string Script = "script";
    public const string System = "system";
}

/// <summary>
/// Structured activity event streamed from the backend to the WebView2 Activity Log drawer
/// so testers can observe AI tool execution in real time and copy full diagnostics when debugging.
/// </summary>
public sealed record ExecutionLogEntry(
    string Id,
    string TimestampUtc,
    string Level,
    string Category,
    string ToolName,
    string Summary,
    long? DurationMs = null,
    string? InputDetail = null,
    string? OutputDetail = null);

/// <summary>
/// Bounds detail payload sizes and strips embedded base64 images so logging never bloats WebView memory or IPC messages.
/// </summary>
public static partial class ExecutionLogSanitizer
{
    public const int MaxInputChars = 2000;
    public const int MaxOutputChars = 2500;

    /// <summary>Input of a step that failed (a script whose error names a line): kept whole so the line can be found.</summary>
    public const int MaxFailedInputChars = 60000;

    [GeneratedRegex(@"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=]+", RegexOptions.IgnoreCase)]
    private static partial Regex DataImageBase64Regex();

    [GeneratedRegex(@"""base64Data""\s*:\s*""[A-Za-z0-9+/=]{120,}""", RegexOptions.IgnoreCase)]
    private static partial Regex JsonBase64FieldRegex();

    public static string NowUtc() => DateTimeOffset.UtcNow.ToString("O");

    public static string NextStepId(string prefix)
    {
        var safePrefix = string.IsNullOrWhiteSpace(prefix) ? "step" : prefix.Trim();
        return $"{safePrefix}_{Guid.NewGuid().ToString("N")[..10]}";
    }

    public static string? SanitizeDetail(string? text, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        var cleaned = DataImageBase64Regex().Replace(text, "[base64-image-omitted]");
        cleaned = JsonBase64FieldRegex().Replace(cleaned, "\"base64Data\":\"[omitted]\"");
        cleaned = cleaned.Trim();
        if (cleaned.Length == 0)
        {
            return null;
        }

        var limit = Math.Max(64, maxChars);
        return cleaned.Length <= limit
            ? cleaned
            : cleaned[..limit] + "\n… (đã cắt bớt)";
    }
}
