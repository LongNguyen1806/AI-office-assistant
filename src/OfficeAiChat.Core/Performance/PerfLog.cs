using System.Globalization;
using System.Text;

namespace OfficeAiChat.Core.Performance;

/// <summary>
/// One "[perf]" line per automatic Office operation (DOC/large-document-performance-process.md, section 6): the time
/// it took and the size of the document — counts only, never document content. Lines over the operation's budget are
/// marked WARN so a slow report can be traced to the operation and the document size without guessing.
/// </summary>
public static class PerfLog
{
    /// <summary>Where lines go; the add-in points it at its daily diagnostics log. Null = not recorded.</summary>
    public static Action<string>? Sink { get; set; }

    /// <summary>Last lines, newest last (for tests and the performance harness).</summary>
    public static IReadOnlyList<string> Recent
    {
        get
        {
            lock (RecentGate)
            {
                return [.. RecentLines];
            }
        }
    }

    private static readonly object RecentGate = new();
    private static readonly Queue<string> RecentLines = new();

    public static void Record(
        string operation,
        string app,
        long elapsedMs,
        int budgetMs,
        bool budgetHit = false,
        IReadOnlyDictionary<string, long>? counts = null)
    {
        var sb = new StringBuilder();
        sb.Append(elapsedMs > budgetMs ? "[perf] WARN " : "[perf] ");
        sb.Append("op=").Append(operation)
          .Append(" app=").Append(app)
          .Append(" ms=").Append(elapsedMs.ToString(CultureInfo.InvariantCulture))
          .Append(" budgetMs=").Append(budgetMs.ToString(CultureInfo.InvariantCulture))
          .Append(" budgetHit=").Append(budgetHit ? "true" : "false");
        if (counts is not null)
        {
            foreach (var (key, value) in counts)
            {
                sb.Append(' ').Append(key).Append('=').Append(value.ToString(CultureInfo.InvariantCulture));
            }
        }

        var line = sb.ToString();
        lock (RecentGate)
        {
            RecentLines.Enqueue(line);
            while (RecentLines.Count > 200)
            {
                RecentLines.Dequeue();
            }
        }

        try
        {
            Sink?.Invoke(line);
        }
        catch
        {
            // Logging never breaks the operation it measures.
        }
    }
}
