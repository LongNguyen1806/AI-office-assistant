using System.Globalization;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// One usage limit as agy reports it (`agy -p "/quota"`): the model group, which window ("Weekly", "Five Hour"),
/// the percentage still available, and when it resets. agy prints 1970-01-01 for a window that has not started (no
/// use yet), which is reported as no reset time.
/// </summary>
public sealed record AgyQuotaLimit(string Group, string Window, int? PercentRemaining, DateTimeOffset? ResetsAt);

/// <summary>The account's limits and AI credits (`agy -p "/credits"`), as last fetched.</summary>
public sealed record AgyQuotaReport(
    IReadOnlyList<AgyQuotaLimit> Limits,
    string? Credits,
    string? UpgradeUrl,
    DateTimeOffset FetchedAt);

public static class AgyQuotaParser
{
    /// <summary>
    /// Parses the tab-separated records of `/quota` (or `/usage`, same output): "group \t label \t 41% \t ISO time".
    /// Lines that do not have that shape are ignored, so a changed or extended output never throws.
    /// </summary>
    public static IReadOnlyList<AgyQuotaLimit> ParseLimits(string? output)
    {
        var limits = new List<AgyQuotaLimit>();
        foreach (var line in (output ?? string.Empty).Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            var cells = line.Split('\t');
            if (cells.Length < 3)
            {
                continue;
            }

            var group = cells[0].Trim();
            var window = cells[1].Trim();
            var percentText = cells[2].Trim().TrimEnd('%').Trim();
            if (group.Length == 0 || window.Length == 0 ||
                !double.TryParse(percentText, NumberStyles.Float, CultureInfo.InvariantCulture, out var percent))
            {
                continue;
            }

            DateTimeOffset? resets = null;
            if (cells.Length > 3 &&
                DateTimeOffset.TryParse(cells[3].Trim(), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var at) &&
                at.Year > 1970)
            {
                resets = at;
            }

            limits.Add(new AgyQuotaLimit(group, ShortWindow(window), (int)Math.Round(Math.Clamp(percent, 0, 100)), resets));
        }

        return limits;
    }

    /// <summary>Parses `/credits`: "Remaining credits \t 0" and "Upgrade \t https://…".</summary>
    public static (string? Credits, string? UpgradeUrl) ParseCredits(string? output)
    {
        string? credits = null, upgrade = null;
        foreach (var line in (output ?? string.Empty).Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            var cells = line.Split('\t');
            if (cells.Length < 2)
            {
                continue;
            }

            var key = cells[0].Trim();
            var value = cells[1].Trim();
            if (key.Contains("credit", StringComparison.OrdinalIgnoreCase))
            {
                credits = value;
            }
            else if (key.Contains("upgrade", StringComparison.OrdinalIgnoreCase) &&
                     value.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                upgrade = value;
            }
        }

        return (credits, upgrade);
    }

    /// <summary>"Weekly Limit Remaining" → "weekly", "Five Hour Limit Remaining" → "5h"; anything else kept as is.</summary>
    private static string ShortWindow(string label)
    {
        if (label.Contains("week", StringComparison.OrdinalIgnoreCase)) return "weekly";
        if (label.Contains("five hour", StringComparison.OrdinalIgnoreCase) || label.Contains("5 hour", StringComparison.OrdinalIgnoreCase)) return "5h";
        if (label.Contains("day", StringComparison.OrdinalIgnoreCase)) return "daily";
        return label;
    }
}
