using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Keeps the saved model usable when agy drops one (e.g. gemini-3.8-flash retired): picks the closest model
/// from the live `agy models` list — same family, then same tier word (flash/pro/opus…), then same vendor,
/// keeping the effort level (-low/-medium/-high) when it can.
/// </summary>
public static class AgyModelPicker
{
    private static readonly string[] Efforts = ["-xhigh", "-high", "-medium", "-low"];
    private static readonly string[] Tiers = ["flash", "pro", "argon", "hydrogen", "orchestrator", "opus", "sonnet", "haiku", "fable", "oss"];

    /// <summary>The model to use: <paramref name="current"/> when agy still lists it, else the closest live one; null when the list is empty.</summary>
    public static string? Resolve(string? current, IReadOnlyList<AgyModelOption> live)
    {
        if (live.Count == 0)
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(current) && live.Any(m => string.Equals(m.Id, current, StringComparison.OrdinalIgnoreCase)))
        {
            return live.First(m => string.Equals(m.Id, current, StringComparison.OrdinalIgnoreCase)).Id;
        }

        var (baseId, effort) = Split(current ?? string.Empty);
        var tier = Tiers.FirstOrDefault(t => baseId.Contains(t, StringComparison.OrdinalIgnoreCase));
        var vendor = baseId.Split('-')[0];

        AgyModelOption? best = null;
        var bestScore = -1;
        foreach (var m in live)
        {
            var (b, e) = Split(m.Id);
            var score = 0;
            if (baseId.Length > 0 && string.Equals(b, baseId, StringComparison.OrdinalIgnoreCase)) score += 100;
            if (vendor.Length > 0 && b.StartsWith(vendor + "-", StringComparison.OrdinalIgnoreCase)) score += 20;
            if (tier is not null && b.Contains(tier, StringComparison.OrdinalIgnoreCase)) score += 40;
            if (effort.Length > 0 && string.Equals(e, effort, StringComparison.OrdinalIgnoreCase)) score += 5;
            if (score > bestScore)
            {
                best = m;
                bestScore = score;
            }
        }

        return best!.Id;
    }

    private static (string Base, string Effort) Split(string id)
    {
        foreach (var e in Efforts)
        {
            if (id.EndsWith(e, StringComparison.OrdinalIgnoreCase))
            {
                return (id[..^e.Length], e);
            }
        }

        return (id, string.Empty);
    }
}
