using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Core.Tools;

public sealed partial class OfficeToolLibraryStore
{
    public (string CatalogBlock, string CatalogHash) BuildPromptCatalog(OfficeAppType appType, int maxListed = 20)
    {
        var eligible = ListTools(appType, includeDisabled: false)
            .Where(t => t.IntegrityValid)
            .Take(60)
            .ToList();

        if (eligible.Count == 0)
        {
            return (
                $"[KHO CÔNG CỤ ĐÃ LƯU — {appType}]\n(chưa có công cụ nào; bỏ qua office_search_saved_tools)\n[/KHO CÔNG CỤ ĐÃ LƯU]",
                "EMPTY");
        }

        var hashInput = string.Join("|", eligible.Select(t => $"{t.ToolId}:{t.Version}:{t.Status}"));
        var catalogHash = ComputeSha256Hex(hashInput);

        int cap = Math.Max(1, maxListed);
        var sb = new StringBuilder();
        sb.AppendLine($"[KHO CÔNG CỤ ĐÃ LƯU — {appType}]");
        foreach (var tool in eligible.Take(cap))
        {
            var argsDesc = tool.ParametersSchema is { Count: > 0 }
                ? string.Join(", ", tool.ParametersSchema.Select(p => $"{p.Name}({p.Type})"))
                : "none";
            var tagsDesc = tool.Tags is { Count: > 0 }
                ? $" ({string.Join(", ", tool.Tags.Take(3))})"
                : string.Empty;
            var related = tool.RelatedToolIds is { Count: > 0 } ? $" | dùng kèm: {string.Join(", ", tool.RelatedToolIds)}" : string.Empty;
            var basedOn = string.IsNullOrWhiteSpace(tool.BasedOnToolId) ? string.Empty : $" | biến thể của {tool.BasedOnToolId}";
            sb.AppendLine($"- {tool.ToolId} [{tool.Kind}|{tool.Status}]: {tool.Name}{tagsDesc} | args: {argsDesc}{related}{basedOn}");
        }

        if (eligible.Count > cap)
        {
            var extraTags = eligible.Skip(cap)
                .SelectMany(t => t.Tags)
                .Where(tag => !string.IsNullOrWhiteSpace(tag))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Take(10)
                .ToList();
            var tagHint = extraTags.Count > 0 ? $" về: {string.Join(", ", extraTags)}" : string.Empty;
            sb.AppendLine($"(+{eligible.Count - cap} công cụ khác{tagHint} — gọi office_search_saved_tools nếu khớp nhu cầu)");
        }

        sb.Append("[/KHO CÔNG CỤ ĐÃ LƯU]");
        return (sb.ToString(), catalogHash);
    }

    private SavedToolSummary? TryReadSummary(string dir, OfficeAppType expectedApp)
    {
        var meta = TryReadMetadata(Path.Combine(dir, "metadata.json"));
        if (meta is null) return null;

        var scriptPath = ScriptFile(dir);
        bool valid = File.Exists(scriptPath) &&
                     string.Equals(ComputeSha256Hex(File.ReadAllText(scriptPath, Encoding.UTF8)), meta.Sha256, StringComparison.OrdinalIgnoreCase);

        if (meta.AppType != expectedApp)
        {
            meta.AppType = expectedApp;
        }

        return ToSummary(meta, valid);
    }

    private static SavedToolMetadata? TryReadMetadata(string path)
    {
        if (!File.Exists(path)) return null;
        try
        {
            return JsonSerializer.Deserialize<SavedToolMetadata>(File.ReadAllText(path, Encoding.UTF8), JsonOptions);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// The tool's code and metadata, current or an archived <paramref name="version"/>, plus the versions kept,
    /// so the agent can adapt a tool instead of rewriting it, or bring back an older version.
    /// </summary>
    public SavedToolDetails? GetToolDetails(OfficeAppType appType, string toolId, int? version = null)
    {
        if (!IsSafeToolId(toolId)) return null;

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            var current = TryReadMetadata(Path.Combine(toolDir, "metadata.json"));
            if (current is null) return null;

            var versionsDir = Path.Combine(toolDir, "versions");
            var archived = Directory.Exists(versionsDir)
                ? new DirectoryInfo(versionsDir).GetFiles("v*.json")
                    .Select(f => int.TryParse(Path.GetFileNameWithoutExtension(f.Name)[1..], out var n) ? n : 0)
                    .Where(n => n > 0)
                    .OrderByDescending(n => n)
                    .ToList()
                : [];

            if (version is null || version == current.Version)
            {
                var code = NormalizeLineEndings(ReadFileOrEmpty(ScriptFile(toolDir)));
                return new SavedToolDetails(current, code, ComputeSha256Hex(code) == current.Sha256, archived);
            }

            var meta = TryReadMetadata(Path.Combine(versionsDir, $"v{version}.json"));
            var file = new[] { ".py", ".cs" }.Select(ext => Path.Combine(versionsDir, $"v{version}{ext}")).FirstOrDefault(File.Exists);
            if (meta is null || file is null) return null;

            var oldCode = NormalizeLineEndings(File.ReadAllText(file, Encoding.UTF8));
            return new SavedToolDetails(meta, oldCode, ComputeSha256Hex(oldCode) == meta.Sha256, archived);
        }
    }

    private static int GetStatusRank(SavedToolSummary t) => t.Status switch
    {
        ToolLifecycleStatus.Pinned => 3,
        ToolLifecycleStatus.Verified => 2,
        ToolLifecycleStatus.Candidate => 1,
        _ => 0
    };

    private static string[] TokenizeQuery(string? query)
    {
        if (string.IsNullOrWhiteSpace(query)) return [];
        var normalized = StripDiacritics(query).ToLowerInvariant();
        return TokenSplitRegex()
            .Split(normalized)
            .Where(t => t.Length > 0)
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    private static int ScoreToolMatch(SavedToolSummary t, string[] tokens)
    {
        var idText = StripDiacritics(t.ToolId).ToLowerInvariant();
        var nameText = StripDiacritics(t.Name).ToLowerInvariant();
        var tagsText = StripDiacritics(string.Join(' ', t.Tags)).ToLowerInvariant();
        var descText = StripDiacritics($"{t.Description} {t.ReuseRationale}").ToLowerInvariant();

        int score = 0;
        foreach (var tok in tokens)
        {
            bool matched = false;
            if (idText.Contains(tok, StringComparison.Ordinal)) { score += 40; matched = true; }
            if (nameText.Contains(tok, StringComparison.Ordinal)) { score += 35; matched = true; }
            if (tagsText.Contains(tok, StringComparison.Ordinal)) { score += 25; matched = true; }
            if (descText.Contains(tok, StringComparison.Ordinal)) { score += 15; matched = true; }
            if (!matched)
            {
                return 0;
            }
        }

        return score;
    }

    private static string StripDiacritics(string text)
    {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        var formD = text.Replace('đ', 'd').Replace('Đ', 'D').Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (var ch in formD)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
            {
                sb.Append(ch);
            }
        }

        return sb.ToString().Normalize(NormalizationForm.FormC);
    }
}
