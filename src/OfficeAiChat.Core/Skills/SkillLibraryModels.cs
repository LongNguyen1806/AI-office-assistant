using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Hosts;

namespace OfficeAiChat.Core.Skills;

/// <summary>Target Office application scope for a skill in the local Skill Library.</summary>
public static class SkillScope
{
    public const string Word = "word";
    public const string Excel = "excel";
    public const string PowerPoint = "powerpoint";
    public const string Shared = "shared";

    public static string FromAppType(OfficeAppType appType) => OfficeHosts.Get(appType).Key;

    /// <summary>The scope of the host named by key or alias ("xlsx" → excel), Shared, or the default host's.</summary>
    public static string Normalize(string? scope)
    {
        var name = (scope ?? string.Empty).Trim().ToLowerInvariant();
        if (name is "shared" or "all" or "common")
        {
            return Shared;
        }

        var host = OfficeHosts.All.FirstOrDefault(h => h.Key == name || h.ScopeAliases.Contains(name));
        return (host ?? OfficeHosts.Default).Key;
    }

    public static bool IsApplicable(string scope, OfficeAppType appType) =>
        string.Equals(scope, Shared, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(scope, FromAppType(appType), StringComparison.OrdinalIgnoreCase);
}

/// <summary>Classification tier of a stored skill.</summary>
public static class SkillTier
{
    /// <summary>Core technical/quality skill enabled by default (format-neutral).</summary>
    public const string Core = "core";

    /// <summary>Specialized workflow/domain skill stored in the library (OFF by default = 0 tokens).</summary>
    public const string Optional = "optional";

    /// <summary>User-created or imported custom Markdown skill.</summary>
    public const string Custom = "custom";
}

/// <summary>Built-in skill packaged with the add-in.</summary>
public sealed record BundledSkillDefinition(
    string SkillId,
    string Scope,
    string Tier,
    bool DefaultEnabled,
    string DisplayNameVi,
    string SummaryVi,
    string MarkdownContent);

/// <summary>UI projection of one skill entry for the current Office host.</summary>
public sealed record SkillSummary(
    string SkillId,
    string Scope,
    string Tier,
    bool Enabled,
    bool DefaultEnabled,
    bool IsBuiltIn,
    string DisplayName,
    string Summary,
    int ContentBytes);

/// <summary>Full skill Markdown payload returned when inspecting or editing a skill.</summary>
public sealed record SkillContentResult(
    bool Found,
    string SkillId,
    string DisplayName,
    string Summary,
    string Scope,
    bool IsBuiltIn,
    string Content);

/// <summary>Request payload to create or update a user-defined skill.</summary>
public sealed class SaveCustomSkillRequest
{
    public string? SkillId { get; init; }
    public string Scope { get; init; } = SkillScope.Word;
    public string DisplayName { get; init; } = string.Empty;
    public string Summary { get; init; } = string.Empty;
    public string Content { get; init; } = string.Empty;
    public bool EnableImmediately { get; init; } = true;
}

/// <summary>Outcome of a skill library mutation (toggle, save custom, import, delete, reset).</summary>
public sealed record SkillStoreOperationResult(
    bool Ok,
    string Message,
    SkillSummary? Skill = null);

internal sealed class CustomSkillMeta
{
    public string Scope { get; set; } = SkillScope.Word;
    public string DisplayName { get; set; } = string.Empty;
    public string Summary { get; set; } = string.Empty;
    public string UpdatedAtUtc { get; set; } = string.Empty;
}

internal sealed class SkillStoreState
{
    public Dictionary<string, bool> EnabledOverrides { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, CustomSkillMeta> CustomMetadata { get; set; } = new(StringComparer.OrdinalIgnoreCase);
}
