using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Prompts;

public static partial class PromptBuilder
{
    public const string ExcelAdvancedSkillName = "excel-advanced";
    public const string WordAdvancedSkillName = "word-advanced";
    public const string PowerPointAdvancedSkillName = "powerpoint-advanced";

    /// <summary>
    /// Files written into the app's agy workspace (relative path → content): the always-on rules (GEMINI.md)
    /// and all currently enabled Agent Skills for that app.
    /// </summary>
    public static IReadOnlyDictionary<string, string> BuildWorkspaceFiles(OfficeAppType appType, bool toolMode = false) =>
        BuildWorkspaceFiles(appType, toolMode, activeSkillFiles: null);

    public static IReadOnlyDictionary<string, string> BuildWorkspaceFiles(
        OfficeAppType appType,
        bool toolMode,
        IReadOnlyDictionary<string, string>? activeSkillFiles)
    {
        var skillMap = activeSkillFiles ?? BundledOfficeSkills.GetDefaultEnabledWorkspaceFiles(appType);
        var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["GEMINI.md"] = toolMode ? AppendInlinedSkills(BuildRules(appType, toolMode), skillMap) : BuildRules(appType, toolMode)
        };

        foreach (var kv in skillMap)
        {
            if (!string.IsNullOrWhiteSpace(kv.Key) && !string.IsNullOrWhiteSpace(kv.Value))
            {
                files[kv.Key] = kv.Value;
            }
        }

        return files;
    }

    /// <summary>Skills whose body is at most this long are copied into GEMINI.md.</summary>
    public const int InlineSkillMaxChars = 4000;

    /// <summary>GEMINI.md never grows past this many UTF-8 bytes because of inlined skills.</summary>
    public const int InlineRulesByteBudget = 24_000;

    /// <summary>
    /// Copies small enabled skills into the rules file. Opening a SKILL.md costs the agent a whole extra step (the
    /// full context is sent again just to read ~1–3k characters), while inlined text rides along in the cached
    /// prefix. The SKILL.md files stay in the workspace; the note tells the agent not to open them.
    /// </summary>
    internal static string AppendInlinedSkills(string rules, IReadOnlyDictionary<string, string> skillFiles)
    {
        const string prefix = ".agents/skills/";
        var candidates = skillFiles
            .Where(kv => kv.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                         kv.Key.EndsWith("/SKILL.md", StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(kv.Value))
            .Select(kv => (Name: kv.Key[prefix.Length..^"/SKILL.md".Length], Body: StripFrontmatter(kv.Value)))
            .Where(s => s.Body.Length > 0 && s.Body.Length <= InlineSkillMaxChars)
            .OrderBy(s => s.Body.Length)
            .ToList();
        if (candidates.Count == 0)
        {
            return rules;
        }

        var inlined = new List<(string Name, string Body)>();
        var bytes = Encoding.UTF8.GetByteCount(rules) + 400;
        foreach (var skill in candidates)
        {
            var size = Encoding.UTF8.GetByteCount(skill.Body) + 64;
            if (bytes + size > InlineRulesByteBudget) continue;
            inlined.Add(skill);
            bytes += size;
        }

        if (inlined.Count == 0)
        {
            return rules;
        }

        var sb = new StringBuilder(rules.TrimEnd());
        sb.AppendLine();
        sb.AppendLine();
        sb.AppendLine($"[SKILL ĐÃ NẠP SẴN — đã có đầy đủ bên dưới, KHÔNG mở file SKILL.md của: {string.Join(", ", inlined.Select(s => s.Name))}]");
        foreach (var (name, body) in inlined)
        {
            sb.AppendLine();
            sb.AppendLine($"## Skill: {name}");
            sb.AppendLine(body);
        }

        return sb.ToString();
    }

    private static string StripFrontmatter(string content)
    {
        var text = content.Replace("\r\n", "\n").Trim();
        if (text.StartsWith("---\n", StringComparison.Ordinal))
        {
            var end = text.IndexOf("\n---", 4, StringComparison.Ordinal);
            if (end > 0)
            {
                text = text[(end + 4)..].Trim();
            }
        }

        return text;
    }

    public static string BuildExcelAdvancedSkill() => BundledOfficeSkills.GetRequiredContent(ExcelAdvancedSkillName);
}
