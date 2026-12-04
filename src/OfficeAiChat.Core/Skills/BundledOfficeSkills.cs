using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Hosts;

namespace OfficeAiChat.Core.Skills;

/// <summary>
/// Curated Agent Skills shipped inside Office AI:
/// - 7 Core skills (ON by default, strictly format-neutral & COM-safe)
/// - 13 Optional domain/workflow skills (OFF by default = 0 tokens until user turns one on)
/// Display titles/summaries are Vietnamese for the UI; SKILL.md bodies are crisp English to minimize
/// token overhead while user-facing chat replies follow the Vietnamese rules in GEMINI.md.
/// </summary>
public static class BundledOfficeSkills
{
    /// <summary>Core skills every app gets.</summary>
    private static readonly IReadOnlyList<BundledSkillDefinition> SharedCore =
    [
        new(
            "office-tool-authoring",
            SkillScope.Shared,
            SkillTier.Core,
            true,
            "Chuẩn viết & lưu công cụ tái sử dụng (C# và Python)",
            "Dùng lại/sửa nhỏ công cụ có sẵn, tham số hóa (ArgString/ARGS), Python → file → C# cho số liệu, kiểm chứng trước khi lưu.",
            """
            ---
            name: office-tool-authoring
            description: >-
              Use before writing a workflow the Tool Library may already have, and before office_save_reusable_tool:
              reuse or adapt saved tools, parameterize C#/Python, pass data through files, verify before saving.
            ---

            # Reusable Office Tools

            Save only workflows future files will need again: never one-off edits, never code holding copied data.

            1. **Reuse first.** A library tool that almost fits: `office_get_saved_tool` → change only what differs → run → save. Same `tool_id` = new version (old one kept); another situation = new `tool_id` + `based_on`.
            2. **Parameterize.** C#: `ArgString/ArgNumber/ArgInt/ArgBool/ArgStringArray(key, default)` or `args["key"]`; Python: `ARGS.get("key", default)`. No hardcoded sheet, column, date or file names. Give `parameters_schema` and `sample_args`.
            3. **Data from files.** Python extracts with code (never retypes values, in Python or C#) → writes CSV/JSON to OUTPUT_DIR → C# `ReadSandboxTable(file, key)` → `xl.WriteValues`, all in one script. Save both tools, linked with `related_tools`.
            4. **Resilience.** Empty tables, merged/blank cells, missing args, `targetRange == null`; prefer `wd`/`xl`/`ppt` helpers; `Print` a short summary of what changed.
            5. **Verify.** Save exactly the code that just ran successfully, with its `execution_id` as `source_execution_id`.
            """),
    ];

    /// <summary>
    /// Every app's core skills (in <see cref="OfficeHosts.All"/> order), then the shared core skills, then every app's
    /// optional skills. The order decides the order of the skills in the agent workspace.
    /// </summary>
    public static IReadOnlyList<BundledSkillDefinition> All { get; } =
    [
        .. OfficeHosts.All.SelectMany(h => h.CoreSkills),
        .. SharedCore,
        .. OfficeHosts.All.SelectMany(h => h.OptionalSkills),
    ];

    private static readonly Dictionary<string, BundledSkillDefinition> ById =
        All.ToDictionary(s => s.SkillId, StringComparer.OrdinalIgnoreCase);

    public static BundledSkillDefinition? TryGet(string? skillId) =>
        string.IsNullOrWhiteSpace(skillId) ? null : ById.GetValueOrDefault(skillId.Trim());

    public static string GetRequiredContent(string skillId) =>
        TryGet(skillId)?.MarkdownContent
        ?? throw new KeyNotFoundException($"Bundled skill '{skillId}' not found.");

    public static IReadOnlyList<BundledSkillDefinition> GetForApp(OfficeAppType appType) =>
        All.Where(s => SkillScope.IsApplicable(s.Scope, appType)).ToList();

    public static IReadOnlyDictionary<string, string> GetDefaultEnabledWorkspaceFiles(OfficeAppType appType)
    {
        var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var skill in All)
        {
            if (skill.DefaultEnabled && SkillScope.IsApplicable(skill.Scope, appType))
            {
                files[$".agents/skills/{skill.SkillId}/SKILL.md"] = skill.MarkdownContent;
            }
        }

        return files;
    }
}
