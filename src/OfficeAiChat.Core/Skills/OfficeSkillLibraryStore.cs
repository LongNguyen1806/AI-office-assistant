using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Skills;

/// <summary>
/// Manages bundled and user-defined Agent Skills on disk under %APPDATA%\OfficeAiChat\skills\.
/// Disabled skills stay stored here at 0 prompt/workspace cost; only enabled skills for the active
/// Office application (and shared skills) are synced into the agent workspace's .agents/skills/.
/// </summary>
public sealed class OfficeSkillLibraryStore
{
    public const int MaxSkillUtf8Bytes = 23_000;

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true
    };

    private static readonly UTF8Encoding Utf8NoBom = new(false);

    private readonly string _rootDirectory;
    private readonly string _stateFilePath;
    private readonly object _gate = new();

    public OfficeSkillLibraryStore(string? rootDirectory = null)
    {
        _rootDirectory = Path.GetFullPath(
            string.IsNullOrWhiteSpace(rootDirectory)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeAiChat", "skills")
                : rootDirectory);
        _stateFilePath = Path.Combine(_rootDirectory, "state.json");
    }

    public string RootDirectory => _rootDirectory;

    public IReadOnlyList<SkillSummary> ListSkills(OfficeAppType appType)
    {
        lock (_gate)
        {
            var state = LoadStateLocked();
            var list = new List<SkillSummary>();

            foreach (var b in BundledOfficeSkills.GetForApp(appType))
            {
                var enabled = state.EnabledOverrides.TryGetValue(b.SkillId, out var ov) ? ov : b.DefaultEnabled;
                list.Add(new SkillSummary(
                    b.SkillId,
                    b.Scope,
                    b.Tier,
                    enabled,
                    b.DefaultEnabled,
                    IsBuiltIn: true,
                    b.DisplayNameVi,
                    b.SummaryVi,
                    Encoding.UTF8.GetByteCount(b.MarkdownContent)));
            }

            foreach (var (customId, meta) in LoadCustomSkillsLocked(state))
            {
                if (!SkillScope.IsApplicable(meta.Scope, appType))
                {
                    continue;
                }

                var path = GetCustomSkillFilePath(meta.Scope, customId);
                if (!File.Exists(path))
                {
                    continue;
                }

                var content = SafeReadText(path);
                var enabled = !state.EnabledOverrides.TryGetValue(customId, out var ov) || ov;
                list.Add(new SkillSummary(
                    customId,
                    meta.Scope,
                    SkillTier.Custom,
                    enabled,
                    DefaultEnabled: true,
                    IsBuiltIn: false,
                    string.IsNullOrWhiteSpace(meta.DisplayName) ? customId : meta.DisplayName,
                    string.IsNullOrWhiteSpace(meta.Summary) ? "Skill tùy chỉnh của người dùng." : meta.Summary,
                    Encoding.UTF8.GetByteCount(content)));
            }

            return list
                .OrderBy(s => s.Tier switch
                {
                    SkillTier.Core => 0,
                    SkillTier.Optional => 1,
                    _ => 2
                })
                .ThenBy(s => s.Scope == SkillScope.Shared ? 1 : 0)
                .ThenBy(s => s.DisplayName, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
        }
    }

    public SkillContentResult ReadSkillContent(string skillId)
    {
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return new SkillContentResult(false, string.Empty, string.Empty, string.Empty, SkillScope.Word, false, string.Empty);
        }

        var normalizedId = skillId.Trim();
        var bundled = BundledOfficeSkills.TryGet(normalizedId);
        if (bundled is not null)
        {
            return new SkillContentResult(
                true,
                bundled.SkillId,
                bundled.DisplayNameVi,
                bundled.SummaryVi,
                bundled.Scope,
                IsBuiltIn: true,
                bundled.MarkdownContent);
        }

        lock (_gate)
        {
            var state = LoadStateLocked();
            var customs = LoadCustomSkillsLocked(state);
            if (!customs.TryGetValue(normalizedId, out var meta))
            {
                return new SkillContentResult(false, normalizedId, string.Empty, string.Empty, SkillScope.Word, false, string.Empty);
            }

            var path = GetCustomSkillFilePath(meta.Scope, normalizedId);
            if (!File.Exists(path))
            {
                return new SkillContentResult(false, normalizedId, meta.DisplayName, meta.Summary, meta.Scope, false, string.Empty);
            }

            return new SkillContentResult(
                true,
                normalizedId,
                string.IsNullOrWhiteSpace(meta.DisplayName) ? normalizedId : meta.DisplayName,
                meta.Summary,
                meta.Scope,
                IsBuiltIn: false,
                SafeReadText(path));
        }
    }

    public SkillStoreOperationResult SetSkillEnabled(string skillId, bool enabled)
    {
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return new SkillStoreOperationResult(false, "Thiếu mã skill.");
        }

        var id = skillId.Trim();
        lock (_gate)
        {
            var state = LoadStateLocked();
            var bundled = BundledOfficeSkills.TryGet(id);
            if (bundled is not null)
            {
                state.EnabledOverrides[bundled.SkillId] = enabled;
                SaveStateLocked(state);
                var summary = new SkillSummary(
                    bundled.SkillId,
                    bundled.Scope,
                    bundled.Tier,
                    enabled,
                    bundled.DefaultEnabled,
                    IsBuiltIn: true,
                    bundled.DisplayNameVi,
                    bundled.SummaryVi,
                    Encoding.UTF8.GetByteCount(bundled.MarkdownContent));
                return new SkillStoreOperationResult(
                    true,
                    enabled ? $"Đã bật skill \"{bundled.DisplayNameVi}\"." : $"Đã tắt skill \"{bundled.DisplayNameVi}\".",
                    summary);
            }

            var customs = LoadCustomSkillsLocked(state);
            if (!customs.TryGetValue(id, out var meta) || !File.Exists(GetCustomSkillFilePath(meta.Scope, id)))
            {
                return new SkillStoreOperationResult(false, $"Không tìm thấy skill '{id}'.");
            }

            state.EnabledOverrides[id] = enabled;
            SaveStateLocked(state);
            var customBytes = Encoding.UTF8.GetByteCount(SafeReadText(GetCustomSkillFilePath(meta.Scope, id)));
            var customSummary = new SkillSummary(
                id,
                meta.Scope,
                SkillTier.Custom,
                enabled,
                DefaultEnabled: true,
                IsBuiltIn: false,
                string.IsNullOrWhiteSpace(meta.DisplayName) ? id : meta.DisplayName,
                meta.Summary,
                customBytes);
            return new SkillStoreOperationResult(
                true,
                enabled ? $"Đã bật skill \"{customSummary.DisplayName}\"." : $"Đã tắt skill \"{customSummary.DisplayName}\".",
                customSummary);
        }
    }

    public SkillStoreOperationResult SaveCustomSkill(SaveCustomSkillRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        var displayName = (request.DisplayName ?? string.Empty).Trim();
        var rawContent = (request.Content ?? string.Empty).Replace("\r\n", "\n").Trim();
        if (string.IsNullOrWhiteSpace(displayName))
        {
            return new SkillStoreOperationResult(false, "Vui lòng nhập tên hiển thị tiếng Việt cho skill.");
        }

        if (string.IsNullOrWhiteSpace(rawContent))
        {
            return new SkillStoreOperationResult(false, "Nội dung SKILL.md không được để trống.");
        }

        var scope = SkillScope.Normalize(request.Scope);
        var summary = (request.Summary ?? string.Empty).Trim();
        if (summary.Length > 260)
        {
            summary = summary[..260];
        }

        lock (_gate)
        {
            var state = LoadStateLocked();
            var customs = LoadCustomSkillsLocked(state);
            var isUpdate = !string.IsNullOrWhiteSpace(request.SkillId);
            string skillId;
            if (isUpdate)
            {
                skillId = SlugifySkillId(request.SkillId!);
                if (BundledOfficeSkills.TryGet(skillId) is not null)
                {
                    return new SkillStoreOperationResult(false, $"Không thể ghi đè skill hệ thống '{skillId}'. Hãy dùng ID khác.");
                }
            }
            else
            {
                var baseSlug = SlugifySkillId(displayName);
                if (!baseSlug.StartsWith("user-", StringComparison.Ordinal))
                {
                    baseSlug = "user-" + baseSlug;
                }

                skillId = baseSlug;
                var n = 2;
                while (BundledOfficeSkills.TryGet(skillId) is not null || customs.ContainsKey(skillId))
                {
                    skillId = $"{baseSlug}-{n++}";
                }
            }

            if (skillId is "gemini" or "agents")
            {
                return new SkillStoreOperationResult(false, $"Mã skill '{skillId}' trùng tên tệp hệ thống.");
            }

            var finalMarkdown = EnsureFrontmatter(rawContent, skillId, string.IsNullOrWhiteSpace(summary) ? displayName : summary);
            var byteCount = Encoding.UTF8.GetByteCount(finalMarkdown);
            if (byteCount > MaxSkillUtf8Bytes)
            {
                return new SkillStoreOperationResult(
                    false,
                    $"Skill vượt quá giới hạn {MaxSkillUtf8Bytes:N0} bytes UTF-8 của agy (hiện {byteCount:N0} bytes). Hãy rút gọn nội dung.");
            }

            // If a custom skill changes scope, clean up any old file in the previous scope directory.
            if (customs.TryGetValue(skillId, out var prevMeta) &&
                !string.Equals(prevMeta.Scope, scope, StringComparison.OrdinalIgnoreCase))
            {
                TryDeleteCustomDirectory(prevMeta.Scope, skillId);
            }

            var targetPath = GetCustomSkillFilePath(scope, skillId);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(targetPath, finalMarkdown);

            state.CustomMetadata[skillId] = new CustomSkillMeta
            {
                Scope = scope,
                DisplayName = displayName,
                Summary = string.IsNullOrWhiteSpace(summary) ? "Skill tùy chỉnh của người dùng." : summary,
                UpdatedAtUtc = DateTimeOffset.UtcNow.ToString("O")
            };
            state.EnabledOverrides[skillId] = request.EnableImmediately;
            SaveStateLocked(state);

            var skillSummary = new SkillSummary(
                skillId,
                scope,
                SkillTier.Custom,
                request.EnableImmediately,
                DefaultEnabled: true,
                IsBuiltIn: false,
                displayName,
                state.CustomMetadata[skillId].Summary,
                byteCount);
            return new SkillStoreOperationResult(true, $"Đã lưu skill \"{displayName}\".", skillSummary);
        }
    }

    public SkillStoreOperationResult DeleteCustomSkill(string skillId)
    {
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return new SkillStoreOperationResult(false, "Thiếu mã skill.");
        }

        var id = skillId.Trim();
        if (BundledOfficeSkills.TryGet(id) is not null)
        {
            return new SkillStoreOperationResult(false, "Không thể xóa skill tích hợp sẵn (bạn chỉ cần gạt Tắt để tiết kiệm token).");
        }

        lock (_gate)
        {
            var state = LoadStateLocked();
            var customs = LoadCustomSkillsLocked(state);
            if (!customs.TryGetValue(id, out var meta))
            {
                return new SkillStoreOperationResult(false, $"Không tìm thấy skill tùy chỉnh '{id}'.");
            }

            TryDeleteCustomDirectory(meta.Scope, id);
            state.CustomMetadata.Remove(id);
            state.EnabledOverrides.Remove(id);
            SaveStateLocked(state);
            return new SkillStoreOperationResult(true, $"Đã xóa skill \"{meta.DisplayName}\".");
        }
    }

    public int ResetDefaultsForApp(OfficeAppType appType)
    {
        lock (_gate)
        {
            var state = LoadStateLocked();
            var changed = 0;
            foreach (var b in BundledOfficeSkills.GetForApp(appType))
            {
                if (state.EnabledOverrides.Remove(b.SkillId))
                {
                    changed++;
                }
            }

            if (changed > 0)
            {
                SaveStateLocked(state);
            }

            return changed;
        }
    }

    /// <summary>
    /// Returns `.agents/skills/<skill_id>/SKILL.md` mappings strictly for skills currently ON for <paramref name="appType"/>.
    /// Disabled skills are completely omitted so they cost 0 tokens.
    /// </summary>
    public IReadOnlyDictionary<string, string> BuildEnabledSkillWorkspaceFiles(OfficeAppType appType)
    {
        lock (_gate)
        {
            var state = LoadStateLocked();
            var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (var b in BundledOfficeSkills.GetForApp(appType))
            {
                var enabled = state.EnabledOverrides.TryGetValue(b.SkillId, out var ov) ? ov : b.DefaultEnabled;
                if (enabled)
                {
                    files[$".agents/skills/{b.SkillId}/SKILL.md"] = b.MarkdownContent;
                }
            }

            foreach (var (customId, meta) in LoadCustomSkillsLocked(state))
            {
                if (!SkillScope.IsApplicable(meta.Scope, appType))
                {
                    continue;
                }

                var enabled = !state.EnabledOverrides.TryGetValue(customId, out var ov) || ov;
                if (!enabled)
                {
                    continue;
                }

                var path = GetCustomSkillFilePath(meta.Scope, customId);
                if (!File.Exists(path))
                {
                    continue;
                }

                var content = SafeReadText(path);
                if (!string.IsNullOrWhiteSpace(content) && Encoding.UTF8.GetByteCount(content) <= MaxSkillUtf8Bytes)
                {
                    files[$".agents/skills/{customId}/SKILL.md"] = content;
                }
            }

            return files;
        }
    }

    public static string ComputeWorkspaceFingerprint(IReadOnlyDictionary<string, string> workspaceFiles)
    {
        if (workspaceFiles is null || workspaceFiles.Count == 0)
        {
            return "empty";
        }

        var sb = new StringBuilder();
        foreach (var kv in workspaceFiles.OrderBy(k => k.Key, StringComparer.OrdinalIgnoreCase))
        {
            sb.Append(kv.Key.ToLowerInvariant());
            sb.Append('\0');
            sb.Append(kv.Value);
            sb.Append('\n');
        }

        var hash = SHA256.HashData(Encoding.UTF8.GetBytes(sb.ToString()));
        return Convert.ToHexString(hash)[..16].ToLowerInvariant();
    }

    /// <summary>Parses optional YAML frontmatter (`name` and `description`) from an imported `.md` skill file.</summary>
    public static (string? Name, string? Description) TryParseFrontmatter(string markdown)
    {
        if (string.IsNullOrWhiteSpace(markdown))
        {
            return (null, null);
        }

        var normalized = markdown.Replace("\r\n", "\n");
        if (!normalized.StartsWith("---\n", StringComparison.Ordinal))
        {
            return (null, null);
        }

        var endIdx = normalized.IndexOf("\n---", 4, StringComparison.Ordinal);
        if (endIdx < 0)
        {
            return (null, null);
        }

        var block = normalized[4..endIdx];
        string? name = null;
        string? desc = null;
        var lines = block.Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            var trimmed = lines[i].Trim();
            if (trimmed.StartsWith("name:", StringComparison.OrdinalIgnoreCase))
            {
                name = trimmed["name:".Length..].Trim().Trim('"', '\'');
            }
            else if (trimmed.StartsWith("description:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = trimmed["description:".Length..].Trim();
                if (rest is ">-" or ">" or "|-" or "|")
                {
                    var parts = new List<string>();
                    while (i + 1 < lines.Length && (lines[i + 1].StartsWith("  ") || lines[i + 1].StartsWith('\t')))
                    {
                        i++;
                        parts.Add(lines[i].Trim());
                    }

                    desc = string.Join(" ", parts);
                }
                else
                {
                    desc = rest.Trim('"', '\'');
                }
            }
        }

        return (string.IsNullOrWhiteSpace(name) ? null : name, string.IsNullOrWhiteSpace(desc) ? null : desc);
    }

    private SkillStoreState LoadStateLocked()
    {
        if (!File.Exists(_stateFilePath))
        {
            return new SkillStoreState();
        }

        try
        {
            var json = File.ReadAllText(_stateFilePath, Utf8NoBom);
            var parsed = JsonSerializer.Deserialize<SkillStoreState>(json, JsonOptions);
            if (parsed is not null)
            {
                parsed.EnabledOverrides = new Dictionary<string, bool>(parsed.EnabledOverrides ?? [], StringComparer.OrdinalIgnoreCase);
                parsed.CustomMetadata = new Dictionary<string, CustomSkillMeta>(parsed.CustomMetadata ?? [], StringComparer.OrdinalIgnoreCase);
                return parsed;
            }
        }
        catch
        {
            // Recover with fresh state if state.json was damaged.
        }

        return new SkillStoreState();
    }

    private void SaveStateLocked(SkillStoreState state)
    {
        Directory.CreateDirectory(_rootDirectory);
        var json = JsonSerializer.Serialize(state, JsonOptions);
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(_stateFilePath, json);
    }

    private Dictionary<string, CustomSkillMeta> LoadCustomSkillsLocked(SkillStoreState state)
    {
        var result = new Dictionary<string, CustomSkillMeta>(state.CustomMetadata, StringComparer.OrdinalIgnoreCase);
        // Also discover manually placed folders under <root>/<scope>/<skillId>/SKILL.md so power users can drop files directly.
        foreach (var scope in new[] { SkillScope.Word, SkillScope.Excel, SkillScope.PowerPoint, SkillScope.Shared })
        {
            var scopeDir = Path.Combine(_rootDirectory, scope);
            if (!Directory.Exists(scopeDir))
            {
                continue;
            }

            foreach (var skillDir in Directory.EnumerateDirectories(scopeDir))
            {
                var folderName = Path.GetFileName(skillDir);
                if (string.IsNullOrWhiteSpace(folderName) || BundledOfficeSkills.TryGet(folderName) is not null)
                {
                    continue;
                }

                var skillPath = Path.Combine(skillDir, "SKILL.md");
                if (!File.Exists(skillPath) || result.ContainsKey(folderName))
                {
                    continue;
                }

                var (fmName, fmDesc) = TryParseFrontmatter(SafeReadText(skillPath));
                result[folderName] = new CustomSkillMeta
                {
                    Scope = scope,
                    DisplayName = fmName ?? folderName,
                    Summary = fmDesc ?? "Skill tùy chỉnh trên ổ đĩa.",
                    UpdatedAtUtc = File.GetLastWriteTimeUtc(skillPath).ToString("O")
                };
            }
        }

        return result;
    }

    private string GetCustomSkillFilePath(string scope, string skillId)
    {
        var safeScope = SkillScope.Normalize(scope);
        var safeId = SlugifySkillId(skillId);
        var full = Path.GetFullPath(Path.Combine(_rootDirectory, safeScope, safeId, "SKILL.md"));
        if (!full.StartsWith(_rootDirectory + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException($"Invalid skill path for '{skillId}'.");
        }

        return full;
    }

    private void TryDeleteCustomDirectory(string scope, string skillId)
    {
        try
        {
            var skillFile = GetCustomSkillFilePath(scope, skillId);
            var dir = Path.GetDirectoryName(skillFile);
            if (dir is not null && Directory.Exists(dir))
            {
                Directory.Delete(dir, recursive: true);
            }
        }
        catch
        {
            // Best-effort cleanup.
        }
    }

    private static string EnsureFrontmatter(string content, string skillId, string description)
    {
        var normalized = content.Replace("\r\n", "\n").TrimStart();
        if (normalized.StartsWith("---\n", StringComparison.Ordinal) &&
            normalized.IndexOf("\n---", 4, StringComparison.Ordinal) > 0)
        {
            return normalized;
        }

        var safeDesc = description.Replace('\n', ' ').Replace('\r', ' ').Replace("\"", "'").Trim();
        return $"---\nname: {skillId}\ndescription: \"{safeDesc}\"\n---\n\n{normalized}";
    }

    private static string SlugifySkillId(string raw)
    {
        var sb = new StringBuilder();
        var prevDash = false;
        foreach (var ch in (raw ?? string.Empty).Trim().ToLowerInvariant())
        {
            if (ch is (>= 'a' and <= 'z') or (>= '0' and <= '9'))
            {
                sb.Append(ch);
                prevDash = false;
            }
            else if (!prevDash && sb.Length > 0 && (ch is '-' or '_' or ' ' or '.' or '/'))
            {
                sb.Append('-');
                prevDash = true;
            }

            if (sb.Length >= 56)
            {
                break;
            }
        }

        var slug = sb.ToString().Trim('-');
        return string.IsNullOrEmpty(slug) ? "custom-skill" : slug;
    }

    private static string SafeReadText(string path)
    {
        try
        {
            return File.ReadAllText(path, Utf8NoBom);
        }
        catch
        {
            return string.Empty;
        }
    }
}
