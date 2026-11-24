using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Core.Tools;

public sealed record ToolImportReport(int Imported, int SkippedExisting, int RejectedInvalid);

public sealed record ToolCodeReadResult(bool Found, string Code, bool IntegrityValid);

/// <summary>
/// Persistent, per-app SHA-256 verified storage for self-evolving reusable Office C# script tools.
/// Layout: &lt;BaseDirectory&gt;/{word|excel|powerpoint}/&lt;tool_id&gt;/{metadata.json, script.cs}.
/// </summary>
public sealed partial class OfficeToolLibraryStore
{
    private const string BundledSeedMarkerFileName = ".bundled-seed-version.json";
    public const int AutoPromoteSuccessThreshold = 3;

    private static readonly object SyncLock = new();

    /// <summary>
    /// Word, Excel and PowerPoint load the add-in in separate processes but share this library on disk, so a
    /// read-modify-write is serialized across processes (named mutex) as well as threads.
    /// </summary>
    private LibraryLock EnterLibraryLock() => new(this);

    private Mutex? _crossProcessGate;

    private Mutex CrossProcessGate => _crossProcessGate ??= new Mutex(false,
        "OfficeAiChat.ToolLibrary." + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(Path.GetFullPath(BaseDirectory).ToLowerInvariant())))[..16]);

    private readonly struct LibraryLock : IDisposable
    {
        private readonly OfficeToolLibraryStore _owner;
        private readonly bool _hasMutex;

        public LibraryLock(OfficeToolLibraryStore owner)
        {
            _owner = owner;
            Monitor.Enter(SyncLock);
            try
            {
                _hasMutex = owner.CrossProcessGate.WaitOne(TimeSpan.FromSeconds(30));
            }
            catch (AbandonedMutexException)
            {
                _hasMutex = true;
            }
        }

        public void Dispose()
        {
            if (_hasMutex)
            {
                try { _owner.CrossProcessGate.ReleaseMutex(); } catch (ApplicationException) { }
            }

            Monitor.Exit(SyncLock);
        }
    }
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true
    };

    private sealed class BundledSeedMarker
    {
        public int Version { get; set; }
    }

    [GeneratedRegex("^[a-z0-9][a-z0-9_-]{1,62}$", RegexOptions.Compiled)]
    private static partial Regex SafeIdRegex();

    [GeneratedRegex("[^a-z0-9_-]+", RegexOptions.Compiled)]
    private static partial Regex SlugSanitizerRegex();

    [GeneratedRegex("[^a-z0-9]+", RegexOptions.Compiled)]
    private static partial Regex TokenSplitRegex();

    public string BaseDirectory { get; }

    public OfficeToolLibraryStore(string? baseDirectory = null)
    {
        BaseDirectory = string.IsNullOrWhiteSpace(baseDirectory)
            ? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "OfficeAiChat",
                "tool-library")
            : baseDirectory;
    }

    public static string NormalizeToolId(string? rawIdOrName)
    {
        var ascii = StripDiacritics(rawIdOrName ?? string.Empty).Trim().ToLowerInvariant();
        var replaced = SlugSanitizerRegex().Replace(ascii, "-").Trim('-', '_');
        if (replaced.Length > 60)
        {
            replaced = replaced[..60].Trim('-', '_');
        }

        if (replaced.Length < 2)
        {
            replaced = "tool-" + Guid.NewGuid().ToString("N")[..8];
        }

        return replaced;
    }

    public static bool IsSafeToolId(string? toolId) =>
        !string.IsNullOrWhiteSpace(toolId) && SafeIdRegex().IsMatch(toolId);

    public static string ComputeSha256Hex(string? code)
    {
        var normalized = NormalizeLineEndings(code);
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes(normalized));
        return Convert.ToHexString(hash).ToLowerInvariant();
    }

    public static string AppFolder(OfficeAppType appType) => appType switch
    {
        OfficeAppType.Excel => "excel",
        OfficeAppType.PowerPoint => "powerpoint",
        _ => "word"
    };

    public string GetAppDirectory(OfficeAppType appType) => Path.Combine(BaseDirectory, AppFolder(appType));

    public List<SavedToolSummary> ListTools(OfficeAppType appType, bool includeDisabled = true)
    {
        using (EnterLibraryLock())
        {
            var appDir = GetAppDirectory(appType);
            if (!Directory.Exists(appDir))
            {
                return [];
            }

            var items = new List<SavedToolSummary>();
            foreach (var dir in Directory.GetDirectories(appDir))
            {
                var folderName = Path.GetFileName(dir);
                if (!IsSafeToolId(folderName)) continue;
                var summary = TryReadSummary(dir, appType);
                if (summary is null) continue;
                if (!includeDisabled && string.Equals(summary.Status, ToolLifecycleStatus.Disabled, StringComparison.Ordinal))
                {
                    continue;
                }

                items.Add(summary);
            }

            return items
                .OrderByDescending(GetStatusRank)
                .ThenByDescending(t => t.SuccessCount - (t.FailCount * 2))
                .ThenByDescending(t => t.SuccessCount)
                .ThenByDescending(t => t.LastUsedAtUtc ?? t.UpdatedAtUtc)
                .ToList();
        }
    }

    public List<SavedToolSummary> SearchTools(
        OfficeAppType appType,
        string? query,
        string? kind = null,
        bool includeDisabled = false,
        int maxResults = 12)
    {
        var all = ListTools(appType, includeDisabled);
        string? normalizedKind = string.IsNullOrWhiteSpace(kind) ? null : ToolExecutionKind.Normalize(kind);
        string[] tokens = TokenizeQuery(query);

        IEnumerable<SavedToolSummary> filtered = all.Where(t => t.IntegrityValid);
        if (normalizedKind is not null)
        {
            filtered = filtered.Where(t => string.Equals(t.Kind, normalizedKind, StringComparison.Ordinal));
        }

        int cap = Math.Max(1, maxResults);
        if (tokens.Length == 0)
        {
            return filtered
                .OrderByDescending(GetStatusRank)
                .ThenByDescending(t => t.SuccessCount)
                .Take(cap)
                .ToList();
        }

        var scored = new List<(SavedToolSummary Tool, int Score)>();
        foreach (var tool in filtered)
        {
            int matchScore = ScoreToolMatch(tool, tokens);
            if (matchScore <= 0) continue;
            int lifecycleBonus = GetStatusRank(tool) * 100 + Math.Min(tool.SuccessCount, 20) * 5 - Math.Min(tool.FailCount, 10) * 8;
            scored.Add((tool, matchScore + lifecycleBonus));
        }

        return scored
            .OrderByDescending(x => x.Score)
            .ThenByDescending(x => x.Tool.SuccessCount)
            .Take(cap)
            .Select(x => x.Tool)
            .ToList();
    }

    public SavedToolSummary SaveTool(OfficeAppType appType, SaveToolRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (string.IsNullOrWhiteSpace(request.Name)) throw new ArgumentException("Tool name is required.", nameof(request));
        if (string.IsNullOrWhiteSpace(request.Code)) throw new ArgumentException("Tool C# code is required.", nameof(request));
        if (string.IsNullOrWhiteSpace(request.ReuseRationale))
        {
            throw new ArgumentException("Reuse rationale is required before saving a tool.", nameof(request));
        }

        using (EnterLibraryLock())
        {
            var appDir = GetAppDirectory(appType);
            Directory.CreateDirectory(appDir);

            var normalizedCode = NormalizeLineEndings(request.Code);
            var sha256 = ComputeSha256Hex(normalizedCode);

            SavedToolMetadata? matchedExisting = null;
            foreach (var dir in Directory.GetDirectories(appDir))
            {
                var folderName = Path.GetFileName(dir);
                if (!IsSafeToolId(folderName)) continue;
                var candidate = TryReadMetadata(Path.Combine(dir, "metadata.json"));
                if (candidate is null) continue;

                bool sameId = !string.IsNullOrWhiteSpace(request.ToolId) &&
                    string.Equals(candidate.ToolId, request.ToolId.Trim(), StringComparison.OrdinalIgnoreCase);
                bool sameSha = string.Equals(candidate.Sha256, sha256, StringComparison.OrdinalIgnoreCase);
                bool sameExec = !string.IsNullOrWhiteSpace(request.SourceExecutionId) &&
                    string.Equals(candidate.SourceExecutionId, request.SourceExecutionId, StringComparison.Ordinal);

                if (sameId || sameSha || sameExec)
                {
                    matchedExisting = candidate;
                    if (sameId) break;
                }
            }

            string toolId = matchedExisting is not null
                ? matchedExisting.ToolId
                : (IsSafeToolId(request.ToolId)
                    ? request.ToolId!.Trim()
                    : NormalizeToolId(string.IsNullOrWhiteSpace(request.ToolId) ? request.Name : request.ToolId));

            var toolDir = Path.Combine(appDir, toolId);
            var metaPath = Path.Combine(toolDir, "metadata.json");
            var kind = ToolExecutionKind.Normalize(request.Kind);
            var scriptPath = Path.Combine(toolDir, ScriptFileName(kind));

            var existing = matchedExisting ?? TryReadMetadata(metaPath);
            var now = DateTimeOffset.UtcNow;

            // A new version never destroys the old one: it is kept under versions\ so it can be read back and restored.
            if (existing is not null && !string.Equals(existing.Sha256, sha256, StringComparison.OrdinalIgnoreCase))
            {
                ArchiveCurrentVersion(toolDir, existing);
            }

            string status;
            if (request.PinImmediately)
            {
                status = ToolLifecycleStatus.Pinned;
            }
            else if (request.SavedByUser)
            {
                status = existing is not null && existing.Status == ToolLifecycleStatus.Pinned
                    ? ToolLifecycleStatus.Pinned
                    : ToolLifecycleStatus.Verified;
            }
            else if (existing is not null &&
                     (existing.Status == ToolLifecycleStatus.Verified || existing.Status == ToolLifecycleStatus.Pinned))
            {
                status = existing.Status;
            }
            else
            {
                status = ToolLifecycleStatus.Candidate;
            }

            var meta = new SavedToolMetadata
            {
                ToolId = toolId,
                AppType = appType,
                Name = request.Name.Trim(),
                Description = (request.Description ?? string.Empty).Trim(),
                Tags = (request.Tags ?? [])
                    .Where(t => !string.IsNullOrWhiteSpace(t))
                    .Select(t => t.Trim().ToLowerInvariant())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList(),
                Kind = kind,
                BasedOnToolId = string.IsNullOrWhiteSpace(request.BasedOnToolId) ? existing?.BasedOnToolId : request.BasedOnToolId.Trim(),
                RelatedToolIds = (request.RelatedToolIds is { Count: > 0 } ? request.RelatedToolIds : existing?.RelatedToolIds ?? [])
                    .Where(IsSafeToolId)
                    .Where(id => !string.Equals(id, toolId, StringComparison.OrdinalIgnoreCase))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList(),
                ParametersSchema = request.ParametersSchema ?? [],
                SampleArgs = request.SampleArgs ?? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase),
                ReuseRationale = request.ReuseRationale.Trim(),
                Version = existing is not null ? existing.Version + 1 : 1,
                Status = status,
                UseCount = existing?.UseCount ?? 0,
                SuccessCount = existing?.SuccessCount ?? 0,
                FailCount = existing?.FailCount ?? 0,
                Sha256 = sha256,
                SourceExecutionId = request.SourceExecutionId ?? existing?.SourceExecutionId,
                SavedBy = request.SavedByUser ? "USER" : "AI",
                CreatedAtUtc = existing?.CreatedAtUtc ?? now,
                UpdatedAtUtc = now,
                LastUsedAtUtc = existing?.LastUsedAtUtc
            };

            Directory.CreateDirectory(toolDir);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(scriptPath, normalizedCode);
            DeleteOtherScriptFiles(toolDir, scriptPath);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(metaPath, JsonSerializer.Serialize(meta, JsonOptions));

            return ToSummary(meta, integrityValid: true);
        }
    }

    public ToolCodeReadResult TryReadToolCode(OfficeAppType appType, string toolId)
    {
        if (!IsSafeToolId(toolId))
        {
            return new ToolCodeReadResult(false, string.Empty, false);
        }

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            var metaPath = Path.Combine(toolDir, "metadata.json");
            var scriptPath = ScriptFile(toolDir);
            if (!File.Exists(metaPath) || !File.Exists(scriptPath))
            {
                return new ToolCodeReadResult(false, string.Empty, false);
            }

            var meta = TryReadMetadata(metaPath);
            if (meta is null)
            {
                return new ToolCodeReadResult(false, string.Empty, false);
            }

            var code = NormalizeLineEndings(File.ReadAllText(scriptPath, Encoding.UTF8));
            bool integrityValid = string.Equals(ComputeSha256Hex(code), meta.Sha256, StringComparison.OrdinalIgnoreCase);
            return new ToolCodeReadResult(true, code, integrityValid);
        }
    }

    public SavedToolLoadResult LoadForExecution(OfficeAppType appType, string toolId)
    {
        if (!IsSafeToolId(toolId))
        {
            return new SavedToolLoadResult
            {
                Ok = false,
                ErrorCode = "INVALID_TOOL_ID",
                ErrorMessage = $"Mã tool_id không hợp lệ: '{toolId}'."
            };
        }

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            var metaPath = Path.Combine(toolDir, "metadata.json");
            var scriptPath = ScriptFile(toolDir);

            if (!File.Exists(metaPath) || !File.Exists(scriptPath))
            {
                return new SavedToolLoadResult
                {
                    Ok = false,
                    ErrorCode = "TOOL_NOT_FOUND",
                    ErrorMessage = $"Không tìm thấy công cụ '{toolId}' cho {appType}."
                };
            }

            var meta = TryReadMetadata(metaPath);
            if (meta is null)
            {
                return new SavedToolLoadResult
                {
                    Ok = false,
                    ErrorCode = "TOOL_CORRUPTED",
                    ErrorMessage = $"Không đọc được metadata của công cụ '{toolId}'."
                };
            }

            if (string.Equals(meta.Status, ToolLifecycleStatus.Disabled, StringComparison.Ordinal))
            {
                return new SavedToolLoadResult
                {
                    Ok = false,
                    ErrorCode = "TOOL_DISABLED",
                    ErrorMessage = $"Công cụ '{toolId}' đang bị người dùng tắt."
                };
            }

            var rawCode = NormalizeLineEndings(File.ReadAllText(scriptPath, Encoding.UTF8));
            var actualHash = ComputeSha256Hex(rawCode);
            if (!string.Equals(actualHash, meta.Sha256, StringComparison.OrdinalIgnoreCase))
            {
                return new SavedToolLoadResult
                {
                    Ok = false,
                    ErrorCode = "TOOL_TAMPERED",
                    ErrorMessage = $"Phát hiện file script của công cụ '{toolId}' bị sửa đổi ngoài luồng (sai SHA-256)."
                };
            }

            return new SavedToolLoadResult
            {
                Ok = true,
                Metadata = meta,
                Code = rawCode
            };
        }
    }

    public SavedToolSummary? RecordRunOutcome(OfficeAppType appType, string toolId, bool ok)
    {
        if (!IsSafeToolId(toolId)) return null;

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            var metaPath = Path.Combine(toolDir, "metadata.json");
            var meta = TryReadMetadata(metaPath);
            if (meta is null) return null;

            var now = DateTimeOffset.UtcNow;
            meta.UseCount++;
            if (ok) meta.SuccessCount++;
            else meta.FailCount++;
            meta.LastUsedAtUtc = now;
            meta.UpdatedAtUtc = now;

            if (ok &&
                meta.Status == ToolLifecycleStatus.Candidate &&
                meta.SuccessCount >= AutoPromoteSuccessThreshold)
            {
                meta.Status = ToolLifecycleStatus.Verified;
            }

            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(metaPath, JsonSerializer.Serialize(meta, JsonOptions));
            bool integrity = ComputeSha256Hex(ReadFileOrEmpty(ScriptFile(toolDir))) == meta.Sha256;
            return ToSummary(meta, integrity);
        }
    }

    /// <summary>Adds <paramref name="relatedToolId"/> to the tool's "used together with" list (no new version).</summary>
    public bool AddRelatedTool(OfficeAppType appType, string toolId, string relatedToolId)
    {
        if (!IsSafeToolId(toolId) || !IsSafeToolId(relatedToolId) || string.Equals(toolId, relatedToolId, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        using (EnterLibraryLock())
        {
            var metaPath = Path.Combine(GetAppDirectory(appType), toolId, "metadata.json");
            var meta = TryReadMetadata(metaPath);
            if (meta is null) return false;
            if (meta.RelatedToolIds.Contains(relatedToolId, StringComparer.OrdinalIgnoreCase)) return true;

            meta.RelatedToolIds.Add(relatedToolId);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(metaPath, JsonSerializer.Serialize(meta, JsonOptions));
            return true;
        }
    }

    public SavedToolSummary? SetEnabled(OfficeAppType appType, string toolId, bool enabled)
    {
        if (!IsSafeToolId(toolId)) return null;

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            var metaPath = Path.Combine(toolDir, "metadata.json");
            var meta = TryReadMetadata(metaPath);
            if (meta is null) return null;

            meta.Status = enabled
                ? (meta.SavedBy == "USER" || meta.SuccessCount >= AutoPromoteSuccessThreshold
                    ? ToolLifecycleStatus.Verified
                    : ToolLifecycleStatus.Candidate)
                : ToolLifecycleStatus.Disabled;
            meta.UpdatedAtUtc = DateTimeOffset.UtcNow;

            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(metaPath, JsonSerializer.Serialize(meta, JsonOptions));
            bool integrity = ComputeSha256Hex(ReadFileOrEmpty(ScriptFile(toolDir))) == meta.Sha256;
            return ToSummary(meta, integrity);
        }
    }

    public bool DeleteTool(OfficeAppType appType, string toolId)
    {
        if (!IsSafeToolId(toolId)) return false;

        using (EnterLibraryLock())
        {
            var toolDir = Path.Combine(GetAppDirectory(appType), toolId);
            if (!Directory.Exists(toolDir))
            {
                return false;
            }

            Directory.Delete(toolDir, recursive: true);
            return true;
        }
    }

    public ExportedToolPackage ExportPackage(OfficeAppType appType, bool verifiedAndPinnedOnly = false)
    {
        using (EnterLibraryLock())
        {
            var pkg = new ExportedToolPackage
            {
                AppType = appType,
                ExportedAtUtc = DateTimeOffset.UtcNow
            };

            var appDir = GetAppDirectory(appType);
            if (!Directory.Exists(appDir))
            {
                return pkg;
            }

            foreach (var dir in Directory.GetDirectories(appDir))
            {
                var folderName = Path.GetFileName(dir);
                if (!IsSafeToolId(folderName)) continue;

                var metaPath = Path.Combine(dir, "metadata.json");
                var scriptPath = ScriptFile(dir);
                if (!File.Exists(metaPath) || !File.Exists(scriptPath)) continue;

                var meta = TryReadMetadata(metaPath);
                if (meta is null) continue;

                var code = NormalizeLineEndings(File.ReadAllText(scriptPath, Encoding.UTF8));
                if (!string.Equals(ComputeSha256Hex(code), meta.Sha256, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (verifiedAndPinnedOnly &&
                    meta.Status != ToolLifecycleStatus.Verified &&
                    meta.Status != ToolLifecycleStatus.Pinned)
                {
                    continue;
                }

                pkg.Tools.Add(new ExportedToolEntry { Metadata = meta, Code = code });
            }

            return pkg;
        }
    }

    public int ImportPackage(ExportedToolPackage package, bool overwriteExisting = false) =>
        ImportPackageDetailed(package, overwriteExisting).Imported;

    public ToolImportReport ImportPackageDetailed(ExportedToolPackage package, bool overwriteExisting = false)
    {
        ArgumentNullException.ThrowIfNull(package);
        int imported = 0;
        int skippedExisting = 0;
        int rejectedInvalid = 0;

        using (EnterLibraryLock())
        {
            var appDir = GetAppDirectory(package.AppType);
            Directory.CreateDirectory(appDir);

            foreach (var entry in package.Tools)
            {
                if (entry?.Metadata is null || !IsSafeToolId(entry.Metadata.ToolId) || string.IsNullOrWhiteSpace(entry.Code))
                {
                    rejectedInvalid++;
                    continue;
                }

                var code = NormalizeLineEndings(entry.Code);
                var actualSha = ComputeSha256Hex(code);
                if (!string.IsNullOrWhiteSpace(entry.Metadata.Sha256) &&
                    !string.Equals(entry.Metadata.Sha256, actualSha, StringComparison.OrdinalIgnoreCase))
                {
                    rejectedInvalid++;
                    continue;
                }

                var importKind = ToolExecutionKind.Normalize(entry.Metadata.Kind);

                // C# runs inside Office and must pass the script validator; Python only ever runs in the sandbox.
                if (importKind != ToolExecutionKind.PythonScript && !OfficeScriptSecurityValidator.Validate(code).IsValid)
                {
                    rejectedInvalid++;
                    continue;
                }

                var toolDir = Path.Combine(appDir, entry.Metadata.ToolId);
                var metaPath = Path.Combine(toolDir, "metadata.json");
                var scriptPath = Path.Combine(toolDir, ScriptFileName(importKind));
                if (!overwriteExisting && File.Exists(metaPath))
                {
                    skippedExisting++;
                    continue;
                }

                var meta = entry.Metadata;
                meta.AppType = package.AppType;
                meta.Sha256 = actualSha;
                meta.Kind = ToolExecutionKind.Normalize(meta.Kind);
                if (meta.Status is not (ToolLifecycleStatus.Candidate or ToolLifecycleStatus.Verified or ToolLifecycleStatus.Pinned or ToolLifecycleStatus.Disabled))
                {
                    meta.Status = ToolLifecycleStatus.Verified;
                }

                Directory.CreateDirectory(toolDir);
                OfficeAiChat.Core.IO.AtomicFile.WriteAllText(scriptPath, code);
                OfficeAiChat.Core.IO.AtomicFile.WriteAllText(metaPath, JsonSerializer.Serialize(meta, JsonOptions));
                imported++;
            }
        }

        return new ToolImportReport(imported, skippedExisting, rejectedInvalid);
    }

    public int SeedBundledToolsIfNeeded(
        int seedVersion,
        IReadOnlyList<(OfficeAppType AppType, SaveToolRequest Request)> seeds)
    {
        ArgumentNullException.ThrowIfNull(seeds);

        using (EnterLibraryLock())
        {
            var markerPath = Path.Combine(BaseDirectory, BundledSeedMarkerFileName);
            int currentVersion = 0;
            if (File.Exists(markerPath))
            {
                try
                {
                    var marker = JsonSerializer.Deserialize<BundledSeedMarker>(
                        File.ReadAllText(markerPath, Encoding.UTF8),
                        JsonOptions);
                    currentVersion = marker?.Version ?? 0;
                }
                catch
                {
                    currentVersion = 0;
                }
            }

            if (currentVersion >= seedVersion)
            {
                return 0;
            }

            int seeded = SeedMissingCore(seeds, filterApp: null);
            Directory.CreateDirectory(BaseDirectory);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(
                markerPath,
                JsonSerializer.Serialize(new BundledSeedMarker { Version = seedVersion }, JsonOptions));
            return seeded;
        }
    }

    public int SeedMissingTools(
        IReadOnlyList<(OfficeAppType AppType, SaveToolRequest Request)> seeds,
        OfficeAppType? filterApp = null)
    {
        ArgumentNullException.ThrowIfNull(seeds);
        using (EnterLibraryLock())
        {
            return SeedMissingCore(seeds, filterApp);
        }
    }

    private int SeedMissingCore(
        IReadOnlyList<(OfficeAppType AppType, SaveToolRequest Request)> seeds,
        OfficeAppType? filterApp)
    {
        int seeded = 0;
        foreach (var (appType, req) in seeds)
        {
            if (filterApp.HasValue && filterApp.Value != appType)
            {
                continue;
            }

            if (!IsSafeToolId(req.ToolId))
            {
                continue;
            }

            var metaPath = Path.Combine(GetAppDirectory(appType), req.ToolId!, "metadata.json");
            if (File.Exists(metaPath))
            {
                continue; // Never overwrite user customizations, disabled state, or counters.
            }

            SaveTool(appType, req);
            if (req.StartDisabled)
            {
                SetEnabled(appType, req.ToolId!, enabled: false);
            }
            seeded++;
        }

        return seeded;
    }

    public int SeedFromDirectory(string seedRootDirectory)
    {
        if (string.IsNullOrWhiteSpace(seedRootDirectory) || !Directory.Exists(seedRootDirectory))
        {
            return 0;
        }

        int seeded = 0;
        using (EnterLibraryLock())
        {
            foreach (var appType in Enum.GetValues<OfficeAppType>())
            {
                var seedAppDir = Path.Combine(seedRootDirectory, AppFolder(appType));
                if (!Directory.Exists(seedAppDir))
                {
                    continue;
                }

                var targetAppDir = GetAppDirectory(appType);
                Directory.CreateDirectory(targetAppDir);

                foreach (var srcDir in Directory.GetDirectories(seedAppDir))
                {
                    var toolId = Path.GetFileName(srcDir);
                    if (!IsSafeToolId(toolId)) continue;

                    var srcMetaPath = Path.Combine(srcDir, "metadata.json");
                    var srcScriptPath = ScriptFile(srcDir);
                    if (!File.Exists(srcMetaPath) || !File.Exists(srcScriptPath)) continue;

                    var destDir = Path.Combine(targetAppDir, toolId);
                    var destMetaPath = Path.Combine(destDir, "metadata.json");
                    if (File.Exists(destMetaPath))
                    {
                        continue; // Never overwrite user customizations or learned usage counters.
                    }

                    var meta = TryReadMetadata(srcMetaPath);
                    var code = NormalizeLineEndings(File.ReadAllText(srcScriptPath, Encoding.UTF8));
                    if (meta is null || string.IsNullOrWhiteSpace(code)) continue;
                    if (!string.Equals(ComputeSha256Hex(code), meta.Sha256, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    meta.ToolId = toolId;
                    meta.AppType = appType;
                    Directory.CreateDirectory(destDir);
                    OfficeAiChat.Core.IO.AtomicFile.WriteAllText(Path.Combine(destDir, ScriptFileName(ToolExecutionKind.Normalize(meta.Kind))), code);
                    OfficeAiChat.Core.IO.AtomicFile.WriteAllText(destMetaPath, JsonSerializer.Serialize(meta, JsonOptions));
                    seeded++;
                }
            }
        }

        return seeded;
    }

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

    /// <summary>File the code of a tool of this kind is stored in.</summary>
    public static string ScriptFileName(string kind) =>
        string.Equals(kind, ToolExecutionKind.PythonScript, StringComparison.Ordinal) ? "script.py" : "script.cs";

    /// <summary>The tool's code file: script.py for a Python tool, script.cs otherwise (and for tools saved before Python existed).</summary>
    private static string ScriptFile(string toolDir)
    {
        var python = Path.Combine(toolDir, "script.py");
        return File.Exists(python) ? python : Path.Combine(toolDir, "script.cs");
    }

    private static void DeleteOtherScriptFiles(string toolDir, string keep)
    {
        foreach (var name in new[] { "script.cs", "script.py" })
        {
            var path = Path.Combine(toolDir, name);
            if (!string.Equals(path, keep, StringComparison.OrdinalIgnoreCase) && File.Exists(path))
            {
                File.Delete(path);
            }
        }
    }

    private const int MaxKeptVersions = 20;

    private static void ArchiveCurrentVersion(string toolDir, SavedToolMetadata current)
    {
        var script = ScriptFile(toolDir);
        if (!File.Exists(script))
        {
            return;
        }

        var versionsDir = Path.Combine(toolDir, "versions");
        Directory.CreateDirectory(versionsDir);
        var stem = Path.Combine(versionsDir, $"v{current.Version}");
        File.Copy(script, stem + Path.GetExtension(script), overwrite: true);
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(stem + ".json", JsonSerializer.Serialize(current, JsonOptions));

        foreach (var old in new DirectoryInfo(versionsDir).GetFiles("v*.json")
                     .Select(f => (File: f, Number: int.TryParse(Path.GetFileNameWithoutExtension(f.Name)[1..], out var n) ? n : 0))
                     .OrderByDescending(x => x.Number)
                     .Skip(MaxKeptVersions))
        {
            foreach (var f in new DirectoryInfo(versionsDir).GetFiles($"v{old.Number}.*"))
            {
                try { f.Delete(); } catch { }
            }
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

    private static SavedToolSummary ToSummary(SavedToolMetadata m, bool integrityValid) => new()
    {
        BasedOnToolId = m.BasedOnToolId,
        RelatedToolIds = [.. m.RelatedToolIds],
        ToolId = m.ToolId,
        AppType = m.AppType,
        Name = m.Name,
        Description = m.Description,
        Tags = [.. m.Tags],
        Kind = m.Kind,
        ParametersSchema = [.. m.ParametersSchema],
        SampleArgs = new Dictionary<string, object?>(m.SampleArgs, StringComparer.OrdinalIgnoreCase),
        ReuseRationale = m.ReuseRationale,
        Version = m.Version,
        Status = m.Status,
        UseCount = m.UseCount,
        SuccessCount = m.SuccessCount,
        FailCount = m.FailCount,
        Sha256 = m.Sha256,
        SavedBy = m.SavedBy,
        UpdatedAtUtc = m.UpdatedAtUtc,
        LastUsedAtUtc = m.LastUsedAtUtc,
        IntegrityValid = integrityValid
    };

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

    private static string NormalizeLineEndings(string? text) =>
        (text ?? string.Empty).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');

    private static string ReadFileOrEmpty(string path) =>
        File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8) : string.Empty;
}
