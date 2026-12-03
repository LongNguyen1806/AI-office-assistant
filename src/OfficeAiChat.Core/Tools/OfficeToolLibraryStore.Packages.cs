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
    private const string BundledSeedMarkerFileName = ".bundled-seed-version.json";

    private sealed class BundledSeedMarker
    {
        public int Version { get; set; }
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
}
