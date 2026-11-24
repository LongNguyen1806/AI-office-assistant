using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;
using OfficeAiChat.Core.Tools;
using OfficeAiChat.UI;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class Phase3ToolLibraryUiAndSeedsTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatPhase3_" + Guid.NewGuid().ToString("N"));

    public Phase3ToolLibraryUiAndSeedsTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    [Fact]
    public void BundledOfficeToolSeeds_AllNineSeeds_PassSecurityValidationAndRealRoslynCompilation()
    {
        var seeds = BundledOfficeToolSeeds.GetAll();
        Assert.Equal(9, seeds.Count);
        Assert.Equal(3, seeds.Count(s => s.AppType == OfficeAppType.Word));
        Assert.Equal(3, seeds.Count(s => s.AppType == OfficeAppType.Excel));
        Assert.Equal(3, seeds.Count(s => s.AppType == OfficeAppType.PowerPoint));

        var uniqueIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (appType, req) in seeds)
        {
            Assert.True(OfficeToolLibraryStore.IsSafeToolId(req.ToolId), $"Unsafe seed id: {req.ToolId}");
            Assert.True(uniqueIds.Add(req.ToolId!), $"Duplicate seed id: {req.ToolId}");
            Assert.False(string.IsNullOrWhiteSpace(req.Name));
            Assert.False(string.IsNullOrWhiteSpace(req.Description));
            Assert.False(string.IsNullOrWhiteSpace(req.ReuseRationale));
            Assert.NotEmpty(req.Tags);
            Assert.True(req.SavedByUser);
            Assert.False(req.PinImmediately);

            var security = OfficeScriptSecurityValidator.Validate(req.Code);
            Assert.True(security.IsValid, $"{appType}/{req.ToolId} failed security validation: {security.ErrorMessage}");

            bool readOnly = req.Kind == ToolExecutionKind.ReadQuery;
            var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(req.Code, readOnlyQuery: readOnly);
            Assert.Null(compileError);
            Assert.NotNull(script);
        }
    }

    [Fact]
    public void BundledOfficeToolSeeds_SeedIfNeeded_IsIdempotent_NeverOverwrites_AndDoesNotResurrectDeleted()
    {
        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib"));

        int firstSeed = BundledOfficeToolSeeds.SeedIfNeeded(store);
        Assert.Equal(9, firstSeed);
        Assert.Equal(0, BundledOfficeToolSeeds.SeedIfNeeded(store));

        // Disabling a seeded tool and deleting another seeded tool:
        store.SetEnabled(OfficeAppType.Word, "word-format-nd30", enabled: false);
        Assert.True(store.DeleteTool(OfficeAppType.Word, "word-audit-structure"));
        Assert.True(store.DeleteTool(OfficeAppType.Excel, "excel-setup-print-a4"));

        // Marker prevents deleted seed tools from resurrecting automatically on restart.
        Assert.Equal(0, BundledOfficeToolSeeds.SeedIfNeeded(store));
        Assert.False(store.LoadForExecution(OfficeAppType.Word, "word-audit-structure").Ok);

        // Explicit restore for Word recovers ONLY deleted Word seed, without re-enabling/overwriting disabled one.
        int restoredWord = BundledOfficeToolSeeds.RestoreMissing(store, OfficeAppType.Word);
        Assert.Equal(1, restoredWord);
        Assert.True(store.LoadForExecution(OfficeAppType.Word, "word-audit-structure").Ok);
        Assert.Equal("TOOL_DISABLED", store.LoadForExecution(OfficeAppType.Word, "word-format-nd30").ErrorCode);
        Assert.False(store.LoadForExecution(OfficeAppType.Excel, "excel-setup-print-a4").Ok);
    }

    [Fact]
    public void OfficeToolLibraryStore_TryReadToolCode_ImportSecurityValidation_AndAutonomousCatalogDiscovery()
    {
        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib"));

        // Newly learned CANDIDATE tool (0 runs yet) must still appear in AI prompt catalog for autonomous reuse.
        var candidate = store.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "word-candidate-auto",
            Name = "Định dạng bảng phụ lục",
            Tags = ["phu-luc", "bang", "word"],
            Kind = ToolExecutionKind.WriteScript,
            ReuseRationale = "Tái sử dụng khi định dạng phụ lục",
            Code = "Print(wd!.InspectTables(doc));",
            SavedByUser = false
        });

        var (catalog, _) = store.BuildPromptCatalog(OfficeAppType.Word);
        Assert.Contains("word-candidate-auto", catalog);
        Assert.Contains("phu-luc", catalog);

        // Disabled tool still lets UI preview its code safely with IntegrityValid = true.
        store.SetEnabled(OfficeAppType.Word, candidate.ToolId, enabled: false);
        var disabledPreview = store.TryReadToolCode(OfficeAppType.Word, candidate.ToolId);
        Assert.True(disabledPreview.Found);
        Assert.True(disabledPreview.IntegrityValid);
        Assert.Contains("InspectTables", disabledPreview.Code);

        // Tampering script marks IntegrityValid = false without relaxing execution guard.
        var scriptPath = Path.Combine(store.GetAppDirectory(OfficeAppType.Word), candidate.ToolId, "script.cs");
        File.WriteAllText(scriptPath, "Print(\"tampered\");");
        var tamperedPreview = store.TryReadToolCode(OfficeAppType.Word, candidate.ToolId);
        Assert.True(tamperedPreview.Found);
        Assert.False(tamperedPreview.IntegrityValid);

        // ImportPackageDetailed rejects unsafe C# code even when SHA-256 matches, while keeping safe ones.
        const string unsafeCode = "Print(System.IO.File.ReadAllText(\"C:\\\\secret.txt\"));";
        const string safeCode = "Print(\"safe\");";
        var pkg = new ExportedToolPackage
        {
            AppType = OfficeAppType.Excel,
            Tools =
            [
                new ExportedToolEntry
                {
                    Metadata = new SavedToolMetadata
                    {
                        ToolId = "unsafe-import",
                        Name = "Unsafe",
                        Kind = ToolExecutionKind.ReadQuery,
                        ReuseRationale = "Attack",
                        Sha256 = OfficeToolLibraryStore.ComputeSha256Hex(unsafeCode)
                    },
                    Code = unsafeCode
                },
                new ExportedToolEntry
                {
                    Metadata = new SavedToolMetadata
                    {
                        ToolId = "safe-import",
                        Name = "Safe",
                        Kind = ToolExecutionKind.ReadQuery,
                        ReuseRationale = "Clean",
                        Sha256 = OfficeToolLibraryStore.ComputeSha256Hex(safeCode)
                    },
                    Code = safeCode
                }
            ]
        };

        var report = store.ImportPackageDetailed(pkg);
        Assert.Equal(1, report.Imported);
        Assert.Equal(0, report.SkippedExisting);
        Assert.Equal(1, report.RejectedInvalid);
        Assert.True(store.LoadForExecution(OfficeAppType.Excel, "safe-import").Ok);
        Assert.False(store.LoadForExecution(OfficeAppType.Excel, "unsafe-import").Ok);

        // Overflow catalog (>20 tools): higher-success tools rank first; remaining tools expose tag hints.
        for (int i = 1; i <= 24; i++)
        {
            var id = $"ppt-extra-{i:D2}";
            store.SaveTool(OfficeAppType.PowerPoint, new SaveToolRequest
            {
                ToolId = id,
                Name = $"Công cụ phụ trợ #{i}",
                Tags = i <= 4 ? [$"overflowtag{i}"] : ["slide"],
                Kind = ToolExecutionKind.ReadQuery,
                ReuseRationale = "Test overflow summary",
                Code = $"Print({i});",
                SavedByUser = true
            });
            if (i > 4)
            {
                store.RecordRunOutcome(OfficeAppType.PowerPoint, id, ok: true);
            }
        }

        var (pptCatalog, _) = store.BuildPromptCatalog(OfficeAppType.PowerPoint, maxListed: 20);
        Assert.Contains("+4 công cụ khác", pptCatalog);
        Assert.Contains("overflowtag", pptCatalog);
    }

    [Fact]
    public void UiIndexHtml_ContainsToolLibraryModal_WithoutManualPinControls()
    {
        Assert.True(UiAssets.TryOpenAsset("assets/app.js", out var stream, out _) && stream is not null);
        using var reader = new StreamReader(stream);
        var js = reader.ReadToEnd();

        Assert.Contains("btnTools", js, StringComparison.Ordinal);
        Assert.Contains("toolsModal", js, StringComparison.Ordinal);
        Assert.Contains("listTools", js, StringComparison.Ordinal);
        Assert.Contains("getToolCode", js, StringComparison.Ordinal);
        Assert.Contains("toggleToolEnabled", js, StringComparison.Ordinal);
        Assert.Contains("deleteTool", js, StringComparison.Ordinal);
        Assert.Contains("exportTools", js, StringComparison.Ordinal);
        Assert.Contains("importTools", js, StringComparison.Ordinal);
        Assert.Contains("restoreSeedTools", js, StringComparison.Ordinal);

        // User explicitly decided AI chooses tools autonomously without manual pinning in UI.
        Assert.DoesNotContain("toggleToolPin", js, StringComparison.Ordinal);
    }
}
