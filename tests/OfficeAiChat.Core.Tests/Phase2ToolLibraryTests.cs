using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.Core.Tools;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class Phase2ToolLibraryTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatLib_" + Guid.NewGuid().ToString("N"));

    public Phase2ToolLibraryTests()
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

    // ---------------------------------------------------------------- OfficeToolLibraryStore

    [Fact]
    public void OfficeToolLibraryStore_IsolatesApps_PromotesAfter3Runs_Deduplicates_AndDetectsTampering()
    {
        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib"));

        var aiTool = store.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            Name = "Thống kê bảng Word",
            Description = "Đếm và chuẩn hóa tất cả bảng",
            Tags = ["bảng", "thống kê"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema = [new ToolParameterSpec { Name = "fontSize", Type = "number", Description = "Cỡ chữ" }],
            SampleArgs = new Dictionary<string, object?> { ["fontSize"] = 12 },
            ReuseRationale = "Mọi báo cáo Word đều cần chuẩn hóa bảng biểu.",
            Code = "Print(ArgNumber(\"fontSize\", 11));",
            SourceExecutionId = "exec_001",
            SavedByUser = false
        });

        Assert.Equal(ToolLifecycleStatus.Candidate, aiTool.Status);
        Assert.Equal("AI", aiTool.SavedBy);
        Assert.True(aiTool.IntegrityValid);

        // App isolation: Word tool must never appear in Excel searches or listings.
        Assert.Empty(store.ListTools(OfficeAppType.Excel));
        Assert.Single(store.ListTools(OfficeAppType.Word));

        // Vietnamese diacritic-insensitive search
        var foundNoAccent = store.SearchTools(OfficeAppType.Word, "thong ke bang");
        Assert.Single(foundNoAccent);
        Assert.Equal(aiTool.ToolId, foundNoAccent[0].ToolId);

        // Auto-promote Candidate -> Verified on 3rd success
        store.RecordRunOutcome(OfficeAppType.Word, aiTool.ToolId, ok: true);
        var afterTwo = store.RecordRunOutcome(OfficeAppType.Word, aiTool.ToolId, ok: true);
        Assert.Equal(ToolLifecycleStatus.Candidate, afterTwo!.Status);
        var afterThree = store.RecordRunOutcome(OfficeAppType.Word, aiTool.ToolId, ok: true);
        Assert.Equal(ToolLifecycleStatus.Verified, afterThree!.Status);
        Assert.Equal(3, afterThree.SuccessCount);

        // User tool starts Verified; PinImmediately starts Pinned
        var pinned = store.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "pin-word-margins",
            Name = "Lề chuẩn Nghị định 30",
            ReuseRationale = "Dùng cho mọi công văn",
            Code = "wd.SetPageMarginsCm();",
            SavedByUser = true,
            PinImmediately = true
        });
        Assert.Equal(ToolLifecycleStatus.Pinned, pinned.Status);
        Assert.Equal("USER", pinned.SavedBy);

        // Zero-search catalog places PINNED ahead of VERIFIED and changes hash on updates
        var (catalog1, hash1) = store.BuildPromptCatalog(OfficeAppType.Word);
        Assert.Contains("pin-word-margins", catalog1);
        Assert.Contains(aiTool.ToolId, catalog1);
        Assert.True(catalog1.IndexOf("pin-word-margins", StringComparison.Ordinal) <
                    catalog1.IndexOf(aiTool.ToolId, StringComparison.Ordinal));

        // Deduplication by source_execution_id and sha256
        var updatedSameExec = store.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "other-slug",
            Name = "Thống kê bảng Word v2",
            Kind = ToolExecutionKind.WriteScript,
            ReuseRationale = "Cập nhật tham số",
            Code = "Print(ArgNumber(\"fontSize\", 13));",
            SourceExecutionId = "exec_001",
            SavedByUser = false
        });
        Assert.Equal(aiTool.ToolId, updatedSameExec.ToolId);
        Assert.Equal(2, updatedSameExec.Version);

        var sameSha = store.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "another-slug",
            Name = "Bản trùng SHA",
            Kind = ToolExecutionKind.WriteScript,
            ReuseRationale = "Trùng hash",
            Code = "Print(ArgNumber(\"fontSize\", 13));",
            SourceExecutionId = "exec_999",
            SavedByUser = false
        });
        Assert.Equal(aiTool.ToolId, sameSha.ToolId);
        Assert.Equal(3, sameSha.Version);

        var (_, hash2) = store.BuildPromptCatalog(OfficeAppType.Word);
        Assert.NotEqual(hash1, hash2);

        // Disable + SHA-256 Tamper detection
        store.SetEnabled(OfficeAppType.Word, aiTool.ToolId, enabled: false);
        var disabledLoad = store.LoadForExecution(OfficeAppType.Word, aiTool.ToolId);
        Assert.False(disabledLoad.Ok);
        Assert.Equal("TOOL_DISABLED", disabledLoad.ErrorCode);

        store.SetEnabled(OfficeAppType.Word, aiTool.ToolId, enabled: true);
        var scriptPath = Path.Combine(store.GetAppDirectory(OfficeAppType.Word), aiTool.ToolId, "script.cs");
        File.WriteAllText(scriptPath, "System.Diagnostics.Process.Start(\"calc\");");
        var tamperedLoad = store.LoadForExecution(OfficeAppType.Word, aiTool.ToolId);
        Assert.False(tamperedLoad.Ok);
        Assert.Equal("TOOL_TAMPERED", tamperedLoad.ErrorCode);
        Assert.DoesNotContain(store.SearchTools(OfficeAppType.Word, "bang"), t => t.ToolId == aiTool.ToolId);

        // Export / Import (reject tampered entry) + SeedFromDirectory (never overwrites existing)
        var exported = store.ExportPackage(OfficeAppType.Word, verifiedAndPinnedOnly: true);
        Assert.Single(exported.Tools);
        Assert.Equal("pin-word-margins", exported.Tools[0].Metadata.ToolId);

        var targetStore = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib2"));
        exported.Tools.Add(new ExportedToolEntry
        {
            Metadata = new SavedToolMetadata { ToolId = "tampered-pkg", Name = "Evil", Sha256 = "0000", ReuseRationale = "x" },
            Code = "Print(1);"
        });
        int imported = targetStore.ImportPackage(exported);
        Assert.Equal(1, imported);
        Assert.True(targetStore.LoadForExecution(OfficeAppType.Word, "pin-word-margins").Ok);

        // Seed directory contains both existing pin-word-margins (different code -> must NOT overwrite) and a new excel seed
        var seedRoot = Path.Combine(_tempDir, "seed");
        var seedStaging = new OfficeToolLibraryStore(seedRoot);
        seedStaging.SaveTool(OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "pin-word-margins",
            Name = "Overwritten?",
            ReuseRationale = "Seed",
            Code = "Print(\"SEED_OVERWRITE\");",
            SavedByUser = true
        });
        seedStaging.SaveTool(OfficeAppType.Excel, new SaveToolRequest
        {
            ToolId = "excel-audit",
            Name = "Kiểm toán workbook",
            Kind = ToolExecutionKind.ReadQuery,
            ReuseRationale = "Mặc định đóng gói",
            Code = "Print(xl.InspectSheetMetadata(doc));",
            SavedByUser = true
        });

        int seededCount = targetStore.SeedFromDirectory(seedRoot);
        Assert.Equal(1, seededCount);
        Assert.Equal("wd.SetPageMarginsCm();", targetStore.LoadForExecution(OfficeAppType.Word, "pin-word-margins").Code);
        Assert.True(targetStore.LoadForExecution(OfficeAppType.Excel, "excel-audit").Ok);
    }

    // ---------------------------------------------------------------- Args & 0ms Cache Reuse

    [Fact]
    public void OfficeScriptGlobals_ArgsHelpers_AndRoslynCacheHitAcrossDifferentArgs()
    {
        const string parameterizedScript = @"
            var title = ArgString(""title"", ""Default"");
            var size = ArgNumber(""size"", 10.5);
            var cols = ArgInt(""cols"", 2);
            var bold = ArgBool(""bold"", false);
            var tags = ArgStringArray(""tags"");
            Print($""{title}|{size}|{cols}|{bold}|{string.Join(',', tags)}"");
        ";

        var (script1, err1) = OfficeScriptRunner.ValidateAndCompile(parameterizedScript, readOnlyQuery: false);
        var (script2, err2) = OfficeScriptRunner.ValidateAndCompile(parameterizedScript, readOnlyQuery: false);
        Assert.NotNull(script1);
        Assert.Null(err1);
        Assert.Null(err2);
        Assert.Same(script1, script2); // Compiled once, reused for every invocation

        var log1 = new StringBuilder();
        var g1 = new OfficeScriptGlobals
        {
            app = new object(),
            doc = new object(),
            selection = new object(),
            targetRange = new object(),
            Highlight = _ => { },
            Print = o => log1.Append(o),
            args = OfficeScriptGlobals.NormalizeArgs(new Dictionary<string, object?>
            {
                ["title"] = "Báo cáo A",
                ["size"] = 13.5,
                ["cols"] = 4,
                ["bold"] = true,
                ["tags"] = new[] { "Q1", "2026" }
            })
        };
        OfficeScriptRunner.ExecuteCompiled(script1!, g1);
        Assert.Equal("Báo cáo A|13.5|4|True|Q1,2026", log1.ToString());

        var log2 = new StringBuilder();
        var g2 = new OfficeScriptGlobals
        {
            app = new object(),
            doc = new object(),
            selection = new object(),
            targetRange = new object(),
            Highlight = _ => { },
            Print = o => log2.Append(o),
            args = OfficeScriptGlobals.NormalizeArgs(new Dictionary<string, object?>
            {
                ["TITLE"] = "Báo cáo B",
                ["size"] = 11,
                ["bold"] = false
            })
        };
        OfficeScriptRunner.ExecuteCompiled(script2!, g2);
        Assert.Equal("Báo cáo B|11|2|False|", log2.ToString());
    }

    // ---------------------------------------------------------------- OfficeMcpTools Integration

    [Fact]
    public async Task OfficeMcpTools_WithToolLibrary_RunsSearchSaveExecuteAndEnforcesGuards()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        adapter.Setup(a => a.ExecuteOfficeScriptAsync("Print(ArgString(\"sheet\", \"S1\"));", null))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "OK_INIT"));

        var capturedArgs = new List<IReadOnlyDictionary<string, object?>?>();
        adapter.Setup(a => a.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>(), It.IsAny<IReadOnlyDictionary<string, object?>?>()))
            .Callback<string, string?, IReadOnlyDictionary<string, object?>?>((_, _, a) => capturedArgs.Add(a))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "OK_SAVED"));

        // Without store -> classic 5 tools
        var plainTools = new OfficeMcpTools(adapter.Object);
        Assert.Equal(10, plainTools.Tools.Count); // 5 Office + 5 file tools

        // With store -> 8 tools
        var store = new OfficeToolLibraryStore(_tempDir);
        var tools = new OfficeMcpTools(adapter.Object, store);
        Assert.Equal(14, tools.Tools.Count); // 5 Office + 5 file + 4 library (search, run, save, get)
        McpTool Tool(string name) => tools.Tools.Single(t => t.Name == name);

        tools.BeginTurn(null);

        // 1. Run script -> returns execution_id
        var runRes = await Tool("office_run_script").Handler(
            new JsonObject { ["code"] = "Print(ArgString(\"sheet\", \"S1\"));" },
            default);
        Assert.False(runRes.IsError);
        var execMarker = "[execution_id: ";
        var execStart = runRes.Text.IndexOf(execMarker, StringComparison.Ordinal);
        Assert.True(execStart >= 0);
        var execId = runRes.Text[(execStart + execMarker.Length)..].TrimEnd(']', '\r', '\n', ' ');
        Assert.StartsWith("exec_", execId);

        // 2. Save rejects fabricated source_execution_id & unsafe code
        var badExec = await Tool("office_save_reusable_tool").Handler(new JsonObject
        {
            ["name"] = "Bad",
            ["description"] = "Bad",
            ["kind"] = "write_script",
            ["code"] = "Print(ArgString(\"sheet\", \"S1\"));",
            ["reuse_rationale"] = "Reason",
            ["source_execution_id"] = "exec_fake_999"
        }, default);
        Assert.True(badExec.IsError);

        var badCode = await Tool("office_save_reusable_tool").Handler(new JsonObject
        {
            ["name"] = "Evil",
            ["description"] = "Evil",
            ["kind"] = "write_script",
            ["code"] = "Print(System.IO.File.ReadAllText(\"C:\\\\a.txt\"));",
            ["reuse_rationale"] = "Reason",
            ["source_execution_id"] = execId
        }, default);
        Assert.True(badCode.IsError);

        // 3. Save with real execution_id & safe parameterized code succeeds
        var savedOk = await Tool("office_save_reusable_tool").Handler(new JsonObject
        {
            ["tool_id"] = "format-sheet-pro",
            ["name"] = "Định dạng sheet chuẩn",
            ["description"] = "Format sheet theo tham số",
            ["kind"] = "write_script",
            ["code"] = "Print(ArgString(\"sheet\", \"S1\"));",
            ["reuse_rationale"] = "Dùng cho mọi báo cáo Excel hàng tuần",
            ["source_execution_id"] = execId,
            ["tags"] = new JsonArray("format", "sheet"),
            ["parameters_schema"] = new JsonArray
            {
                new JsonObject { ["name"] = "sheet", ["type"] = "string", ["description"] = "Tên sheet", ["required"] = true }
            }
        }, default);
        Assert.False(savedOk.IsError);
        Assert.Contains("format-sheet-pro", savedOk.Text);

        // 4. Search finds the saved tool
        var searchRes = await Tool("office_search_saved_tools").Handler(new JsonObject { ["query"] = "chuan format" }, default);
        Assert.False(searchRes.IsError);
        Assert.Contains("format-sheet-pro", searchRes.Text);

        // 5. Args are not keyword-scanned any more (they reach Office only through the guarded script, which asks the
        //    user where a value really becomes a formula); a value that merely names WEBSERVICE runs fine.
        var namedArgsRes = await Tool("office_run_saved_tool").Handler(new JsonObject
        {
            ["tool_id"] = "format-sheet-pro",
            ["args"] = new JsonObject { ["sheet"] = "Bảng tra WEBSERVICE" }
        }, default);
        Assert.False(namedArgsRes.IsError, namedArgsRes.Text);

        // 6. Run saved tool 3 times -> executes with parsed args, counts edits, and promotes to VERIFIED
        for (var i = 1; i <= 3; i++)
        {
            var execSaved = await Tool("office_run_saved_tool").Handler(new JsonObject
            {
                ["tool_id"] = "format-sheet-pro",
                ["args"] = new JsonObject { ["sheet"] = $"Data_{i}", ["cols"] = i + 2 }
            }, default);
            Assert.False(execSaved.IsError);
            if (i == 3)
            {
                Assert.Contains("VERIFIED", execSaved.Text);
            }
        }

        Assert.Equal(4, capturedArgs.Count); // step 5 + the 3 runs of step 6
        Assert.Equal("Bảng tra WEBSERVICE", capturedArgs[0]!["sheet"]);
        Assert.Equal("Data_3", capturedArgs[3]!["sheet"]);
        Assert.Equal(5, capturedArgs[3]!["cols"]);
        Assert.Equal(5, tools.EndTurn().EditCount); // 1 from office_run_script + 4 from office_run_saved_tool
    }

    // ---------------------------------------------------------------- Zero-Search Prompt Injection

    private sealed class CapturingAgentRunner : IAgentRunner
    {
        public List<string> CapturedPrompts { get; } = [];
        public Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken)
        {
            CapturedPrompts.Add(request.Prompt);
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, "acp-sess-1"));
            return Task.FromResult(new AgentTurnResult("Đã hoàn tất.", "acp-sess-1", "end_turn", null, false));
        }

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    [Fact]
    public async Task ChatController_InjectsZeroSearchCatalogOnlyOnFirstTurnAndCatalogChange_AndRulesStayUnder24KB()
    {
        var office = new Mock<IOfficeAdapter>();
        office.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        office.Setup(a => a.GetActiveDocumentPath()).Returns(@"D:\Docs\Report.xlsx");
        office.Setup(a => a.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Sheet1");

        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib"));
        var tools = new OfficeMcpTools(office.Object, store);
        var runner = new CapturingAgentRunner();
        var server = new McpHttpServer(OfficeMcpTools.ServerName, tools.Tools);
        await using var _ = server;

        var ctrl = new ChatController(
            new Mock<IAgyClient>().Object,
            office.Object,
            new SessionManager(Path.Combine(_tempDir, "sessions")));
        ctrl.UseAgent(runner, tools, () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "tok"));

        // Turn 1: injects empty catalog marker so AI skips searching
        await ctrl.SendMessageWithAutoEditAsync("Làm sạch bảng");
        Assert.Single(runner.CapturedPrompts);
        Assert.Contains("[KHO CÔNG CỤ ĐÃ LƯU", runner.CapturedPrompts[0]);

        // Turn 2: library unchanged -> does NOT repeat catalog
        await ctrl.SendMessageWithAutoEditAsync("Kiểm tra tiếp");
        Assert.Equal(2, runner.CapturedPrompts.Count);
        Assert.DoesNotContain("[KHO CÔNG CỤ ĐÃ LƯU", runner.CapturedPrompts[1]);

        // Add a VERIFIED tool -> Turn 3 automatically re-injects updated catalog with tool_id
        store.SaveTool(OfficeAppType.Excel, new SaveToolRequest
        {
            ToolId = "clean-finance-sheet",
            Name = "Làm sạch bảng tài chính",
            Kind = ToolExecutionKind.WriteScript,
            ReuseRationale = "Chuẩn hóa hàng tháng",
            Code = "Print(1);",
            SavedByUser = true
        });

        await ctrl.SendMessageWithAutoEditAsync("Chạy chuẩn hóa tháng mới");
        Assert.Equal(3, runner.CapturedPrompts.Count);
        Assert.Contains("[KHO CÔNG CỤ ĐÃ LƯU", runner.CapturedPrompts[2]);
        Assert.Contains("clean-finance-sheet", runner.CapturedPrompts[2]);

        Assert.Contains("chạy công cụ", ChatController.DescribeTool("office_run_saved_tool"));
        Assert.Contains("tìm trong kho", ChatController.DescribeTool("office_search_saved_tools"));
        Assert.Contains("lưu công cụ", ChatController.DescribeTool("office_save_reusable_tool"));

        foreach (var app in new[] { OfficeAppType.Word, OfficeAppType.Excel, OfficeAppType.PowerPoint })
        {
            foreach (var toolMode in new[] { false, true })
            {
                var rules = PromptBuilder.BuildRules(app, toolMode);
                Assert.True(Encoding.UTF8.GetByteCount(rules) < 24_000, $"{app} toolMode={toolMode} exceeded 24KB");
            }
        }
    }
}
