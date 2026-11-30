using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.UI;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class ExecutionLogTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatExecLog_" + Guid.NewGuid().ToString("N"));

    public ExecutionLogTests()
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
    public void ExecutionLogSanitizer_TruncatesAndRedactsBase64Payloads()
    {
        var raw = "prefix data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg== suffix " +
                  new string('x', 300);

        var cleaned = ExecutionLogSanitizer.SanitizeDetail(raw, 120);

        Assert.NotNull(cleaned);
        Assert.DoesNotContain("iVBORw0KGgo", cleaned);
        Assert.Contains("[base64-image-omitted]", cleaned);
        Assert.Contains("… (đã cắt bớt)", cleaned);
    }

    [Fact]
    public async Task OfficeMcpTools_EmitsRunningThenSuccessOrError_WithSameStepIdAndSafePayloads()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        adapter.Setup(x => x.GetDocumentContextAsync(null)).ReturnsAsync(new string('A', 6000));
        adapter.Setup(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), null))
            .ReturnsAsync(new ScriptExecutionResult(false, "CS0103: The name 'foo' does not exist", null));
        adapter.Setup(x => x.ExtractVisualImageAsync("shape:1", It.IsAny<CancellationToken>()))
            .ReturnsAsync(new OfficeImagePayload("shape:1", "image/png", "VERYLONGBASE64DATA_SECRET_TOKEN_XYZ", "Chart 1", 320, 240, "Shape"));

        var tools = new OfficeMcpTools(adapter.Object);
        var logs = new List<ExecutionLogEntry>();
        tools.BeginTurn(null, mediaDirectory: null, onLog: logs.Add);

        var readTool = tools.Tools.Single(t => t.Name == "office_read_document");
        var scriptTool = tools.Tools.Single(t => t.Name == "office_run_script");
        var visualTool = tools.Tools.Single(t => t.Name == "office_inspect_visual");

        await readTool.Handler(new JsonObject(), CancellationToken.None);
        var scriptRes = await scriptTool.Handler(new JsonObject { ["code"] = "foo();" }, CancellationToken.None);
        var visualRes = await visualTool.Handler(new JsonObject { ["visual_id"] = "shape:1" }, CancellationToken.None);
        tools.EndTurn();

        Assert.True(scriptRes.IsError);
        Assert.False(visualRes.IsError);

        var readEntries = logs.Where(l => l.ToolName == "office_read_document").ToList();
        Assert.Equal(2, readEntries.Count);
        Assert.Equal(readEntries[0].Id, readEntries[1].Id);
        Assert.Equal(ExecutionLogLevel.Running, readEntries[0].Level);
        Assert.Equal(ExecutionLogLevel.Success, readEntries[1].Level);
        Assert.NotNull(readEntries[1].DurationMs);
        Assert.DoesNotContain("AAAAAA", readEntries[1].OutputDetail ?? string.Empty);
        Assert.Contains("ký tự", readEntries[1].OutputDetail ?? string.Empty);

        var scriptEntries = logs.Where(l => l.ToolName == "office_run_script").ToList();
        Assert.Equal(2, scriptEntries.Count);
        Assert.Equal(scriptEntries[0].Id, scriptEntries[1].Id);
        Assert.Equal(ExecutionLogLevel.Error, scriptEntries[1].Level);
        Assert.Equal("foo();", scriptEntries[1].InputDetail);
        Assert.Contains("CS0103", scriptEntries[1].OutputDetail ?? string.Empty);

        var visualEntries = logs.Where(l => l.ToolName == "office_inspect_visual").ToList();
        Assert.Equal(2, visualEntries.Count);
        Assert.Equal(ExecutionLogLevel.Success, visualEntries[1].Level);
        Assert.DoesNotContain("VERYLONGBASE64DATA", visualEntries[1].OutputDetail ?? string.Empty);
        Assert.Contains("Đã trích xuất 1 ảnh", visualEntries[1].OutputDetail ?? string.Empty);
    }

    private sealed class StubAgentRunner(OfficeMcpTools tools) : IAgentRunner
    {
        public async Task<AgentTurnResult> RunTurnAsync(
            AgentTurnRequest request,
            Action<AgentEvent>? onEvent,
            CancellationToken cancellationToken)
        {
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, "conv-log-test"));
            // Should NOT emit a duplicate agent_tool log because OfficeMcpTools logs office_read_document directly.
            onEvent?.Invoke(new AgentEvent(AgentEventKind.ToolStarted, "mcp_office_office_read_document"));
            var read = tools.Tools.Single(t => t.Name == "office_read_document");
            await read.Handler(new JsonObject(), cancellationToken);

            // External agent tool SHOULD emit an agent_tool log.
            onEvent?.Invoke(new AgentEvent(AgentEventKind.ToolStarted, "view_file D:\\docs\\notes.txt"));
            onEvent?.Invoke(new AgentEvent(AgentEventKind.Status, "⚠ Công cụ báo lỗi: view_file — file not found"));
            onEvent?.Invoke(new AgentEvent(AgentEventKind.TextDelta, "Hoàn tất."));

            return new AgentTurnResult(
                "conv-log-test",
                "Hoàn tất.",
                "end_turn",
                new AgentUsage(120, 25, 40, 0, 185),
                StartedNewSession: true);
        }

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    [Fact]
    public async Task ChatController_AgentTurn_LogsLifecycleAndDeduplicatesOfficeTools()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        adapter.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Work\Book1.xlsx");
        adapter.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Sheet1: A1=100");
        var legacy = new Mock<IAgyClient>(MockBehavior.Strict);
        var store = new SessionManager(_tempDir);
        var controller = new ChatController(legacy.Object, adapter.Object, store);
        var tools = new OfficeMcpTools(adapter.Object);
        var agent = new StubAgentRunner(tools);
        controller.UseAgent(agent, tools, () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "tok"));

        var logs = new List<ExecutionLogEntry>();
        var result = await controller.SendMessageWithAutoEditAsync(
            "Kiểm tra bảng",
            model: "gemini-3-flash",
            onLog: logs.Add);

        Assert.Equal("Hoàn tất.", result.FullResponse);
        Assert.Contains(logs, l => l.Category == ExecutionLogCategory.Turn && l.Level == ExecutionLogLevel.Info && l.Summary.Contains("Bắt đầu lượt"));
        Assert.Contains(logs, l => l.Category == ExecutionLogCategory.Turn && l.Level == ExecutionLogLevel.Success && l.OutputDetail!.Contains("total=185"));

        // office_read_document comes solely from OfficeMcpTools (running + success), never duplicated as agent_tool.
        Assert.Equal(2, logs.Count(l => l.ToolName == "office_read_document"));
        Assert.DoesNotContain(logs, l => l.ToolName == "agent_tool" && l.Summary.Contains("office_read_document", StringComparison.OrdinalIgnoreCase));

        // External tool + failed status update still logged.
        Assert.Single(logs, l => l.ToolName == "agent_tool" && l.Summary.Contains("view_file"));
        Assert.Single(logs, l => l.ToolName == "agent_status" && l.Level == ExecutionLogLevel.Warn && l.Summary.Contains("Công cụ báo lỗi"));
    }

    [Fact]
    public void UiIndexHtml_ContainsActivityLogCopyAndStreamingOptimizations()
    {
        Assert.True(UiAssets.TryOpenAsset("assets/app.js", out var jsStream, out _) && jsStream is not null);
        Assert.True(UiAssets.TryOpenAsset("assets/app.css", out var cssStream, out _) && cssStream is not null);
        using var jsReader = new StreamReader(jsStream);
        using var cssReader = new StreamReader(cssStream);
        var js = jsReader.ReadToEnd();
        var css = cssReader.ReadToEnd();

        Assert.Contains("btnLog", js, StringComparison.Ordinal);
        Assert.Contains("activityLogDrawer", js, StringComparison.Ordinal);
        Assert.Contains("btnCopyLogQuick", js, StringComparison.Ordinal);
        Assert.Contains("btnCopyLog", js, StringComparison.Ordinal);
        Assert.Contains("copyText", js, StringComparison.Ordinal);
        Assert.Contains("logEntry", js, StringComparison.Ordinal);
        Assert.Contains("copyResult", js, StringComparison.Ordinal);
        Assert.Contains("streamChunk", js, StringComparison.Ordinal);
        Assert.Contains("requestAnimationFrame", js, StringComparison.Ordinal);
        Assert.Contains("content-visibility", css, StringComparison.Ordinal);

        // Preserve Phase 3 decision: no manual pinning UI controls.
        Assert.DoesNotContain("toggleToolPin", js, StringComparison.Ordinal);
    }
}
