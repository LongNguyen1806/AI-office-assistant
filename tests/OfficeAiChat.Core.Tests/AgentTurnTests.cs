using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>ChatController in agent mode: one request = one agent turn that edits through the Office tools.</summary>
public sealed class AgentTurnTests : IDisposable
{
    private const string AcpSessionId = "1ebdd72f-8e16-4e88-8562-000000000001";
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatAgent_" + Guid.NewGuid().ToString("N"));
    private readonly Mock<IOfficeAdapter> _office = new();
    private readonly Mock<IAgyClient> _legacy = new(MockBehavior.Strict);

    public AgentTurnTests()
    {
        _office.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        _office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\Report.docx");
        _office.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Đoạn 1: AAA");
        _office.Setup(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "đã sửa 1 chỗ"));
        _office.Setup(x => x.UndoLastActionAsync()).ReturnsAsync(true);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    /// <summary>A fake agent that, like Gemini, calls the Office tools during its turn.</summary>
    private sealed class ScriptedAgent(OfficeMcpTools tools, int scriptCalls, string sessionId = AcpSessionId) : IAgentRunner
    {
        public List<AgentTurnRequest> Requests { get; } = [];

        public async Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken)
        {
            Requests.Add(request);
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, sessionId));
            var script = tools.Tools.Single(t => t.Name == "office_run_script");
            for (var i = 0; i < scriptCalls; i++)
            {
                onEvent?.Invoke(new AgentEvent(AgentEventKind.ToolStarted, "Run mcp_office_office_run_script"));
                var r = await script.Handler(new JsonObject { ["code"] = "doc.Content.Text = \"BBB\";" }, cancellationToken);
                Assert.False(r.IsError);
            }

            onEvent?.Invoke(new AgentEvent(AgentEventKind.TextDelta, "Đã sửa AAA thành BBB."));
            return new AgentTurnResult(sessionId, "Đã sửa AAA thành BBB.", "end_turn", new AgentUsage(100, 10, 50, 0, 160), request.SessionId is null);
        }

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private (ChatController Ctrl, ScriptedAgent Agent, SessionManager Store) Create(int scriptCalls)
    {
        var store = new SessionManager(_tempDir);
        var ctrl = new ChatController(_legacy.Object, _office.Object, store);
        var tools = new OfficeMcpTools(_office.Object);
        var agent = new ScriptedAgent(tools, scriptCalls);
        ctrl.UseAgent(agent, tools, () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "t"));
        return (ctrl, agent, store);
    }

    [Fact]
    public async Task OneRequest_RunsOneAgentTurn_AppliesTheEdit_AndShowsTheAgentsAnswer()
    {
        var (ctrl, agent, _) = Create(scriptCalls: 1);
        var statuses = new List<string>();

        var result = await ctrl.SendMessageWithAutoEditAsync("Sửa AAA thành BBB", onStatus: statuses.Add);

        Assert.Single(agent.Requests);
        Assert.True(result.AutoApplied);
        Assert.Equal("script", result.AppliedAction);
        Assert.Equal("Đã sửa AAA thành BBB.", result.ExplanationText);
        Assert.Contains("Đang sửa tài liệu…", statuses);
        Assert.Equal(string.Empty, statuses[^1]); // status cleared at the end
        _office.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Once);
    }

    [Fact]
    public async Task AgentRequest_UsesToolModeRules_AndTheShortPerTurnMessage()
    {
        var (ctrl, agent, _) = Create(scriptCalls: 0);

        await ctrl.SendMessageWithAutoEditAsync("Tóm tắt");

        var request = Assert.Single(agent.Requests);
        Assert.StartsWith("[Office AI · Word]", request.Prompt);
        Assert.EndsWith("Tóm tắt", request.Prompt);
        var rules = File.ReadAllText(Path.Combine(request.WorkspaceDirectory, "GEMINI.md"));
        Assert.Contains("office_run_script", rules);
        Assert.Contains("[LÀM VIỆC TRỰC TIẾP TRÊN TÀI LIỆU ĐANG MỞ", rules);
        Assert.DoesNotContain("QUY TẮC PHẢN HỒI BẮT BUỘC", rules);
        Assert.Equal("http://127.0.0.1:1/mcp", request.OfficeTools!.Url);
    }

    [Fact]
    public async Task NewAgentConversation_IsSavedAndRecordedRightAway()
    {
        var (ctrl, _, store) = Create(scriptCalls: 0);

        await ctrl.SendMessageWithAutoEditAsync("Xin chào");

        Assert.Equal(AcpSessionId, ctrl.ActiveSession.AgyConversationId);
        Assert.Equal(AcpSessionId, store.LoadSession(ctrl.ActiveSession.Id)?.AgyConversationId);
        var ledger = File.ReadAllLines(Path.Combine(_tempDir, SessionManager.LedgerFileName));
        Assert.Contains(AcpSessionId, ledger); // agy created it for this add-in: deleting the session deletes it
    }

    [Fact]
    public async Task Undo_RevertsEveryEditOfTheTurn()
    {
        var (ctrl, _, _) = Create(scriptCalls: 3);
        await ctrl.SendMessageWithAutoEditAsync("Định dạng lại cả tài liệu");

        var undone = await ctrl.UndoLastEditAsync();

        Assert.True(undone);
        _office.Verify(x => x.UndoLastActionAsync(), Times.Exactly(3));
    }

    [Fact]
    public async Task AgentThatCannotStart_FallsBackToTheTagFlow()
    {
        var store = new SessionManager(_tempDir);
        var legacy = new Mock<IAgyClient>();
        legacy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest _, CancellationToken _) => Reply("Câu trả lời dự phòng"));
        var ctrl = new ChatController(legacy.Object, _office.Object, store);
        var broken = new Mock<IAgentRunner>();
        broken.Setup(x => x.RunTurnAsync(It.IsAny<AgentTurnRequest>(), It.IsAny<Action<AgentEvent>?>(), It.IsAny<CancellationToken>()))
            .ThrowsAsync(new AgentUnavailableException("agy ACP không khởi động được"));
        ctrl.UseAgent(broken.Object, new OfficeMcpTools(_office.Object), () => new McpServerEndpoint("office", "u", "t"));

        var result = await ctrl.SendMessageWithAutoEditAsync("Xin chào");

        Assert.Equal("Câu trả lời dự phòng", result.ExplanationText);
        Assert.False(ctrl.AgentModeActive);
    }

    [Fact]
    public async Task AgentFailure_IsReportedToTheUser_NotSilentlyRetriedWithTags()
    {
        var store = new SessionManager(_tempDir);
        var ctrl = new ChatController(_legacy.Object, _office.Object, store);
        var failing = new Mock<IAgentRunner>();
        failing.Setup(x => x.RunTurnAsync(It.IsAny<AgentTurnRequest>(), It.IsAny<Action<AgentEvent>?>(), It.IsAny<CancellationToken>()))
            .ThrowsAsync(new InvalidOperationException("UNAVAILABLE (code 503): No capacity"));
        ctrl.UseAgent(failing.Object, new OfficeMcpTools(_office.Object), () => new McpServerEndpoint("office", "u", "t"));

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => ctrl.SendMessageWithAutoEditAsync("Sửa"));

        Assert.Contains("No capacity", ex.Message);
        Assert.True(ctrl.AgentModeActive);
    }

    [Theory]
    [InlineData("Run mcp_office_office_read_document", "Đang đọc tài liệu…")]
    [InlineData("Run mcp_office_office_query", "Đang tra cứu dữ liệu trong tài liệu…")]
    [InlineData("Run mcp_office_office_edit_text", "Đang ghi nội dung vào tài liệu…")]
    [InlineData("run_command: python read.py", "Đang dùng công cụ: run_command: python read.py")]
    public void ToolTitles_AreShownInPlainVietnamese(string title, string expected)
    {
        Assert.Equal(expected, ChatController.DescribeTool(title));
    }

    [Fact]
    public void ToolModeRules_FitAgyRuleLimit_AndKeepTheSafetyRules()
    {
        foreach (var app in new[] { OfficeAppType.Word, OfficeAppType.Excel, OfficeAppType.PowerPoint })
        {
            var rules = PromptBuilder.BuildRules(app, toolMode: true);
            Assert.Contains("[QUY TẮC AN TOÀN", rules);
            Assert.Contains("office_edit_text", rules);
            Assert.Contains("KHÔNG viết thẻ <office_edit>", rules);
            Assert.True(System.Text.Encoding.UTF8.GetByteCount(rules) < 24_000);
        }
    }

    private static async IAsyncEnumerable<AgyStreamEvent> Reply(string text)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, "conv-legacy", null, true);
    }
}
