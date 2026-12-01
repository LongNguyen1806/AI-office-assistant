using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// The chat side of "original data needs approval": the adapter stops a script that touches original data
/// (OriginalDataGate pending, document unchanged); the tools ask the user, re-run on approval, tell the AI on refusal.
/// The adapter side is checked on real Excel (RealOfficeTests --app=original).
/// </summary>
[Collection("OriginalDataGate")] // static gate: these tests must not run in parallel with each other
public sealed class OriginalDataApprovalTests
{
    private static readonly OriginalDataFinding Finding = new("Excel", "Goc", "sửa dữ liệu hoặc định dạng gốc", "Dòng 1: `ws.Range[\"C2\"].Value2 = 99;`");

    /// <summary>An adapter whose script stops on original data unless the user's approval is active.</summary>
    private static (Mock<IOfficeAdapter> Adapter, List<bool> GrantedOnRuns) GuardedAdapter()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        var runs = new List<bool>();
        adapter.Setup(a => a.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .Returns(() =>
            {
                runs.Add(OriginalDataGate.IsGranted);
                if (OriginalDataGate.IsGranted)
                {
                    return Task.FromResult(new ScriptExecutionResult(true, null, "đã sửa C2"));
                }

                OriginalDataGate.SetPending(Finding);
                return Task.FromResult(new ScriptExecutionResult(false, "Cần người dùng duyệt: script sửa vào dữ liệu gốc."));
            });
        return (adapter, runs);
    }

    private static Task<McpToolResult> RunScript(OfficeMcpTools tools) =>
        tools.Tools.Single(t => t.Name == "office_run_script").Handler(new JsonObject { ["code"] = "ws.Range[\"C2\"].Value2 = 99;" }, default);

    [Fact]
    public async Task Approved_ReRunsWithTheGrant_AndTellsTheAgent()
    {
        var (adapter, runs) = GuardedAdapter();
        OriginalDataFinding? asked = null;
        var tools = new OfficeMcpTools(adapter.Object) { OriginalDataApprover = (f, _) => { asked = f; return Task.FromResult(true); } };
        tools.BeginTurn(null);

        var result = await RunScript(tools);

        Assert.False(result.IsError, result.Text);
        Assert.Equal(Finding, asked);
        Assert.Equal([false, true], runs);                 // stopped, asked, re-run with the grant
        Assert.False(OriginalDataGate.IsGranted);          // the grant ends with the call
        Assert.Contains("DUYỆT", result.Text);
    }

    [Fact]
    public async Task Refused_DoesNotReRun_AndTellsTheAgentToLeaveOriginalDataAlone()
    {
        var (adapter, runs) = GuardedAdapter();
        var tools = new OfficeMcpTools(adapter.Object) { OriginalDataApprover = (_, _) => Task.FromResult(false) };
        tools.BeginTurn(null);

        var result = await RunScript(tools);

        Assert.True(result.IsError);
        Assert.Equal([false], runs);
        Assert.Contains("KHÔNG duyệt", result.Text);
        Assert.Contains("Goc", result.Text);
    }

    [Fact]
    public async Task NoChatToAsk_CountsAsRefused()
    {
        var (adapter, runs) = GuardedAdapter();
        var tools = new OfficeMcpTools(adapter.Object);
        tools.BeginTurn(null);

        var result = await RunScript(tools);

        Assert.True(result.IsError);
        Assert.Equal([false], runs);
    }

    [Fact]
    public async Task ReplacingPinnedText_AsksFirst_AndRefusalLeavesItUntouched()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Word);
        var asked = 0;
        var tools = new OfficeMcpTools(adapter.Object) { OriginalDataApprover = (_, _) => { asked++; return Task.FromResult(false); } };
        tools.BeginTurn(new PinnedSelection("pin1", OfficeAppType.Word, "đoạn gốc", "Đoạn 3", 1));

        var result = await tools.Tools.Single(t => t.Name == "office_edit_text")
            .Handler(new JsonObject { ["action"] = "replace", ["text"] = "đoạn mới" }, default);

        Assert.Equal(1, asked);
        Assert.True(result.IsError);
        adapter.Verify(a => a.ReplacePinnedSelectionAsync(It.IsAny<string>(), It.IsAny<string>()), Times.Never);
    }

    [Fact]
    public async Task InsertingNewText_NeedsNoApproval()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Word);
        adapter.Setup(a => a.InsertAfterPinnedOrCursorAsync(It.IsAny<string?>(), It.IsAny<string>())).ReturnsAsync(true);
        var asked = 0;
        var tools = new OfficeMcpTools(adapter.Object) { OriginalDataApprover = (_, _) => { asked++; return Task.FromResult(false); } };
        tools.BeginTurn(null);

        var result = await tools.Tools.Single(t => t.Name == "office_edit_text")
            .Handler(new JsonObject { ["action"] = "insert", ["text"] = "đoạn mới" }, default);

        Assert.False(result.IsError, result.Text);
        Assert.Equal(0, asked);
    }
}

/// <summary>User choice: data the AI created counts as its own only within the same chat session.</summary>
public sealed class SessionOwnershipTests : IDisposable
{
    private readonly string _tempDir = Directory.CreateTempSubdirectory("officeai-own-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, recursive: true); } catch { }
    }

    [Fact]
    public void NewOrSwitchedSession_MakesEarlierAiDataOriginalAgain()
    {
        var office = new Mock<IOfficeAdapter>();
        office.SetupGet(x => x.AppType).Returns(OfficeAppType.Excel);
        office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\Bao cao.xlsx");
        var store = new OfficeAiChat.Core.Sessions.SessionManager(_tempDir);
        var ctrl = new OfficeAiChat.Core.Chat.ChatController(new Mock<OfficeAiChat.Core.Abstractions.IAgyClient>().Object, office.Object, store);
        var first = ctrl.ActiveSession.Id;
        office.Invocations.Clear();

        ctrl.StartNewSession();
        office.Verify(x => x.ResetSessionOwnership(), Times.Once);

        ctrl.SwitchToSession(first);
        office.Verify(x => x.ResetSessionOwnership(), Times.Exactly(2));

        ctrl.SwitchToSession(first); // same session again: nothing changes
        office.Verify(x => x.ResetSessionOwnership(), Times.Exactly(2));
    }
}
