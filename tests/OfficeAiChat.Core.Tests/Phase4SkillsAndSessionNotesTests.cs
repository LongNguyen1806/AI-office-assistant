using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.UI;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class Phase4SkillsAndSessionNotesTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatPhase4_" + Guid.NewGuid().ToString("N"));

    public Phase4SkillsAndSessionNotesTests()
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
    public void BundledOfficeSkills_All20Skills_HaveVietnameseNames_ValidFrontmatter_AndUnder24KB()
    {
        Assert.Equal(20, BundledOfficeSkills.All.Count);
        Assert.Equal(7, BundledOfficeSkills.All.Count(s => s.Tier == SkillTier.Core && s.DefaultEnabled));
        Assert.Equal(13, BundledOfficeSkills.All.Count(s => s.Tier == SkillTier.Optional && !s.DefaultEnabled));

        foreach (var skill in BundledOfficeSkills.All)
        {
            Assert.False(string.IsNullOrWhiteSpace(skill.DisplayNameVi), skill.SkillId);
            Assert.False(string.IsNullOrWhiteSpace(skill.SummaryVi), skill.SkillId);
            Assert.True(Encoding.UTF8.GetByteCount(skill.MarkdownContent) < 24_000, $"{skill.SkillId} exceeds 24KB");

            var (fmName, fmDesc) = OfficeSkillLibraryStore.TryParseFrontmatter(skill.MarkdownContent);
            Assert.Equal(skill.SkillId, fmName);
            Assert.False(string.IsNullOrWhiteSpace(fmDesc), $"{skill.SkillId} frontmatter missing description");
        }

        // Core craft skills must stay format-neutral and never impose ND30 or Wall-Street colors by default.
        var wordCraft = BundledOfficeSkills.GetRequiredContent("word-document-craft");
        Assert.DoesNotContain("Nghị định 30", wordCraft, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Times New Roman", wordCraft, StringComparison.OrdinalIgnoreCase);

        var excelCraft = BundledOfficeSkills.GetRequiredContent("excel-spreadsheet-craft");
        Assert.DoesNotContain("Wall-Street", excelCraft, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SkillLibraryStore_DisabledSkillsProduceZeroFiles_AndCustomSkillsPersistSafely()
    {
        var skillsDir = Path.Combine(_tempDir, "skills");
        var store = new OfficeSkillLibraryStore(skillsDir);

        var wordDefaults = store.BuildEnabledSkillWorkspaceFiles(OfficeAppType.Word);
        Assert.True(wordDefaults.ContainsKey(".agents/skills/word-advanced/SKILL.md"));
        Assert.True(wordDefaults.ContainsKey(".agents/skills/word-document-craft/SKILL.md"));
        Assert.True(wordDefaults.ContainsKey(".agents/skills/office-tool-authoring/SKILL.md"));
        Assert.False(wordDefaults.ContainsKey(".agents/skills/word-vn-admin-nd30/SKILL.md"));

        var fpBefore = OfficeSkillLibraryStore.ComputeWorkspaceFingerprint(wordDefaults);

        var enableRes = store.SetSkillEnabled("word-vn-admin-nd30", true);
        Assert.True(enableRes.Ok);

        // Reload from disk in a fresh store instance to confirm persistence.
        var reloadedStore = new OfficeSkillLibraryStore(skillsDir);
        var wordWithNd30 = reloadedStore.BuildEnabledSkillWorkspaceFiles(OfficeAppType.Word);
        Assert.True(wordWithNd30.ContainsKey(".agents/skills/word-vn-admin-nd30/SKILL.md"));
        Assert.NotEqual(fpBefore, OfficeSkillLibraryStore.ComputeWorkspaceFingerprint(wordWithNd30));

        // Toggling a core skill OFF removes it completely from workspace files.
        Assert.True(reloadedStore.SetSkillEnabled("word-document-craft", false).Ok);
        var afterDisable = reloadedStore.BuildEnabledSkillWorkspaceFiles(OfficeAppType.Word);
        Assert.False(afterDisable.ContainsKey(".agents/skills/word-document-craft/SKILL.md"));

        // Save custom skill without frontmatter -> store adds valid YAML frontmatter automatically.
        var customSave = reloadedStore.SaveCustomSkill(new SaveCustomSkillRequest
        {
            Scope = SkillScope.Word,
            DisplayName = "Chuẩn báo cáo nội bộ Vicons",
            Summary = "Áp dụng cho biên bản nội bộ công ty",
            Content = "# Internal Guideline\nUse Arial 11pt.",
            EnableImmediately = true
        });
        Assert.True(customSave.Ok);
        Assert.NotNull(customSave.Skill);
        var customId = customSave.Skill!.SkillId;

        var afterCustom = reloadedStore.BuildEnabledSkillWorkspaceFiles(OfficeAppType.Word);
        Assert.True(afterCustom.TryGetValue($".agents/skills/{customId}/SKILL.md", out var savedMd));
        Assert.StartsWith("---\nname:", savedMd!.Replace("\r\n", "\n"));

        // Reject deleting built-in skills; allow deleting custom skill.
        Assert.False(reloadedStore.DeleteCustomSkill("word-advanced").Ok);
        Assert.True(reloadedStore.DeleteCustomSkill(customId).Ok);
        Assert.False(reloadedStore.BuildEnabledSkillWorkspaceFiles(OfficeAppType.Word).ContainsKey($".agents/skills/{customId}/SKILL.md"));

        // Reject oversized custom skill above agy 24KB boundary.
        var tooBig = reloadedStore.SaveCustomSkill(new SaveCustomSkillRequest
        {
            Scope = SkillScope.Excel,
            DisplayName = "Too Big Skill",
            Content = new string('X', OfficeSkillLibraryStore.MaxSkillUtf8Bytes + 500)
        });
        Assert.False(tooBig.Ok);
    }

    [Fact]
    public void SessionManager_SessionNotes_SupportsSections_AndDeletesWithSession()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions");
        var mgr = new SessionManager(sessionsDir);
        var session = mgr.CreateNewSession(@"D:\Docs\HopDong.docx", OfficeAppType.Word);

        Assert.False(mgr.HasSessionNotes(session.Id));
        Assert.Equal(string.Empty, mgr.ReadSessionNotes(session.Id));

        var afterRules = mgr.WriteSessionNotes(session.Id, "- Font Arial 11pt\n- Giãn dòng 1.15", "rules");
        Assert.True(mgr.HasSessionNotes(session.Id));
        Assert.Contains("## 2. Quy tắc & Chuẩn định dạng áp dụng", afterRules);
        Assert.Contains("Font Arial 11pt", afterRules);

        var afterLog = mgr.WriteSessionNotes(session.Id, "Đã chuẩn hóa Mục 1", "changelog");
        Assert.Contains("Font Arial 11pt", afterLog);
        Assert.Contains("Đã chuẩn hóa Mục 1", afterLog);

        var notesFilesBefore = Directory.GetFiles(sessionsDir, "*.notes.md");
        Assert.Single(notesFilesBefore);

        Assert.True(mgr.DeleteSession(session.Id));
        Assert.Empty(Directory.GetFiles(sessionsDir, "*.notes.md"));
    }

    private sealed class RecordingAgentRunner : IAgentRunner
    {
        public List<AgentTurnRequest> Requests { get; } = [];

        public Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken)
        {
            Requests.Add(request);
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, "conv-p4-1"));
            onEvent?.Invoke(new AgentEvent(AgentEventKind.TextDelta, "OK"));
            return Task.FromResult(new AgentTurnResult("conv-p4-1", "OK", "end_turn", null, true));
        }

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    [Fact]
    public async Task OfficeMcpTools_AndChatController_SessionNotesMcp_ZeroPromptOverheadWhenEmpty_AndFingerprintTracksSkills()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        adapter.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Work\Finance.xlsx");
        adapter.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Sheet1: A1=1");

        // Invariant: without sessionStore, core MCP tool count stays 5 (no tool library).
        Assert.Equal(10, new OfficeMcpTools(adapter.Object).Tools.Count); // 5 Office + 5 file tools

        var sessionMgr = new SessionManager(Path.Combine(_tempDir, "sessions2"));
        var skillStore = new OfficeSkillLibraryStore(Path.Combine(_tempDir, "skills2"));
        var legacy = new Mock<IAgyClient>(MockBehavior.Strict);
        var ctrl = new ChatController(legacy.Object, adapter.Object, sessionMgr, skillLibrary: skillStore);

        string? callbackSid = null;
        string? callbackNotes = null;
        var tools = new OfficeMcpTools(
            adapter.Object,
            toolLibrary: null,
            sessionStore: sessionMgr,
            activeSessionIdProvider: () => ctrl.ActiveSession.Id,
            onSessionNotesUpdated: (sid, content) =>
            {
                callbackSid = sid;
                callbackNotes = content;
            });

        // 5 core + 2 session notes tools = 7 tools when toolLibrary is null.
        Assert.Equal(12, tools.Tools.Count); // 5 Office + 5 file + 2 session notes

        tools.BeginTurn(null);
        var updateTool = tools.Tools.Single(t => t.Name == "office_update_session_notes");
        var readTool = tools.Tools.Single(t => t.Name == "office_read_session_notes");

        var updateRes = await updateTool.Handler(
            new JsonObject { ["section"] = "constraints", ["content"] = "Không sửa sheet Data_Goc" },
            CancellationToken.None);
        Assert.False(updateRes.IsError);
        Assert.Equal(ctrl.ActiveSession.Id, callbackSid);
        Assert.Contains("Không sửa sheet Data_Goc", callbackNotes);

        var readRes = await readTool.Handler(new JsonObject(), CancellationToken.None);
        Assert.False(readRes.IsError);
        Assert.Contains("Không sửa sheet Data_Goc", readRes.Text);
        tools.EndTurn();

        // When prompt built without notes -> zero block; with notes -> injected.
        var emptyPrompt = PromptBuilder.Build("Test", null, null, false, "ctx", OfficeAppType.Excel);
        Assert.DoesNotContain("[GHI CHÚ & QUY TẮC PHIÊN LÀM VIỆC]", emptyPrompt);

        var runner = new RecordingAgentRunner();
        ctrl.UseAgent(runner, tools, () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "tok"));

        await ctrl.SendMessageWithAutoEditAsync("Turn 1");
        var fp1 = runner.Requests[0].WorkspaceFingerprint;
        Assert.Contains("[GHI CHÚ & QUY TẮC PHIÊN LÀM VIỆC]", runner.Requests[0].Prompt);
        Assert.Contains("Không sửa sheet Data_Goc", runner.Requests[0].Prompt);

        // Toggle optional skill ON -> next turn gets a different WorkspaceFingerprint so AgyAcpRunner reloads skills.
        Assert.True(skillStore.SetSkillEnabled("excel-financial-modeling", true).Ok);
        await ctrl.SendMessageWithAutoEditAsync("Turn 2");
        var fp2 = runner.Requests[1].WorkspaceFingerprint;
        Assert.False(string.IsNullOrWhiteSpace(fp1));
        Assert.NotEqual(fp1, fp2);
    }

    [Fact]
    public void UiIndexHtml_ContainsSkillsAndSessionNotesModals()
    {
        Assert.True(UiAssets.TryOpenAsset("assets/app.js", out var stream, out _) && stream is not null);
        using var reader = new StreamReader(stream);
        var js = reader.ReadToEnd();

        Assert.Contains("btnSkills", js, StringComparison.Ordinal);
        Assert.Contains("skillsModal", js, StringComparison.Ordinal);
        Assert.Contains("btnNotes", js, StringComparison.Ordinal);
        Assert.Contains("notesModal", js, StringComparison.Ordinal);
        Assert.Contains("toggleSkillEnabled", js, StringComparison.Ordinal);
        Assert.Contains("saveCustomSkill", js, StringComparison.Ordinal);
        Assert.Contains("importSkillFile", js, StringComparison.Ordinal);
        Assert.Contains("resetDefaultSkills", js, StringComparison.Ordinal);
        Assert.Contains("saveSessionNotes", js, StringComparison.Ordinal);
        Assert.Contains("sessionNotesUpdated", js, StringComparison.Ordinal);

        // Preserve Phase 3 decision: no manual tool-pinning UI controls.
        Assert.DoesNotContain("toggleToolPin", js, StringComparison.Ordinal);
    }
}
