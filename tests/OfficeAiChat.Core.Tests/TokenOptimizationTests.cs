using System.Drawing;
using System.Drawing.Imaging;
using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public class TokenOptimizationTests
{
    private static string Png(int width, int height)
    {
        using var bmp = new Bitmap(width, height, PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            using var pen = new Pen(Color.DarkBlue, 3);
            g.DrawRectangle(pen, 4, 4, width - 8, height - 8);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return Convert.ToBase64String(ms.ToArray());
    }

    [Fact]
    public void Downscale_shrinks_long_edge_and_keeps_small_images_untouched()
    {
        var big = new OfficeImagePayload("page:1", "image/png", Png(1086, 1536), "Trang 1", 1086, 1536, "WordPageEnhMetaFile");
        var small = OfficeImageNormalizer.Downscale(big, 1024)!;
        Assert.Equal(1024, Math.Max(small.Width, small.Height));
        Assert.Equal("page:1", small.Id);
        Assert.Equal("WordPageEnhMetaFile", small.SourceKind);

        var tiny = new OfficeImagePayload("inline:1", "image/png", Png(300, 200), "Ảnh", 300, 200);
        Assert.Same(tiny, OfficeImageNormalizer.Downscale(tiny, 1024));
    }

    [Fact]
    public async Task InspectVisual_downscales_by_default_and_keeps_full_size_for_detail_high()
    {
        var payload = new OfficeImagePayload("page:1", "image/png", Png(1086, 1536), "Trang 1", 1086, 1536);
        var adapter = new Mock<IOfficeAdapter>();
        adapter.Setup(x => x.ExtractVisualImageAsync("page:1", It.IsAny<CancellationToken>())).ReturnsAsync(payload);
        var requested = new List<int>();
        var tools = new OfficeMcpTools(adapter.Object, imageResizer: (img, edge) =>
        {
            requested.Add(edge);
            return OfficeImageNormalizer.Downscale(img, edge);
        });
        tools.BeginTurn(null);
        var inspect = tools.Tools.Single(t => t.Name == "office_inspect_visual");

        var normal = await inspect.Handler(new JsonObject { ["visual_id"] = "page:1" }, default);
        Assert.Contains("1024", normal.Text);
        Assert.Equal([OfficeMcpTools.DefaultInspectLongEdgePx], requested);

        var high = await inspect.Handler(new JsonObject { ["visual_id"] = "page:1", ["detail"] = "high" }, default);
        Assert.Contains("1086x1536", high.Text);
        Assert.Single(requested);

        var required = inspect.InputSchema["required"]!.AsArray().Select(n => n!.GetValue<string>()).ToList();
        Assert.Equal(["visual_id"], required);
    }

    [Fact]
    public void Small_enabled_skills_are_inlined_into_rules_and_marked_as_loaded()
    {
        var files = PromptBuilder.BuildWorkspaceFiles(OfficeAppType.Word, toolMode: true);
        var rules = files["GEMINI.md"];

        Assert.Contains("[SKILL ĐÃ NẠP SẴN", rules);
        Assert.Contains("## Skill: word-document-craft", rules);
        Assert.DoesNotContain("\n---\nname:", rules); // frontmatter stripped
        Assert.True(Encoding.UTF8.GetByteCount(rules) <= PromptBuilder.InlineRulesByteBudget);
        Assert.True(files.ContainsKey(".agents/skills/word-document-craft/SKILL.md"));

        var fallbackRules = PromptBuilder.BuildWorkspaceFiles(OfficeAppType.Word, toolMode: false)["GEMINI.md"];
        Assert.DoesNotContain("[SKILL ĐÃ NẠP SẴN", fallbackRules);
    }

    [Fact]
    public void Oversized_skills_stay_on_demand()
    {
        var huge = "---\nname: huge\ndescription: x\n---\n" + new string('a', PromptBuilder.InlineSkillMaxChars + 10);
        var rules = PromptBuilder.AppendInlinedSkills("# rules", new Dictionary<string, string>
        {
            [".agents/skills/huge/SKILL.md"] = huge,
            [".agents/skills/small/SKILL.md"] = "---\nname: small\n---\nNội dung nhỏ."
        });

        Assert.Contains("## Skill: small", rules);
        Assert.Contains("Nội dung nhỏ.", rules);
        Assert.DoesNotContain("## Skill: huge", rules);
    }

    /// <summary>Fake agy: a request without a conversation id opens a new conversation (like the real runner).</summary>
    private sealed class ConversationRunner : IAgentRunner
    {
        private int _conversations;
        public List<AgentTurnRequest> Requests { get; } = [];
        public long CachedTokensPerTurn { get; set; }
        public int ToolStepsPerTurn { get; set; } = 3;
        public string ToolTitle { get; set; } = "office_query";

        public Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken)
        {
            Requests.Add(request);
            var id = request.SessionId ?? $"conv-{++_conversations}";
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, id));
            for (var i = 0; i < ToolStepsPerTurn; i++)
            {
                onEvent?.Invoke(new AgentEvent(AgentEventKind.ToolStarted, ToolTitle));
            }

            var usage = new AgentUsage(10_000, 500, CachedTokensPerTurn, 0, 10_000 + CachedTokensPerTurn);
            return Task.FromResult(new AgentTurnResult(id, $"Trả lời {Requests.Count}", "end_turn", usage, request.SessionId is null));
        }

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private static (ChatController Ctrl, ConversationRunner Runner, SessionManager Store) CreateAgentController(string dir, int compactTokens)
    {
        var office = new Mock<IOfficeAdapter>();
        office.SetupGet(a => a.AppType).Returns(OfficeAppType.Word);
        office.Setup(a => a.GetActiveDocumentPath()).Returns(@"D:\Docs\BaoCao.docx");
        office.Setup(a => a.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Tài liệu");
        var store = new SessionManager(Path.Combine(dir, "sessions"));
        var ctrl = new ChatController(new Mock<IAgyClient>().Object, office.Object, store,
            new AppSettings { AgentContextCompactTokens = compactTokens });
        var runner = new ConversationRunner();
        ctrl.UseAgent(runner, new OfficeMcpTools(office.Object), () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "tok"));
        return (ctrl, runner, store);
    }

    [Fact]
    public async Task Large_context_compacts_history_into_a_fresh_conversation_with_a_recap()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var (ctrl, runner, _) = CreateAgentController(dir, compactTokens: 50_000);

            runner.CachedTokensPerTurn = 30_000; // (10k + 30k) / 4 calls = 10k per call: keep the conversation
            await ctrl.SendMessageWithAutoEditAsync("Viết báo cáo thời tiết");
            await ctrl.SendMessageWithAutoEditAsync("Chỉnh lại heading");
            Assert.Equal("conv-1", runner.Requests[1].SessionId);
            Assert.DoesNotContain("[TÓM TẮT CÁC LƯỢT TRƯỚC", runner.Requests[1].Prompt);

            runner.CachedTokensPerTurn = 250_000; // (10k + 250k) / 4 = 65k per call > 50k: compact
            await ctrl.SendMessageWithAutoEditAsync("Thêm bảng số liệu");
            Assert.Null(ctrl.ActiveSession.AgyConversationId);

            runner.CachedTokensPerTurn = 20_000; // the fresh conversation is small again
            await ctrl.SendMessageWithAutoEditAsync("Kiểm tra lại");
            var fresh = runner.Requests[3];
            Assert.Null(fresh.SessionId);
            Assert.Contains("[TÓM TẮT CÁC LƯỢT TRƯỚC", fresh.Prompt);
            Assert.Contains("Người dùng: Thêm bảng số liệu", fresh.Prompt);
            Assert.Contains("Trợ lý: Trả lời 3", fresh.Prompt);
            Assert.Equal("conv-2", ctrl.ActiveSession.AgyConversationId);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public async Task Compaction_off_keeps_one_conversation()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var (ctrl, runner, _) = CreateAgentController(dir, compactTokens: 0);
            runner.CachedTokensPerTurn = 900_000;
            await ctrl.SendMessageWithAutoEditAsync("Một");
            await ctrl.SendMessageWithAutoEditAsync("Hai");
            Assert.Equal("conv-1", runner.Requests[1].SessionId);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public async Task Session_notes_are_sent_once_per_conversation_and_again_when_they_change()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var (ctrl, runner, store) = CreateAgentController(dir, compactTokens: 0);
            store.WriteSessionNotes(ctrl.ActiveSession.Id, "Font: Times New Roman", "rules");

            await ctrl.SendMessageWithAutoEditAsync("Một");
            await ctrl.SendMessageWithAutoEditAsync("Hai");
            store.WriteSessionNotes(ctrl.ActiveSession.Id, "Font: Arial", "rules");
            await ctrl.SendMessageWithAutoEditAsync("Ba");

            Assert.Contains("[GHI CHÚ & QUY TẮC PHIÊN LÀM VIỆC]", runner.Requests[0].Prompt);
            Assert.DoesNotContain("[GHI CHÚ & QUY TẮC PHIÊN LÀM VIỆC]", runner.Requests[1].Prompt);
            Assert.Contains("Arial", runner.Requests[2].Prompt);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public void Context_estimate_divides_sent_tokens_by_model_calls()
    {
        Assert.Equal(0, ChatController.EstimateContextPerModelCall(null, 3));
        Assert.Equal(44_724, ChatController.EstimateContextPerModelCall(new AgentUsage(21_206, 4_023, 202_415, 1_425, 227_644), 4));
    }

    [Fact]
    public void Word_rules_point_content_writing_to_InsertMarkdown_and_in_place_edits()
    {
        var rules = PromptBuilder.BuildRules(OfficeAppType.Word, toolMode: true);
        Assert.Contains("wd.InsertMarkdown(md", rules);
        Assert.Contains("SỬA TẠI CHỖ", rules);
        Assert.Contains("DỮ LIỆU LỚN", rules);
        Assert.Contains("wd.InsertMarkdown(", PromptBuilder.WordToolkitReference);
    }

    // ---- Session notes as the agent's working memory ----

    [Fact]
    public async Task Every_turn_is_logged_into_the_notes_by_the_app()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var (ctrl, _, store) = CreateAgentController(dir, compactTokens: 0);
            await ctrl.SendMessageWithAutoEditAsync("Viết báo cáo thời tiết");
            await ctrl.SendMessageWithAutoEditAsync("Chỉnh lại heading");

            var notes = store.ReadSessionNotes(ctrl.ActiveSession.Id);
            Assert.Contains("YC: Viết báo cáo thời tiết → Trả lời 1", notes);
            Assert.Contains("YC: Chỉnh lại heading → Trả lời 2", notes);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public async Task Reading_outside_sources_without_notes_reminds_the_next_turn_and_defers_compaction_once()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var (ctrl, runner, _) = CreateAgentController(dir, compactTokens: 50_000);
            runner.ToolTitle = "web_search";
            runner.CachedTokensPerTurn = 250_000; // over the threshold

            await ctrl.SendMessageWithAutoEditAsync("Tìm số liệu thời tiết");
            Assert.Equal("conv-1", ctrl.ActiveSession.AgyConversationId); // compaction waits: findings not yet in notes

            await ctrl.SendMessageWithAutoEditAsync("Viết báo cáo");
            Assert.Contains("[NHẮC GHI CHÚ]", runner.Requests[1].Prompt);
            Assert.Equal("conv-1", runner.Requests[1].SessionId);
            Assert.Null(ctrl.ActiveSession.AgyConversationId); // deferred only once

            runner.ToolTitle = "office_update_session_notes: sources";
            await ctrl.SendMessageWithAutoEditAsync("Kiểm tra lại");
            runner.ToolTitle = "office_query";
            await ctrl.SendMessageWithAutoEditAsync("Thêm bảng");
            Assert.DoesNotContain("[NHẮC GHI CHÚ]", runner.Requests[3].Prompt);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public void Notes_sections_append_by_default_and_replace_on_request()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var store = new SessionManager(Path.Combine(dir, "sessions"));
            store.WriteSessionNotes("s1", "- File A: 12 sheet, tổng 5.400 tấn", "sources", replaceSection: false);
            var notes = store.WriteSessionNotes("s1", "- Web: nhiệt độ TB 28°C", "sources", replaceSection: false);
            Assert.Contains("File A", notes);
            Assert.Contains("Web: nhiệt độ", notes);

            notes = store.WriteSessionNotes("s1", "- Gộp: A + web", "sources", replaceSection: true);
            Assert.DoesNotContain("File A", notes);
            Assert.Contains("Gộp: A + web", notes);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public void Notes_over_the_limit_drop_the_oldest_log_entries_and_keep_sources_and_the_newest_entries()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacTok_" + Guid.NewGuid().ToString("N"));
        try
        {
            var store = new SessionManager(Path.Combine(dir, "sessions"));
            store.WriteSessionNotes("s1", "- Nguồn quan trọng", "sources", replaceSection: false);
            string notes = string.Empty;
            for (var i = 1; i <= 60; i++)
            {
                notes = store.WriteSessionNotes("s1", $"Lượt {i:D2} " + new string('x', 400), "changelog");
            }

            Assert.True(notes.Length <= SessionManager.MaxSessionNotesChars);
            Assert.Contains("- Nguồn quan trọng", notes);
            Assert.Contains("Lượt 60", notes);
            Assert.DoesNotContain("Lượt 01", notes);
            Assert.True(notes.Split('\n').Count(l => l.Contains("Lượt ")) <= SessionManager.MaxChangelogEntries);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    [Fact]
    public void Rules_make_recording_findings_in_the_notes_mandatory()
    {
        var rules = PromptBuilder.BuildRules(OfficeAppType.Excel, toolMode: true);
        Assert.Contains("[GHI CHÚ PHIÊN — BẮT BUỘC]", rules);
        Assert.Contains("section=\"sources\"", rules);
        Assert.Contains("section=\"rules\"", rules);
    }

    [Fact]
    public void Long_text_files_are_read_in_windows_that_say_where_to_continue()
    {
        var text = new string('a', 25_000) + new string('b', 5_000);

        Assert.Equal("ngắn", OfficeMcpTools.SliceFileText("ngắn", 0, 20_000));

        var first = OfficeMcpTools.SliceFileText(text, 0, 20_000);
        Assert.StartsWith("(ký tự 0–20,000 / 30,000)", first.Replace('.', ','));
        Assert.Contains("offset=20000", first);

        var second = OfficeMcpTools.SliceFileText(text, 20_000, 20_000);
        Assert.Contains(new string('b', 5_000), second);
        Assert.EndsWith("(hết file)", second);

        Assert.Contains("vượt cuối file", OfficeMcpTools.SliceFileText(text, 40_000, 20_000));
    }

    [Theory]
    [InlineData("web_search: thời tiết Hà Nội", true)]
    [InlineData("read_url_content https://example.com", true)]
    [InlineData("office_fs_read: data.csv", true)]
    [InlineData("office_run_python", true)]
    [InlineData("view_file .agents/skills/word-advanced/SKILL.md", false)]
    [InlineData("office_query", false)]
    [InlineData("office_run_script", false)]
    public void Outside_source_tools_are_recognised(string title, bool expected) =>
        Assert.Equal(expected, ChatController.IsOutsideSourceTool(title));
}
