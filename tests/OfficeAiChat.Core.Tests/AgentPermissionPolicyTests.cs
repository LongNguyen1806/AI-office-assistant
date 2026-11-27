using System.Text.Json.Nodes;
using OfficeAiChat.Core.Acp;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class AgentPermissionPolicyTests
{
    private static readonly AgentPermissionScope Scope = new(
        LinkedDirectory: @"D:\Docs\DuAn",
        WorkspaceDirectory: @"C:\Users\u\AppData\Local\OfficeAiChat\agy-workspace\word",
        AgentDataDirectory: @"C:\Users\u\.gemini\officeai-agy");

    private static JsonObject Call(string kind, string name, JsonObject? rawInput = null, params string[] locations)
    {
        var call = new JsonObject { ["kind"] = kind, ["name"] = name, ["title"] = name };
        if (rawInput is not null) call["rawInput"] = rawInput;
        if (locations.Length > 0) call["locations"] = new JsonArray(locations.Select(l => (JsonNode)new JsonObject { ["path"] = l }).ToArray());
        return call;
    }

    [Fact]
    public void Shell_commands_are_refused_with_a_pointer_to_the_sandbox_tools()
    {
        var decision = AgentPermissionPolicy.Decide(
            Call("execute", "run_command", new JsonObject { ["CommandLine"] = "cmd /c del /s /q D:\\Docs" }), Scope);
        Assert.False(decision.Allow);
        Assert.Contains("office_run_python", decision.Reason);
    }

    [Theory]
    [InlineData("delete")]
    [InlineData("move")]
    public void Delete_and_move_are_refused(string kind)
    {
        Assert.False(AgentPermissionPolicy.Decide(Call(kind, "delete_file", null, @"D:\Docs\DuAn\a.docx"), Scope).Allow);
    }

    [Fact]
    public void Office_mcp_tools_are_always_allowed()
    {
        Assert.True(AgentPermissionPolicy.Decide(Call("other", "mcp_office_office_run_script"), Scope).Allow);
    }

    [Theory]
    [InlineData(@"D:\Docs\DuAn\data.csv", true)]
    [InlineData(@"C:\Users\u\.gemini\officeai-agy\brain\x\steps\12\media_0.png", true)]
    [InlineData(@".media\turn1\inspect_1_page_1.png", true)] // relative = agy cwd (workspace)
    [InlineData("file:///C:/Users/u/.gemini/officeai-agy/brain/x/media_0.png", true)]
    [InlineData(@"C:\Users\u\Documents\luong.xlsx", false)]
    [InlineData(@"D:\Docs\DuAn2\x.txt", false)]
    [InlineData(@"\\server\share\x.txt", false)]
    public void Reads_are_limited_to_the_linked_folder_workspace_and_agent_data(string path, bool allowed)
    {
        var decision = AgentPermissionPolicy.Decide(Call("read", "view_file", new JsonObject { ["AbsolutePath"] = path }), Scope);
        Assert.Equal(allowed, decision.Allow);
    }

    [Fact]
    public void Web_fetch_and_search_without_paths_are_allowed()
    {
        Assert.True(AgentPermissionPolicy.Decide(Call("fetch", "read_url_content", new JsonObject { ["Url"] = "https://nchmf.gov.vn" }), Scope).Allow);
        Assert.True(AgentPermissionPolicy.Decide(Call("search", "search_web", new JsonObject { ["query"] = "thời tiết" }), Scope).Allow);
    }

    [Theory]
    [InlineData(@"D:\Docs\DuAn\out\bao-cao.md", true)]
    [InlineData(@"C:\Users\u\AppData\Local\OfficeAiChat\agy-workspace\word\GEMINI.md", false)]
    [InlineData(@"C:\Windows\System32\drivers\etc\hosts", false)]
    public void Edits_only_inside_the_linked_folder_or_agent_scratch(string path, bool allowed)
    {
        var decision = AgentPermissionPolicy.Decide(Call("edit", "write_to_file", new JsonObject { ["TargetFile"] = path }), Scope);
        Assert.Equal(allowed, decision.Allow);
    }

    [Fact]
    public void Edit_without_a_known_path_and_unknown_kinds_are_refused()
    {
        Assert.False(AgentPermissionPolicy.Decide(Call("edit", "write_to_file"), Scope).Allow);
        Assert.False(AgentPermissionPolicy.Decide(Call("other", "browser_subagent"), Scope).Allow);
    }

    [Fact]
    public void Answer_picks_the_matching_option_id()
    {
        var parameters = new JsonObject
        {
            ["options"] = new JsonArray(
                new JsonObject { ["optionId"] = "allow", ["kind"] = "allow_once" },
                new JsonObject { ["optionId"] = "deny", ["kind"] = "reject_once" })
        };

        Assert.Equal("allow", AgentPermissionPolicy.Answer(parameters, new(true, ""))["outcome"]!["optionId"]!.GetValue<string>());
        Assert.Equal("deny", AgentPermissionPolicy.Answer(parameters, new(false, ""))["outcome"]!["optionId"]!.GetValue<string>());
    }

    [Fact]
    public void Agent_settings_file_forces_request_review_and_keeps_other_keys()
    {
        var dir = Path.Combine(Path.GetTempPath(), "OacAgy_" + Guid.NewGuid().ToString("N"));
        try
        {
            Directory.CreateDirectory(dir);
            File.WriteAllText(Path.Combine(dir, "settings.json"), "{ \"toolPermission\": \"always-proceed\", \"model\": \"x\" }");
            AgyAcpRunner.EnsureAgentSettings(dir);
            var json = JsonNode.Parse(File.ReadAllText(Path.Combine(dir, "settings.json")))!;
            Assert.Equal("request-review", json["toolPermission"]!.GetValue<string>());
            Assert.Equal("x", json["model"]!.GetValue<string>());
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }
}
