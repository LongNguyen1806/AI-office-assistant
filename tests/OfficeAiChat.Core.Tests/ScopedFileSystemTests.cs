using System.Dynamic;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class ScopedFileSystemTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OacFs_" + Guid.NewGuid().ToString("N"));
    private readonly string _linked;

    public ScopedFileSystemTests()
    {
        _linked = Path.Combine(_root, "linked");
        Directory.CreateDirectory(_linked);
        File.WriteAllText(Path.Combine(_linked, "hop-dong.txt"), "bản gốc");
        File.WriteAllText(Path.Combine(_root, "outside.txt"), "không được đụng");
    }

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch { }
    }

    private string Linked(string relative) => Path.Combine(_linked, relative);

    [Fact]
    public void Overwrite_delete_and_move_keep_old_versions_and_undo_restores_everything()
    {
        var journal = new FileJournal();
        var fs = new ScopedFileSystem(_linked, journal);

        fs.WriteText("hop-dong.txt", "bản AI sửa");
        fs.WriteText(@"out\moi.csv", "a,b");
        fs.Move(@"out\moi.csv", "da-doi-ten.csv");
        var trash = fs.Delete("hop-dong.txt");

        Assert.False(File.Exists(Linked("hop-dong.txt")));
        Assert.True(File.Exists(trash));
        Assert.Contains(FileTrash.TrashFolderName, trash);
        Assert.Equal(4, journal.Count);

        Assert.Equal(4, journal.Revert(_linked));

        Assert.Equal("bản gốc", File.ReadAllText(Linked("hop-dong.txt")));
        Assert.False(File.Exists(Linked("da-doi-ten.csv")));
        Assert.False(File.Exists(Linked(@"out\moi.csv")));
        Assert.Equal("không được đụng", File.ReadAllText(Path.Combine(_root, "outside.txt")));
    }

    [Fact]
    public void Outside_the_folder_and_the_trash_itself_are_refused()
    {
        var fs = new ScopedFileSystem(_linked, new FileJournal());

        Assert.Throws<UnauthorizedAccessException>(() => fs.WriteText(@"..\outside.txt", "x"));
        Assert.Throws<UnauthorizedAccessException>(() => fs.Delete(Path.Combine(_root, "outside.txt")));
        Assert.Throws<UnauthorizedAccessException>(() => fs.WriteText("run.ps1", "x"));
        fs.Delete("hop-dong.txt");
        Assert.Throws<UnauthorizedAccessException>(() => fs.WriteText(@".office-ai-trash\x.txt", "x"));
        Assert.DoesNotContain(fs.List(), f => f.StartsWith(FileTrash.TrashFolderName, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Import_copies_a_sandbox_output_file_into_the_folder()
    {
        var sandboxOut = Path.Combine(_root, "sandbox-out");
        Directory.CreateDirectory(sandboxOut);
        File.WriteAllText(Path.Combine(sandboxOut, "chart.png"), "png-bytes");
        var journal = new FileJournal();

        var written = new ScopedFileSystem(_linked, journal).Import(Path.Combine(sandboxOut, "chart.png"), @"img\chart.png");

        Assert.Equal(Linked(@"img\chart.png"), written);
        Assert.Equal(FileChangeKind.Created, Assert.Single(journal.Changes).Kind);
    }

    [Fact]
    public async Task Mcp_file_tools_work_in_the_linked_folder_and_report_changes_for_undo()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Word);
        var tools = new OfficeMcpTools(adapter.Object);
        JsonObject A(params (string K, string V)[] kv) => new(kv.Select(p => KeyValuePair.Create(p.K, (JsonNode?)p.V)));
        McpTool T(string name) => tools.Tools.Single(t => t.Name == name);

        tools.SetTurnLinkedPath(_linked);
        tools.BeginTurn(null);
        var write = await T("office_fs_write").Handler(A(("path", "bao-cao.md"), ("content", "# Báo cáo")), default);
        var list = await T("office_fs_list").Handler(new JsonObject(), default);
        var read = await T("office_fs_read").Handler(A(("path", "bao-cao.md")), default);
        var outside = await T("office_fs_write").Handler(A(("path", @"..\outside.txt"), ("content", "x")), default);
        var delete = await T("office_fs_delete").Handler(A(("path", "hop-dong.txt")), default);
        var summary = tools.EndTurn();

        Assert.False(write.IsError, write.Text);
        Assert.Contains("bao-cao.md", list.Text);
        Assert.Contains("# Báo cáo", read.Text);
        Assert.True(outside.IsError);
        Assert.False(delete.IsError, delete.Text);
        Assert.Equal(2, summary.Files!.Count);

        summary.Files.Revert(_linked);
        Assert.False(File.Exists(Linked("bao-cao.md")));
        Assert.Equal("bản gốc", File.ReadAllText(Linked("hop-dong.txt")));
    }

    [Fact]
    public async Task Mcp_file_tools_without_a_linked_folder_explain_what_to_do()
    {
        var adapter = new Mock<IOfficeAdapter>();
        var tools = new OfficeMcpTools(adapter.Object);
        tools.SetTurnLinkedPath(null);
        tools.BeginTurn(null);

        var result = await tools.Tools.Single(t => t.Name == "office_fs_write").Handler(
            new JsonObject { ["path"] = "x.txt", ["content"] = "x" }, default);

        Assert.True(result.IsError);
        Assert.Contains("liên kết", result.Text);
    }

    [Fact]
    public void Script_SaveCopyAs_over_an_existing_file_keeps_the_previous_version_in_the_trash()
    {
        File.WriteAllText(Linked("bang.xlsx"), "phiên bản cũ");
        var calls = new List<string>();
        IDictionary<string, object?> doc = new ExpandoObject();
        doc["SaveCopyAs"] = new Action<object>(p => { calls.Add((string)p); File.WriteAllText((string)p, "phiên bản mới"); });
        var (script, error) = OfficeScriptRunner.ValidateAndCompile("doc.SaveCopyAs(\"bang.xlsx\");");
        Assert.True(script is not null, error);

        OfficeScriptRunner.ExecuteCompiled(script!, new OfficeScriptGlobals
        {
            app = new ExpandoObject(), doc = doc, selection = new ExpandoObject(), targetRange = new ExpandoObject(),
            Highlight = _ => { }, LinkedFolder = _linked
        }, TimeSpan.FromSeconds(10));

        var kept = Directory.GetFiles(Path.Combine(_linked, FileTrash.TrashFolderName), "bang.xlsx", SearchOption.AllDirectories);
        Assert.Equal("phiên bản cũ", File.ReadAllText(Assert.Single(kept)));
        Assert.Equal("phiên bản mới", File.ReadAllText(Linked("bang.xlsx")));
    }
}
