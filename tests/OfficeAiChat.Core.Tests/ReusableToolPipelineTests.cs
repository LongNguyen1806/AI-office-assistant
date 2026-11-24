using System.Diagnostics;
using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Sandbox;
using OfficeAiChat.Core.Scripting;
using OfficeAiChat.Core.Tools;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Python → file → script data hand-off (no retyping), and reusable tools: Python tools, reading a saved tool's
/// code to adapt it, versions kept on update, variants and "used together" links.
/// </summary>
public sealed class ReusableToolPipelineTests : IDisposable
{
    private readonly string _tempDir = Directory.CreateTempSubdirectory("officeai-reuse-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, recursive: true); } catch { }
    }

    private sealed class FakeSandbox : ISandboxRunner
    {
        public List<SandboxRunRequest> Requests { get; } = [];
        public int ExitCode { get; set; }

        public bool IsAvailable(SandboxKind kind, out string? reason)
        {
            reason = null;
            return true;
        }

        public Task<SandboxRunResult> RunAsync(SandboxRunRequest request, CancellationToken cancellationToken)
        {
            Requests.Add(request);
            return Task.FromResult(new SandboxRunResult(ExitCode, "rows=3", ExitCode == 0 ? string.Empty : "boom", false, ["bang.csv"]));
        }

        public IReadOnlyCollection<string>? PythonImports => ["pdfplumber", "pandas"];
    }

    private static string ExecId(McpToolResult result)
    {
        const string marker = "[execution_id: ";
        var at = result.Text.IndexOf(marker, StringComparison.Ordinal);
        Assert.True(at >= 0, result.Text);
        return result.Text[(at + marker.Length)..].Split(']')[0];
    }

    private static string ArgsJsonInWrapper(string wrapped)
    {
        var b64 = wrapped.Split("ARGS = __json.loads(__b64.b64decode(\"")[1].Split('"')[0];
        return Encoding.UTF8.GetString(Convert.FromBase64String(b64));
    }

    // ---------------------------------------------------------------- D: Python output read by scripts

    [Fact]
    public void ReadTable_Csv_KeepsCodesAsText_AndNumbersAsNumbers()
    {
        File.WriteAllText(Path.Combine(_tempDir, "bang.csv"), "Mã,Tên,Số lượng\n001,\"Thép, cuộn\",12\n002,\"Ống \"\"D50\"\"\",3.5\n", new UTF8Encoding(true));
        var grid = SandboxFileAccess.ReadTable(_tempDir, "bang.csv");

        Assert.Equal(3, grid.GetLength(0));
        Assert.Equal("Mã", grid[0, 0]);
        Assert.Equal("001", grid[1, 0]);          // a code stays text
        Assert.Equal("Thép, cuộn", grid[1, 1]);   // quoted comma
        Assert.Equal(12d, grid[1, 2]);
        Assert.Equal("Ống \"D50\"", grid[2, 1]);  // escaped quote
        Assert.Equal(3.5d, grid[2, 2]);
    }

    [Fact]
    public void ReadTable_Json_ObjectsAndNamedTables()
    {
        File.WriteAllText(Path.Combine(_tempDir, "data.json"),
            "{\"nhan_luc\": [{\"to\": \"Cốp pha\", \"so\": 12}, {\"to\": \"Cốt thép\", \"so\": 9, \"ghi_chu\": null}], \"thiet_bi\": [[\"Tên\", \"SL\"], [\"Cẩu\", 2]]}");

        var people = SandboxFileAccess.ReadTable(_tempDir, "data.json", "nhan_luc");
        Assert.Equal(new object?[] { "to", "so", "ghi_chu" }, new[] { people[0, 0], people[0, 1], people[0, 2] });
        Assert.Equal(9d, people[2, 1]);
        Assert.Null(people[1, 2]);

        var rows = SandboxFileAccess.ReadRows(_tempDir, "data.json", "thiet_bi");
        Assert.Equal(["Cẩu", "2"], rows[1]);

        var noKey = Assert.Throws<InvalidOperationException>(() => SandboxFileAccess.ReadTable(_tempDir, "data.json"));
        Assert.Contains("nhan_luc, thiet_bi", noKey.Message);
    }

    [Fact]
    public void ReadSandbox_StaysInsideOutputDir_AndNamesWhatExists()
    {
        File.WriteAllText(Path.Combine(_tempDir, "a.csv"), "x\n1\n");
        Assert.Throws<UnauthorizedAccessException>(() => SandboxFileAccess.ReadText(_tempDir, "..\\secret.txt"));
        var missing = Assert.Throws<FileNotFoundException>(() => SandboxFileAccess.ReadText(_tempDir, "b.csv"));
        Assert.Contains("a.csv", missing.Message);
        Assert.Throws<InvalidOperationException>(() => SandboxFileAccess.ReadText(null, "a.csv"));
        Assert.Equal(["a.csv"], SandboxFileAccess.List(_tempDir));
    }

    [Fact]
    public void SandboxOutputFolder_IsGivenToTheAdapter()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        adapter.SetupProperty(a => a.SandboxOutputFolder);
        _ = new OfficeMcpTools(adapter.Object, sandbox: new FakeSandbox());
        Assert.EndsWith(Path.DirectorySeparatorChar + "out", adapter.Object.SandboxOutputFolder);
    }

    // ---------------------------------------------------------------- ARGS for Python

    private static string? BundledPython()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(dir.FullName, "artifacts", "python", "python.exe");
            if (File.Exists(candidate)) return candidate;
        }

        return null;
    }

    [Fact]
    public void PythonArgsWrapper_RunsAnyFirstLine_AndKeepsTracebackLines()
    {
        var python = BundledPython();
        if (python is null) return; // runtime not prepared on this machine (installer\fetch-python.ps1)

        const string code = "def main():\n    print('file=' + ARGS['file'] + ' n=' + str(ARGS.get('n', 0)))\n    raise ValueError('dong 3')\nmain()\n";
        var wrapped = OfficeMcpTools.WithPythonArgs(code, new Dictionary<string, object?> { ["file"] = "Báo cáo 16-11.pdf", ["n"] = 3 });
        var path = Path.Combine(_tempDir, "wrapped.py");
        File.WriteAllText(path, wrapped);

        var psi = new ProcessStartInfo(python, $"-I -X utf8 \"{path}\"")
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };
        using var p = Process.Start(psi)!;
        var stdout = p.StandardOutput.ReadToEnd();
        var stderr = p.StandardError.ReadToEnd();
        p.WaitForExit(30_000);

        Assert.Contains("file=Báo cáo 16-11.pdf n=3", stdout);
        Assert.Contains("File \"script.py\", line 3, in main", stderr);   // the agent's own line number
        Assert.Contains("raise ValueError('dong 3')", stderr);           // and its source line
    }

    // ---------------------------------------------------------------- E: reusable tools

    [Fact]
    public async Task PythonTool_SaveReadAdaptVersionAndRunWithArgs()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        adapter.Setup(a => a.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "Đã ghi 3 dòng"));
        var sandbox = new FakeSandbox();
        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib"));
        var tools = new OfficeMcpTools(adapter.Object, store, sandbox: sandbox);
        McpTool Tool(string name) => tools.Tools.Single(t => t.Name == name);
        tools.BeginTurn(null);

        // 1. Python with ARGS → execution_id
        const string extractV1 = "import pdfplumber, csv\nprint('rows=3', ARGS['file'])";
        var run1 = await Tool("office_run_python").Handler(new JsonObject { ["code"] = extractV1, ["args"] = new JsonObject { ["file"] = "a.pdf" } }, default);
        Assert.False(run1.IsError, run1.Text);
        var exec1 = ExecId(run1);
        Assert.Contains("exec(compile(__src, \"script.py\", \"exec\"))", sandbox.Requests[0].Code);
        Assert.Equal("{\"file\":\"a.pdf\"}", ArgsJsonInWrapper(sandbox.Requests[0].Code));

        JsonObject Save(string kind, string code, string exec, string? toolId = null, string? basedOn = null, JsonArray? related = null)
        {
            var o = new JsonObject
            {
                ["name"] = "Trích bảng báo cáo ngày",
                ["description"] = "PDF → bang.csv",
                ["kind"] = kind,
                ["code"] = code,
                ["reuse_rationale"] = "Báo cáo ngày cùng mẫu",
                ["source_execution_id"] = exec
            };
            if (toolId is not null) o["tool_id"] = toolId;
            if (basedOn is not null) o["based_on"] = basedOn;
            if (related is not null) o["related_tools"] = related;
            return o;
        }

        // 2. Saving is checked against what ran
        var wrongKind = await Tool("office_save_reusable_tool").Handler(Save("write_script", extractV1, exec1), default);
        Assert.True(wrongKind.IsError);
        Assert.Contains("không khớp", wrongKind.Text);

        var notRun = await Tool("office_save_reusable_tool").Handler(Save("python_script", extractV1 + "\nprint('x')", exec1), default);
        Assert.True(notRun.IsError);
        Assert.Contains("khác code đã chạy", notRun.Text);

        var saved = await Tool("office_save_reusable_tool").Handler(Save("python_script", extractV1, exec1, toolId: "trich-bao-cao-ngay"), default);
        Assert.False(saved.IsError, saved.Text);
        Assert.True(File.Exists(Path.Combine(store.GetAppDirectory(OfficeAppType.Excel), "trich-bao-cao-ngay", "script.py")));

        // 3. The C# import script, linked both ways to the extractor
        const string import = "var t = ReadSandboxTable(ArgString(\"file\", \"bang.csv\")); Print(t.GetLength(0));";
        var run2 = await Tool("office_run_script").Handler(new JsonObject { ["code"] = import }, default);
        var importSaved = await Tool("office_save_reusable_tool").Handler(
            Save("write_script", import, ExecId(run2), toolId: "nhap-bao-cao-ngay", related: new JsonArray("trich-bao-cao-ngay")), default);
        Assert.False(importSaved.IsError, importSaved.Text);
        Assert.Contains("nhap-bao-cao-ngay", store.GetToolDetails(OfficeAppType.Excel, "trich-bao-cao-ngay")!.Metadata.RelatedToolIds);

        var unknownRelated = await Tool("office_save_reusable_tool").Handler(
            Save("write_script", import, ExecId(run2), toolId: "x-tool", related: new JsonArray("khong-co")), default);
        Assert.True(unknownRelated.IsError);

        // 4. Read the code to adapt it, save the adapted code as version 2 (version 1 kept)
        var got = await Tool("office_get_saved_tool").Handler(new JsonObject { ["tool_id"] = "trich-bao-cao-ngay" }, default);
        Assert.Contains("```python", got.Text);
        Assert.Contains("pdfplumber", got.Text);
        Assert.Matches(@"""related_tools"":\s*\[\s*""nhap-bao-cao-ngay""", got.Text);

        const string extractV2 = "import pdfplumber, csv\nprint('rows=3', ARGS['file'], ARGS.get('page', 1))";
        var run3 = await Tool("office_run_python").Handler(new JsonObject { ["code"] = extractV2 }, default);
        var v2 = await Tool("office_save_reusable_tool").Handler(Save("python_script", extractV2, ExecId(run3), toolId: "trich-bao-cao-ngay"), default);
        Assert.Contains("v2", v2.Text);

        var details = store.GetToolDetails(OfficeAppType.Excel, "trich-bao-cao-ngay")!;
        Assert.Equal(2, details.Metadata.Version);
        Assert.Equal([1], details.Versions);
        Assert.Contains("nhap-bao-cao-ngay", details.Metadata.RelatedToolIds); // links survive a new version
        var old = await Tool("office_get_saved_tool").Handler(new JsonObject { ["tool_id"] = "trich-bao-cao-ngay", ["version"] = 1 }, default);
        Assert.Contains("print('rows=3', ARGS['file'])\n", old.Text);

        // 5. A variant records where it came from
        var variant = await Tool("office_save_reusable_tool").Handler(
            Save("python_script", extractV2, ExecId(run3), toolId: "trich-bao-cao-tuan", basedOn: "trich-bao-cao-ngay"), default);
        Assert.False(variant.IsError, variant.Text);

        // 6. Run the saved Python tool with new args in the sandbox
        sandbox.Requests.Clear();
        var ran = await Tool("office_run_saved_tool").Handler(new JsonObject { ["tool_id"] = "trich-bao-cao-ngay", ["args"] = new JsonObject { ["file"] = "17-11.pdf" } }, default);
        Assert.False(ran.IsError, ran.Text);
        Assert.Equal("{\"file\":\"17-11.pdf\"}", ArgsJsonInWrapper(sandbox.Requests.Single().Code));
        Assert.Contains("Dùng kèm: nhap-bao-cao-ngay", ran.Text);

        var catalog = store.BuildPromptCatalog(OfficeAppType.Excel).CatalogBlock;
        Assert.Contains("[python_script|", catalog);
        Assert.Contains("dùng kèm: nhap-bao-cao-ngay", catalog);
        Assert.Contains("biến thể của trich-bao-cao-ngay", catalog);
    }

    [Fact]
    public void PythonToolsImport_WithoutTheCSharpValidator()
    {
        var store = new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib2"));
        const string code = "import os\nprint(os.listdir('.'))"; // would fail the C# validator, fine for the sandbox
        var report = store.ImportPackageDetailed(new ExportedToolPackage
        {
            AppType = OfficeAppType.Word,
            Tools = [new ExportedToolEntry { Code = code, Metadata = new SavedToolMetadata { ToolId = "liet-ke", Name = "Liệt kê", Kind = ToolExecutionKind.PythonScript } }]
        });

        Assert.Equal(1, report.Imported);
        var loaded = store.LoadForExecution(OfficeAppType.Word, "liet-ke");
        Assert.True(loaded.Ok, loaded.ErrorMessage);
        Assert.Equal(code, loaded.Code);
    }
}
