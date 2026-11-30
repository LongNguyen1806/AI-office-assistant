using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Sandbox;
using OfficeAiChat.Core.Tools;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Regressions taken from real agent runs (diagnostic logs the user sent). The fixtures are the agent's actual code;
/// each failing case comes with a case from the same run that must NOT trigger.
/// Run of 2026-11-30 23:27, Excel, "PDF daily report → Excel": 293 s, 14 steps, 2 errors, 35k output tokens.
/// </summary>
public sealed class RealLogRegressionTests : IDisposable
{
    private readonly string _tempDir = Directory.CreateTempSubdirectory("officeai-reallog-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, recursive: true); } catch { }
    }

    /// <summary>
    /// 23:29:35 — the agent retyped the PDF's tables as Python literals and dumped them to JSON: no file is read.
    /// (Tail after "… (đã cắt bớt)" reconstructed from its output "Saved 13 tables to daily_report_data.json".)
    /// </summary>
    private const string TypedDataPython = """
        import json
        import os

        tables = {}

        # 1. Sheet Tong_Quan (Overview info & KPI summary)
        tables["Tong_Quan_Info"] = [
            ["Hạng mục", "Thông tin chi tiết", "Ghi chú / Tiếng Anh"],
            ["Tên công trình / Project", "KHU DÂN CƯ HỖN HỢP CN8-2", "Verified by Consultant - FB80-E3A0"],
            ["Địa điểm / Location", "Lô CN8-2 Khu A - Đô thị mới Nam Thành Phố, P. Tân Hưng, TP.HCM", ""],
            ["Chủ đầu tư / Client", "CÔNG TY TNHH PHÁT TRIỂN PHÚ MỸ HƯNG", ""],
            ["Ngày báo cáo / Date", "16/11/2026", "Phiên bản: v3"],
            ["Nhiệt độ / Temperature", "27°C - 32°C", ""]
        ]

        # 2. Sheet Nhan_Luc
        tables["Nhan_Luc"] = [
            ["STT", "Chức vụ / Vị trí công việc", "Chức danh tiếng Anh", "Phân loại", "Số lượng (Người)"],
            [1, "Quản lý dự án", "Project Manager", "Gián tiếp / Ban chỉ huy", 1],
            [2, "Chỉ huy trưởng", "Site Manager", "Gián tiếp / Ban chỉ huy", 1],
            [3, "QA/QC/QS/ Shop drawing/ Thư ký", "QA/QC/QS/ Shop drawing/ Secretary", "Gián tiếp / Văn phòng CT", 8],
            [4, "Giám sát thi công", "Construction Supervisor", "Gián tiếp / Kỹ thuật hiện trường", 6],
            [5, "An toàn lao động", "Safety Officer", "Gián tiếp / Ban HSE", 2],
            [6, "Bảo vệ công trường", "Body Guard / Security", "Gián tiếp / Phụ trợ", 4],
            [7, "Trắc đạc công trình", "Surveyor", "Gián tiếp / Kỹ thuật hiện trường", 5],
            [8, "Công nhật", "Daily Workers", "Trực tiếp / Phụ trợ", 24],
        ]

        out = os.path.join(os.environ.get("OUTPUT_DIR", "."), "daily_report_data.json")
        with open(out, "w", encoding="utf-8") as f:
            json.dump(tables, f, ensure_ascii=False, indent=2)
        print(f"Saved {len(tables)} tables to daily_report_data.json")
        """;

    /// <summary>23:28:20 — real extraction from the linked PDF (must not be flagged).</summary>
    private const string ExtractingPython = """
        import os
        import json
        import pdfplumber

        pdf_path = os.path.join(os.environ.get("LINKED_DIR", ""), "20261116-CN8-2-Daily Report.pdf")

        with pdfplumber.open(pdf_path) as pdf:
            all_data = {}
            for i, page in enumerate(pdf.pages):
                tables = page.extract_tables()
                all_data[f"page_{i+1}"] = tables

        with open(os.path.join(os.environ["OUTPUT_DIR"], "tables.json"), "w", encoding="utf-8") as f:
            json.dump(all_data, f, ensure_ascii=False)
        print(len(all_data))
        """;

    /// <summary>A chart computed from a few numbers: writes a file, reads none, but holds no typed-in table.</summary>
    private const string SmallChartPython = """
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        xs = list(range(1, 13))
        plt.plot(xs, [x * x for x in xs])
        plt.title("Tăng trưởng")
        plt.savefig("chart.png")
        """;

    private sealed class FakeSandbox : ISandboxRunner
    {
        public bool IsAvailable(SandboxKind kind, out string? reason)
        {
            reason = null;
            return true;
        }

        public Task<SandboxRunResult> RunAsync(SandboxRunRequest request, CancellationToken cancellationToken) =>
            Task.FromResult(new SandboxRunResult(0, "Saved", string.Empty, false, ["daily_report_data.json"]));
    }

    private (OfficeMcpTools Tools, Func<string, McpTool> Tool) Build()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        var tools = new OfficeMcpTools(adapter.Object, new OfficeToolLibraryStore(Path.Combine(_tempDir, "lib")), sandbox: new FakeSandbox());
        tools.BeginTurn(null);
        return (tools, name => tools.Tools.Single(t => t.Name == name));
    }

    private static Task<McpToolResult> RunPython(Func<string, McpTool> tool, string code) =>
        tool("office_run_python").Handler(new JsonObject { ["code"] = code }, default);

    // ---------------------------------------------------------------- data typed into Python

    [Fact]
    public async Task PythonThatRetypesData_IsToldToExtractFromTheSourceFile()
    {
        var (_, tool) = Build();
        var result = await RunPython(tool, TypedDataPython);
        Assert.Contains("gõ tay", result.Text);
        Assert.Contains("trích", result.Text);
    }

    [Fact]
    public async Task PythonThatExtractsFromTheLinkedFile_IsNotFlagged()
    {
        var (_, tool) = Build();
        Assert.DoesNotContain("gõ tay", (await RunPython(tool, ExtractingPython)).Text);
        Assert.DoesNotContain("gõ tay", (await RunPython(tool, SmallChartPython)).Text);
    }

    [Fact]
    public async Task PythonWithTypedData_CannotBeSavedAsAReusableTool()
    {
        var (_, tool) = Build();
        var run = await RunPython(tool, TypedDataPython);
        var execId = run.Text.Split("[execution_id: ")[1].Split(']')[0];

        var save = await tool("office_save_reusable_tool").Handler(new JsonObject
        {
            ["name"] = "Báo cáo ngày",
            ["description"] = "x",
            ["kind"] = "python_script",
            ["code"] = TypedDataPython,
            ["reuse_rationale"] = "hằng ngày",
            ["source_execution_id"] = execId
        }, default);

        Assert.True(save.IsError);
        Assert.Contains("gõ tay", save.Text);
    }

    // ---------------------------------------------------------------- variables across script runs

    /// <summary>
    /// 23:31:04 — the agent split the job over several office_run_script calls and used a variable from an earlier
    /// call (wsTongQuan): CS0103, then resent the whole ~400-line script. Scripts do not share variables.
    /// </summary>
    [Fact]
    public void VariableFromAnEarlierScriptRun_ExplainsScriptsAreIndependent()
    {
        const string code = """
            dynamic wsNL = xl.GetOrCreateSheet("Nhan_Luc", true);
            var nlData = ReadSandboxTable("daily_report_data.json", "Nhan_Luc");
            xl.WriteValues(wsNL.Range["A4"], nlData);
            wsTongQuan.Activate();
            Print("done");
            """;
        var (_, error) = OfficeScriptRunner.ValidateAndCompile(code);
        Assert.NotNull(error);
        Assert.Contains("wsTongQuan", error);
        Assert.Contains("độc lập", error);
    }

    [Fact]
    public void MisspelledGlobal_StillGetsTheGlobalNotTheIndependenceNote()
    {
        var (_, error) = OfficeScriptRunner.ValidateAndCompile("Print(ReadLinkFile(\"a.csv\"));", readOnlyQuery: true);
        Assert.NotNull(error);
        Assert.Contains("ReadLinkedFile(string fileName)", error);
        Assert.DoesNotContain("độc lập", error);
    }
}
