using System.Reflection;
using System.Runtime.CompilerServices;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Regressions found by running the add-in in real Office (tests/OfficeAiChat.RealOfficeTests):
/// scripts failing only inside Office's isolated load context, a script dropped when the reply also had a query,
/// and results the model wrote itself being shown as if they were real.
/// </summary>
public sealed class RegressionFromRealOfficeTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatReg_" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    /// <summary>
    /// Office loads a .NET COM add-in into its own AssemblyLoadContext. Scripts used to fail there with
    /// MissingMethodException because OfficeAiChat.Core (type of the __ai_guard global) was not registered with the
    /// script loader. Guard the general rule: every add-in assembly that appears in the globals' public surface must
    /// be registered. (The real isolated-context run is covered by tests/OfficeAiChat.RealOfficeTests.)
    /// </summary>
    [Fact]
    public void ScriptRunner_RegistersEveryAddInAssemblyUsedByTheScriptGlobals()
    {
        var registered = OfficeAiChat.Adapters.Scripting.OfficeScriptRunner.AddInAssembliesUsedByScripts();
        var globals = typeof(OfficeAiChat.Adapters.Scripting.OfficeScriptGlobals);

        var used = globals.GetProperties(BindingFlags.Public | BindingFlags.Instance).Select(p => p.PropertyType)
            .Concat(globals.GetMethods(BindingFlags.Public | BindingFlags.Instance)
                .SelectMany(m => m.GetParameters().Select(p => p.ParameterType).Append(m.ReturnType)))
            .SelectMany(t => t.IsGenericType ? t.GetGenericArguments().Append(t) : [t])
            .Select(t => t.Assembly)
            .Append(globals.Assembly)
            .Where(a => a.GetName().Name!.StartsWith("OfficeAiChat.", StringComparison.Ordinal))
            .Distinct()
            .ToList();

        Assert.Contains(typeof(OfficeAiChat.Core.Scripting.ScriptExecutionGuard).Assembly, used);
        foreach (var assembly in used)
        {
            Assert.Contains(assembly, registered);
        }
    }

    [Fact]
    public void Parse_ScriptThenQueryWithFakeResult_RunsScript_AndHidesTheFakeResult()
    {
        const string reply =
            "Đang nhập số liệu vào 8 sheet.\n<office_script>\nxl.GetOrCreateSheet(\"a\", true);\n</office_script>\n" +
            "<office_query>\nPrint(doc.Name);\n</office_query>[KẾT QUẢ <office_query>]\nSheet1 (rows: 258)\n[HẾT KẾT QUẢ]\n" +
            "Đã hoàn tất import số liệu từ 8 tệp.";

        var parsed = PromptBuilder.ParseResponse(reply);

        Assert.Equal("xl.GetOrCreateSheet(\"a\", true);", parsed.ScriptCode);
        Assert.Null(parsed.QueryCode);
        Assert.Equal("Đang nhập số liệu vào 8 sheet.", parsed.ExplanationText);
    }

    [Fact]
    public void Parse_QueryFirstThenScript_StillRunsTheScript_UsingTheLastScriptBlock()
    {
        const string reply =
            "<office_query>\nPrint(1);\n</office_query>[KẾT QUẢ <office_query>]\nbịa\n[HẾT KẾT QUẢ]\n" +
            "Đang chuyển sang file đúng:\n<office_script>\nPrint(\"cu\");\n</office_script>\n" +
            "<office_script>\nPrint(\"moi\");\n</office_script>\nĐã nạp xong 8 sheet.";

        var parsed = PromptBuilder.ParseResponse(reply);

        Assert.Equal("Print(\"moi\");", parsed.ScriptCode);
        Assert.DoesNotContain("bịa", parsed.ExplanationText);
        Assert.DoesNotContain("Đã nạp xong", parsed.ExplanationText);
    }

    [Fact]
    public void Parse_QueryOnly_ExplanationIsTextBeforeTheTag()
    {
        const string reply = "Tôi kiểm tra các sheet.\n<office_query>\nPrint(doc.Name);\n</office_query>\n[KẾT QUẢ]\nbịa\n[HẾT KẾT QUẢ]\nXong.";

        var parsed = PromptBuilder.ParseResponse(reply);

        Assert.Equal("Print(doc.Name);", parsed.QueryCode);
        Assert.Equal("Tôi kiểm tra các sheet.", parsed.ExplanationText);
    }

    [Fact]
    public async Task Controller_ReplyWithScriptAndQuery_ExecutesTheScript_AndShowsItsRealOutput()
    {
        var office = new Mock<IOfficeAdapter>();
        office.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\Book.xlsx");
        office.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Sheet1");
        office.Setup(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "Đã tạo 8 sheet"));

        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest _, CancellationToken _) => Reply(
                "Đang nhập.\n<office_script>\nPrint(\"Đã tạo 8 sheet\");\n</office_script>\n" +
                "<office_query>\nPrint(1);\n</office_query>[KẾT QUẢ]\n258 dòng\n[HẾT KẾT QUẢ]\nĐã hoàn tất."));

        var ctrl = new ChatController(agy.Object, office.Object, new SessionManager(_tempDir));
        var result = await ctrl.SendMessageWithAutoEditAsync("nhập 8 file");

        office.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Once);
        office.Verify(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Never);
        Assert.True(result.AutoApplied);
        Assert.Contains("Kết quả thực tế", result.ExplanationText);
        Assert.Contains("Đã tạo 8 sheet", result.ExplanationText);
        Assert.DoesNotContain("258", result.ExplanationText);
        Assert.DoesNotContain("Đã hoàn tất", result.ExplanationText);
    }

    [Theory]
    [InlineData(OfficeAppType.Word)]
    [InlineData(OfficeAppType.Excel)]
    [InlineData(OfficeAppType.PowerPoint)]
    public void Rules_TellTheModelToStopAfterATag_AndNotToDriveOfficeFromOutside(OfficeAppType app)
    {
        var rules = PromptBuilder.BuildRules(app);

        Assert.Contains("[CÁCH THẺ ĐƯỢC THỰC THI — BẮT BUỘC]", rules);
        Assert.Contains("KHÔNG tự viết kết quả", rules);
        Assert.Contains("win32com", rules);
    }

    [Theory]
    [InlineData("URL;https://example.com/data", true)]
    [InlineData("  url;http://x", true)]
    [InlineData("OLEDB;Provider=SQLOLEDB;Data Source=srv", true)]
    [InlineData("ODBC;DSN=x", true)]
    [InlineData("TEXT;\\\\server\\share\\a.csv", true)]
    [InlineData("TEXT;https://example.com/a.csv", true)]
    [InlineData("let Source = Web.Contents(\"https://x\") in Source", true)]
    [InlineData("TEXT;D:\\Work\\CK39\\cn8-2_inc01.acf", false)]
    [InlineData("Xem chi tiết tại https://example.com", false)]
    [InlineData("Depth, A0, A180, B0, B180", false)]
    public void ExternalDataConnections_AreTreatedAsDangerous_ButLocalTextImportIsAllowed(string value, bool dangerous)
    {
        Assert.Equal(dangerous, OfficeAiChat.Core.Scripting.OfficeScriptSecurityValidator.ContainsDangerousFormula(value));
    }

    /// <summary>
    /// In real Excel the agent's import script was refused because it used <c>File</c> as an anonymous-type
    /// property name (<c>new { File = "cn8-2_inc01.acf", Sheet = "inc1" }</c>). A name the script declares itself
    /// is not the type System.IO.File and must be allowed; real uses of System.IO.File stay blocked.
    /// </summary>
    [Theory]
    [InlineData("var m = new[] { new { File = \"a.acf\", Sheet = \"inc1\" } }; Print(m[0].File);")]
    [InlineData("var d = new System.Collections.Generic.Dictionary<string, string>(); Print(d.Count); var x = new { Directory = \"CK39\" }; Print(x.Directory);")]
    [InlineData("void Show(string File) { Print(\"ok\"); } Show(File: \"a\");")]
    public void Validator_AllowsForbiddenTypeNamesUsedAsOwnMemberNames(string code)
    {
        var (script, error) = OfficeAiChat.Adapters.Scripting.OfficeScriptRunner.ValidateAndCompile(code);

        Assert.True(script is not null, error);
    }

    [Theory]
    [InlineData("var m = new { File = File.ReadAllText(\"C:\\\\a.txt\") }; Print(m.File);")]
    [InlineData("var m = new { Text = System.IO.File.ReadAllText(\"C:\\\\a.txt\") }; Print(m.Text);")]
    [InlineData("Print(File.Exists(\"C:\\\\a.txt\"));")]
    [InlineData("var n = Directory.GetFiles(\"C:\\\\\"); Print(n.Length);")]
    public void Validator_StillBlocksRealUseOfFileSystemTypes(string code)
    {
        Assert.False(OfficeAiChat.Core.Scripting.OfficeScriptSecurityValidator.Validate(code).IsValid);
    }

    [Theory]
    [InlineData(OfficeAppType.Word, true)]
    [InlineData(OfficeAppType.Excel, true)]
    [InlineData(OfficeAppType.PowerPoint, true)]
    [InlineData(OfficeAppType.Excel, false)]
    public void Rules_PutTheUsersRequestFirst_AndAskWhenInformationIsMissing(OfficeAppType app, bool toolMode)
    {
        var rules = PromptBuilder.BuildRules(app, toolMode);

        Assert.Contains("[ƯU TIÊN SỐ 1 — LÀM ĐÚNG VIỆC NGƯỜI DÙNG YÊU CẦU, LÀM NGAY]", rules);
        Assert.Contains("tìm định dạng mẫu", rules);
        Assert.Contains("HỎI người dùng một câu ngắn", rules);
        Assert.Contains("tính năng có sẵn của Office", rules);
        Assert.True(rules.IndexOf("[ƯU TIÊN SỐ 1", StringComparison.Ordinal) <
                    rules.IndexOf(toolMode ? "[LÀM VIỆC TRỰC TIẾP" : "QUY TẮC PHẢN HỒI BẮT BUỘC", StringComparison.Ordinal));
    }

    /// <summary>
    /// In real Excel the agent spent ~9 tool calls probing (does xl exist, reflection over xl, does TryParse work)
    /// before writing the import script. The tool descriptions now list every xl method, and the rules say to run the
    /// complete script directly because a failing script is rolled back.
    /// </summary>
    [Fact]
    public void ExcelToolkitReference_ListsEveryPublicMethodOfXl()
    {
        var names = typeof(OfficeAiChat.Adapters.Scripting.ExcelScriptToolkit)
            .GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => !m.IsSpecialName)
            .Select(m => m.Name)
            .Distinct()
            .ToList();

        Assert.NotEmpty(names);
        foreach (var name in names)
        {
            Assert.Contains("xl." + name + "(", PromptBuilder.ExcelToolkitReference);
        }
    }

    [Theory]
    [InlineData(OfficeAppType.Excel, true)]
    [InlineData(OfficeAppType.Word, false)]
    public void OfficeTools_DescribeXlForExcel_AndSayToRunTheWholeScript(OfficeAppType app, bool expectXl)
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(app);
        var tools = new OfficeAiChat.Core.Mcp.OfficeMcpTools(adapter.Object).Tools;

        var script = tools.Single(t => t.Name == "office_run_script").Description;
        var query = tools.Single(t => t.Name == "office_query").Description;
        Assert.Contains("script HOÀN CHỈNH", script);
        Assert.Contains("thử từng mảnh code", query);
        Assert.Equal(expectXl, script.Contains("xl.WriteValues(", StringComparison.Ordinal));
        Assert.Equal(expectXl, query.Contains("xl.ReadValues(", StringComparison.Ordinal));
        Assert.Contains("office_run_script", query); // points to the full helper list instead of repeating it
        Assert.DoesNotContain("xl.WriteValues(", query);
    }

    [Fact]
    public void ToolModeRules_SayToRunTheCompleteScript_WithoutProbing()
    {
        var rules = PromptBuilder.BuildRules(OfficeAppType.Excel, toolMode: true);

        Assert.Contains("VIẾT THẲNG SCRIPT HOÀN CHỈNH", rules);
        Assert.Contains("reflection", rules);
        Assert.Contains("CultureInfo.InvariantCulture", rules);
    }

    [Theory]
    [InlineData(OfficeAppType.Word, true, "office_edit_text")]
    [InlineData(OfficeAppType.Excel, true, "office_edit_text")]
    [InlineData(OfficeAppType.PowerPoint, true, "office_edit_text")]
    [InlineData(OfficeAppType.Word, false, "<office_edit action=\"replace\">")]
    public void Rules_LimitEditsToThePinnedRegion_UnlessTheUserSaysOtherwise(OfficeAppType app, bool toolMode, string replaceTool)
    {
        var rules = PromptBuilder.BuildRules(app, toolMode);

        var start = rules.IndexOf("[KHI CÓ VÙNG ĐÃ GHIM — PHẠM VI ĐƯỢC SỬA]", StringComparison.Ordinal);
        Assert.True(start >= 0);
        var block = rules[start..rules.IndexOf(Environment.NewLine + Environment.NewLine, start, StringComparison.Ordinal)];
        Assert.Contains("yêu cầu áp dụng cho VÙNG GHIM", block);
        Assert.Contains("`targetRange`", block);
        Assert.Contains(replaceTool, block);
        Assert.Contains("KHÔNG sửa đoạn, ô, sheet hay slide khác", block);
        Assert.Contains("Chỉ sửa ra ngoài vùng ghim khi người dùng nói rõ", block);
    }

    [Fact]
    public void ExcelSkill_NamesTheDefaultQuerySqlTable()
    {
        Assert.Contains("FROM data", PromptBuilder.BuildExcelAdvancedSkill());
    }

    private static async IAsyncEnumerable<AgyStreamEvent> Reply(string text, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, "conv-1", null, true);
    }
}

/// <summary>
/// agy's auto-updater starts a background process (at most every 15 minutes) that flashes a console window
/// over Office. Every agy process the add-in starts must carry the variable that turns the check off —
/// with the value "true", the only value agy accepts (checked against agy 1.5.13: "1" is ignored).
/// </summary>
public sealed class AgyEnvironmentTests
{
    [Fact]
    public void AddInEnvironment_DisablesAgyAutoUpdate_ForThatProcessOnly()
    {
        var psi = new System.Diagnostics.ProcessStartInfo("agy.exe");

        OfficeAiChat.Core.Agy.AgyCliClient.ApplyAddInEnvironment(psi);

        Assert.Equal("AGY_CLI_DISABLE_AUTO_UPDATE", OfficeAiChat.Core.Agy.AgyCliClient.DisableAutoUpdateVariable);
        Assert.Equal("true", psi.Environment["AGY_CLI_DISABLE_AUTO_UPDATE"]);
        Assert.Null(Environment.GetEnvironmentVariable("AGY_CLI_DISABLE_AUTO_UPDATE"));
    }

    [Theory]
    [InlineData("src/OfficeAiChat.Core/Agy/AgyCliClient.cs", 3)] // prompt, probe, print command (/quota, /credits)
    [InlineData("src/OfficeAiChat.Core/Acp/AgyAcpRunner.cs", 1)]
    public void EveryAgyProcessStart_AppliesTheAddInEnvironment(string relativePath, int expectedStarts)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "OfficeAiChat.slnx")))
        {
            dir = dir.Parent;
        }

        Assert.NotNull(dir);
        // The class can be split into partial files (AgyCliClient.cs + AgyCliClient.*.cs): read them all.
        var path = Path.Combine(dir!.FullName, relativePath);
        var partials = Directory.GetFiles(Path.GetDirectoryName(path)!, Path.GetFileNameWithoutExtension(path) + ".*.cs");
        var code = string.Concat(new[] { path }.Concat(partials).Select(File.ReadAllText));
        var starts = System.Text.RegularExpressions.Regex.Matches(code, @"new ProcessStartInfo\b").Count;
        var applied = System.Text.RegularExpressions.Regex.Matches(code, @"ApplyAddInEnvironment\(psi\)").Count;

        Assert.Equal(expectedStarts, starts);
        Assert.Equal(starts, applied);
    }
}
