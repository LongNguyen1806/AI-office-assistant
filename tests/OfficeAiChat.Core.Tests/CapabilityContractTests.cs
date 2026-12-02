using System.Reflection;
using System.Text.RegularExpressions;
using Moq;
using OfficeAiChat.Adapters.Sandbox;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sandbox;
using OfficeAiChat.Core.Tools;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// What the agent is told it can call must match what really exists: toolkit methods and their parameters,
/// script globals, and the Python libraries shipped. A mismatch makes the agent guess and fail, so it fails here.
/// </summary>
public sealed class CapabilityContractTests
{
    public static TheoryData<string> Toolkits => new() { "xl", "wd", "ppt" };

    private static (Type Type, string Reference) Toolkit(string prefix) => prefix switch
    {
        "xl" => (typeof(ExcelScriptToolkit), PromptBuilder.ExcelToolkitReference),
        "wd" => (typeof(WordScriptToolkit), PromptBuilder.WordToolkitReference),
        _ => (typeof(PowerPointScriptToolkit), PromptBuilder.PowerPointToolkitReference)
    };

    /// <summary>The text inside the parentheses of every "prefix.Name(...)" in the reference.</summary>
    private static List<string> ArgumentTexts(string reference, string prefix, string name)
    {
        var result = new List<string>();
        var marker = prefix + "." + name + "(";
        for (var at = reference.IndexOf(marker, StringComparison.Ordinal); at >= 0; at = reference.IndexOf(marker, at + 1, StringComparison.Ordinal))
        {
            var start = at + marker.Length;
            var depth = 1;
            var i = start;
            for (; i < reference.Length && depth > 0; i++)
            {
                if (reference[i] == '(') depth++;
                else if (reference[i] == ')') depth--;
            }

            result.Add(reference[start..Math.Max(start, i - 1)]);
        }

        return result;
    }

    [Theory]
    [MemberData(nameof(Toolkits))]
    public void ToolkitReference_ListsEveryMethodWithItsParameters(string prefix)
    {
        var (type, reference) = Toolkit(prefix);
        var missing = new List<string>();
        foreach (var method in ScriptHints.PublicMethods(type))
        {
            var texts = ArgumentTexts(reference, prefix, method.Name);
            if (texts.Count == 0)
            {
                missing.Add($"{prefix}.{method.Name} không có trong mô tả");
                continue;
            }

            foreach (var parameter in method.GetParameters())
            {
                if (!texts.Any(t => Regex.IsMatch(t, $@"\b{parameter.Name}\b")))
                {
                    missing.Add($"{prefix}.{method.Name}: thiếu tham số '{parameter.Name}'");
                }
            }
        }

        Assert.True(missing.Count == 0, string.Join("\n", missing));
    }

    [Theory]
    [MemberData(nameof(Toolkits))]
    public void ToolkitReference_AndToolDescriptions_NameOnlyMethodsThatExist(string prefix)
    {
        var (type, reference) = Toolkit(prefix);
        var appType = prefix switch { "xl" => OfficeAppType.Excel, "wd" => OfficeAppType.Word, _ => OfficeAppType.PowerPoint };
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(appType);
        var tools = new OfficeMcpTools(adapter.Object);
        var text = reference + "\n" + string.Join("\n", tools.Tools.Select(t => t.Description));

        var real = ScriptHints.PublicMethods(type).Select(m => m.Name).ToHashSet(StringComparer.Ordinal);
        var invented = Regex.Matches(text, $@"\b{prefix}\.(\w+)\(")
            .Select(m => m.Groups[1].Value)
            .Where(n => !real.Contains(n))
            .Distinct()
            .ToList();
        Assert.True(invented.Count == 0, $"Mô tả nêu hàm không tồn tại: {string.Join(", ", invented.Select(n => prefix + "." + n))}");
    }

    [Fact]
    public void ScriptGlobals_AreAllNamedForTheAgent()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        var tools = new OfficeMcpTools(adapter.Object, new OfficeToolLibraryStore(Path.Combine(Path.GetTempPath(), "officeai-contract-" + Guid.NewGuid().ToString("N"))));
        var text = string.Join("\n", tools.Tools.Select(t => t.Description)) + "\n" + string.Join("\n", tools.Tools.Select(t => t.InputSchema.ToJsonString()));

        var globals = typeof(OfficeScriptGlobals)
            .GetMembers(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => m is MethodInfo { IsSpecialName: false } || m is PropertyInfo { GetMethod.IsPublic: true })
            .Select(m => m.Name)
            .Where(n => !n.StartsWith("__", StringComparison.Ordinal) && n is not ("xl" or "wd" or "ppt"))
            .Distinct();
        var missing = globals.Where(n => !Regex.IsMatch(text, $@"\b{n}\b")).ToList();
        Assert.True(missing.Count == 0, "Biến/hàm toàn cục không được nêu trong mô tả công cụ: " + string.Join(", ", missing));
    }

    // ---------------------------------------------------------------- compile-error hints

    [Fact]
    public void CompileError_UnknownToolkitMethod_SuggestsClosestWithSignature()
    {
        var (_, error) = OfficeScriptRunner.ValidateAndCompile("var t = xl.ReadValue(null); Print(t);", readOnlyQuery: true);
        Assert.NotNull(error);
        Assert.Contains("xl không có hàm ReadValue", error);
        Assert.Contains("xl.ReadValues(", error);
    }

    [Fact]
    public void CompileError_WrongArguments_ShowsRealSignature()
    {
        var (_, error) = OfficeScriptRunner.ValidateAndCompile("Print(xl.ColName(\"A\"));", readOnlyQuery: true);
        Assert.NotNull(error);
        Assert.Contains("Chữ ký đúng: xl.ColName(int columnIndex) → string", error);
    }

    [Fact]
    public void CompileError_ToolkitMethodWithoutPrefix_SaysWhichPrefix()
    {
        var (_, error) = OfficeScriptRunner.ValidateAndCompile("Print(ColName(3));", readOnlyQuery: true);
        Assert.NotNull(error);
        Assert.Contains("xl.ColName(int columnIndex)", error);
    }

    [Fact]
    public void CompileError_MisspelledGlobal_SuggestsTheGlobal()
    {
        var (_, error) = OfficeScriptRunner.ValidateAndCompile("Print(ReadLinkFile(\"a.csv\"));", readOnlyQuery: true);
        Assert.NotNull(error);
        Assert.Contains("ReadLinkedFile(string fileName) → string", error);
    }

    [Fact]
    public void RuntimeBinderError_OnToolkitCall_ShowsSignature()
    {
        var hint = ScriptHints.ForRuntimeBinder(
            "The best overloaded method match for 'OfficeAiChat.Adapters.Scripting.ExcelScriptToolkit.ColName(int)' has some invalid arguments");
        Assert.NotNull(hint);
        Assert.Contains("xl.ColName(int columnIndex)", hint);
    }

    // ---------------------------------------------------------------- Python libraries

    private static string FetchPythonScript()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(dir.FullName, "installer", "fetch-python.ps1");
            if (File.Exists(candidate)) return File.ReadAllText(candidate);
        }

        throw new FileNotFoundException("installer/fetch-python.ps1");
    }

    [Fact]
    public void PythonCatalog_MatchesThePackagesTheInstallerShips()
    {
        var script = FetchPythonScript();
        var block = Regex.Match(script, @"\$Packages = \(@\((?<body>.*?)\) -join", RegexOptions.Singleline).Groups["body"].Value;
        var shipped = Regex.Matches(block, @"'([^']*)'").SelectMany(m => m.Groups[1].Value.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        Assert.NotEmpty(shipped);

        var described = PythonPackageCatalog.Entries.Select(e => e.Distribution).ToHashSet(StringComparer.OrdinalIgnoreCase);
        Assert.Empty(shipped.Except(described)); // shipped but the agent is never told
        Assert.Empty(described.Except(shipped)); // described but not shipped
    }

    [Fact]
    public void PythonCatalog_DescribesOnlyInstalledLibraries()
    {
        var text = PythonPackageCatalog.Describe(["pandas", "pdfplumber", "docx"]);
        Assert.Contains("pdfplumber (đọc chữ + bảng", text);
        Assert.Contains("docx (import docx)", text);
        Assert.DoesNotContain("polars", text);

        Assert.Contains("find_spec", PythonPackageCatalog.Describe(null));
    }

    [Fact]
    public void PythonCatalog_HintForMissingModule_NamesTheAlternative()
    {
        const string stderr = "Traceback (most recent call last):\n  File \"x.py\", line 1\nModuleNotFoundError: No module named 'fitz'";
        var hint = PythonPackageCatalog.HintForError(stderr, ["pdfplumber", "pypdfium2"]);
        Assert.NotNull(hint);
        Assert.Contains("'fitz'", hint);
        Assert.Contains("pdfplumber (chữ, bảng)", hint);
        Assert.Contains("Có sẵn: pdfplumber, pypdfium2", hint);

        Assert.Null(PythonPackageCatalog.HintForError("ZeroDivisionError: division by zero", ["pandas"]));
    }

    [Fact]
    public void PythonManifest_IsReadFromTheRuntimeFolder()
    {
        var dir = Directory.CreateTempSubdirectory("officeai-py-").FullName;
        try
        {
            Assert.Null(PythonRuntime.ReadManifestImports(dir));
            File.WriteAllText(Path.Combine(dir, "python.exe"), string.Empty);
            File.WriteAllText(Path.Combine(dir, "officeai-packages.json"), "{\"python\":\"3.13.5\",\"distributions\":[],\"imports\":[\"pandas\",\"PIL\"]}");
            var imports = PythonRuntime.ReadManifestImports(dir);
            Assert.NotNull(imports);
            Assert.Contains("pil", imports!, StringComparer.OrdinalIgnoreCase);
        }
        finally
        {
            Directory.Delete(dir, true);
        }
    }

    [Fact]
    public void RunPythonDescription_ListsTheSandboxLibraries()
    {
        var adapter = new Mock<IOfficeAdapter>();
        adapter.SetupGet(a => a.AppType).Returns(OfficeAppType.Excel);
        var sandbox = new Mock<ISandboxRunner>();
        sandbox.SetupGet(s => s.PythonImports).Returns(["pdfplumber"]);
        var tools = new OfficeMcpTools(adapter.Object, sandbox: sandbox.Object);
        var python = tools.Tools.Single(t => t.Name == "office_run_python");
        Assert.Contains("pdfplumber (đọc chữ + bảng", python.Description);
    }
}

public sealed class SandboxHandOffCompileTests
{
    [Fact]
    public void ScriptReadingPythonOutput_PassesValidatorAndCompiles()
    {
        const string code =
            "var data = ReadSandboxTable(ArgString(\"file\", \"bang.csv\"));\n" +
            "var ws = xl.GetOrCreateSheet(ArgString(\"sheet\", \"Nhân lực\"));\n" +
            "Print(xl.WriteValues(ws.Range(\"A1\"), data));\n" +
            "var rows = ReadSandboxRows(\"data.json\", \"thiet_bi\"); Print(rows.Length + ListSandboxFiles().Length + ReadSandboxFile(\"a.txt\").Length);";
        var (script, error) = OfficeAiChat.Adapters.Scripting.OfficeScriptRunner.ValidateAndCompile(code);
        Assert.True(error is null, error);
        Assert.NotNull(script);
    }
}
