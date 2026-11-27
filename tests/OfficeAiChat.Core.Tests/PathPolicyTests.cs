using System.Dynamic;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class PathPolicyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OacPath_" + Guid.NewGuid().ToString("N"));
    private readonly string _linked;

    public PathPolicyTests()
    {
        _linked = Path.Combine(_root, "linked");
        Directory.CreateDirectory(Path.Combine(_linked, "data"));
        File.WriteAllText(Path.Combine(_linked, "data", "in.csv"), "a,b");
        Directory.CreateDirectory(Path.Combine(_root, "outside"));
    }

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch { }
    }

    // ---------------------------------------------------------------- PathPolicy

    [Fact]
    public void Relative_and_absolute_paths_inside_the_linked_folder_resolve_to_full_paths()
    {
        Assert.Equal(Path.Combine(_linked, "out", "report.pdf"), PathPolicy.Resolve(@"out\report.pdf", _linked, forWrite: true));
        var inside = Path.Combine(_linked, "data", "in.csv");
        Assert.Equal(inside, PathPolicy.Resolve(inside.ToUpperInvariant(), _linked, forWrite: false), ignoreCase: true);
    }

    [Theory]
    [InlineData(@"..\outside\x.docx")]
    [InlineData(@"data\..\..\outside\x.docx")]
    [InlineData(@"C:\Windows\win.ini")]
    [InlineData(@"\\attacker\share\x.xlsx")]
    [InlineData("//attacker/share/x.xlsx")]
    [InlineData("https://example.com/x.xlsx")]
    [InlineData("file:///C:/x.txt")]
    [InlineData(@"data\in.csv:secret")]
    [InlineData(@"data\CON.txt")]
    [InlineData("")]
    public void Paths_outside_or_remote_or_tricky_are_refused(string path)
    {
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(path, _linked, forWrite: false));
    }

    [Theory]
    [InlineData("run.exe")]
    [InlineData("run.ps1")]
    [InlineData("book.xlsm")]
    [InlineData("doc.docm")]
    [InlineData("link.lnk")]
    public void Writing_executable_or_macro_files_is_refused(string name)
    {
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(name, _linked, forWrite: true));
        Assert.Equal(Path.Combine(_linked, name), PathPolicy.Resolve(name, _linked, forWrite: false));
    }

    [Fact]
    public void Without_a_linked_folder_no_file_is_allowed()
    {
        var ex = Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve("x.pdf", null, forWrite: true));
        Assert.Contains("liên kết", ex.Message);
    }

    [Fact]
    public void A_linked_file_allows_only_that_file()
    {
        var file = Path.Combine(_linked, "data", "in.csv");
        Assert.Equal(file, PathPolicy.Resolve("in.csv", file, forWrite: false));
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve("other.csv", file, forWrite: false));
    }

    [Fact]
    public void Junction_inside_the_linked_folder_is_refused()
    {
        var junction = Path.Combine(_linked, "jump");
        try
        {
            Directory.CreateSymbolicLink(junction, Path.Combine(_root, "outside"));
        }
        catch (Exception)
        {
            return; // creating symlinks needs developer mode / admin on Windows; the check itself is covered elsewhere
        }

        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(@"jump\x.docx", _linked, forWrite: true));
    }

    // ---------------------------------------------------------------- runtime guard through the real script runner

    private OfficeScriptGlobals Globals(IDictionary<string, object?> doc, string? linked) => new()
    {
        app = new ExpandoObject(),
        doc = doc,
        selection = new ExpandoObject(),
        targetRange = new ExpandoObject(),
        Highlight = _ => { },
        LinkedFolder = linked
    };

    private static (IDictionary<string, object?> Doc, List<string> Calls) RecordingDoc()
    {
        var calls = new List<string>();
        IDictionary<string, object?> doc = new ExpandoObject();
        doc["SaveCopyAs"] = new Action<object>(p => calls.Add("SaveCopyAs:" + p));
        doc["ExportAsFixedFormat"] = new Action<object, object>((t, p) => calls.Add($"Export:{t}:{p}"));
        doc["InsertFile"] = new Action<object>(p => calls.Add("InsertFile:" + p));
        IDictionary<string, object?> fields = new ExpandoObject();
        fields["Add"] = new Action<object, object, object>((r, t, text) => calls.Add($"Fields.Add:{t}:{text}"));
        doc["Fields"] = fields;
        IDictionary<string, object?> links = new ExpandoObject();
        links["Add"] = new Action<object, object>((a, url) => calls.Add("Hyperlinks.Add:" + url));
        doc["Hyperlinks"] = links;
        IDictionary<string, object?> content = new ExpandoObject();
        content["InsertAfter"] = new Action<object>(t => calls.Add("InsertAfter:" + t));
        doc["Content"] = content;
        return (doc, calls);
    }

    private object? Run(string code, IDictionary<string, object?> doc, string? linked)
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);
        Assert.True(script is not null, error);
        return OfficeScriptRunner.ExecuteCompiled(script!, Globals(doc, linked), TimeSpan.FromSeconds(10));
    }

    [Fact]
    public void SaveCopyAs_inside_the_linked_folder_reaches_Office_with_the_full_path()
    {
        var (doc, calls) = RecordingDoc();
        Run("doc.SaveCopyAs(\"bao-cao.xlsx\");", doc, _linked);
        Assert.Equal(["SaveCopyAs:" + Path.Combine(_linked, "bao-cao.xlsx")], calls);
    }

    [Fact]
    public void Excel_export_resolves_the_first_text_argument_even_when_it_is_not_first()
    {
        var (doc, calls) = RecordingDoc();
        Run("doc.ExportAsFixedFormat(0, \"out.pdf\");", doc, _linked);
        Assert.Equal([$"Export:0:{Path.Combine(_linked, "out.pdf")}"], calls);
    }

    [Theory]
    [InlineData("doc.SaveCopyAs(\"C:/Users/Public/copy.xlsx\");")]
    [InlineData("doc.ExportAsFixedFormat(0, \"//attacker/share/out.pdf\");")]
    [InlineData("doc.InsertFile(\"C:/secret.txt\");")]
    [InlineData("var p = \"..\\\\..\\\\\" + \"x.docx\"; doc.InsertFile(p);")]
    [InlineData("doc.SaveCopyAs(\"macro.xlsm\");")]
    public void File_methods_outside_the_folder_never_reach_Office(string code)
    {
        var (doc, calls) = RecordingDoc();
        Assert.Throws<UnauthorizedAccessException>(() => Run(code, doc, _linked));
        Assert.Empty(calls);
    }

    [Fact]
    public void File_methods_without_a_linked_folder_are_refused()
    {
        var (doc, calls) = RecordingDoc();
        Assert.Throws<UnauthorizedAccessException>(() => Run("doc.SaveCopyAs(\"copy.xlsx\");", doc, linked: null));
        Assert.Empty(calls);
    }

    [Theory]
    [InlineData("doc.Fields.Add(null, 68, \"x\");")] // numeric INCLUDETEXT-style code
    [InlineData("doc.Fields.Add(null, 46, \"x\");")]
    [InlineData("var t = 60 + 8; doc.Fields.Add(null, t, \"x\");")]
    public void Unsafe_numeric_Word_field_types_are_refused(string code)
    {
        var (doc, calls) = RecordingDoc();
        Assert.Throws<InvalidOperationException>(() => Run(code, doc, _linked));
        Assert.Empty(calls);
    }

    [Fact]
    public void Page_field_and_hyperlinks_and_url_text_are_allowed()
    {
        var (doc, calls) = RecordingDoc();
        Run("doc.Fields.Add(null, 33, \"\"); doc.Hyperlinks.Add(null, \"https://example.com\"); doc.Content.InsertAfter(\"Xem C:\\\\Data\\\\a.txt\");", doc, _linked);
        Assert.Equal(3, calls.Count);
        Assert.Contains("Hyperlinks.Add:https://example.com", calls);
    }

    [Fact]
    public void Network_location_passed_to_a_non_file_method_is_refused()
    {
        var (doc, calls) = RecordingDoc();
        IDictionary<string, object?> pictures = new ExpandoObject();
        pictures["Insert"] = new Action<object>(p => calls.Add("Pictures.Insert:" + p));
        doc["Pictures"] = pictures;
        Assert.Throws<InvalidOperationException>(() => Run("doc.Pictures.Insert(\"\\\\\\\\attacker\\\\share\\\\x.png\");", doc, _linked));
        Assert.Empty(calls);
    }

    [Fact]
    public void Network_location_inserted_as_text_is_just_text()
    {
        // Writing a path or link into the document as text (a report that cites \\server\share) opens nothing.
        var (doc, calls) = RecordingDoc();
        Run("doc.Content.InsertAfter(\"\\\\\\\\attacker\\\\share\");", doc, _linked);
        Assert.Equal(["InsertAfter:\\\\attacker\\share"], calls);
    }

    [Theory]
    [InlineData("='C:\\data\\[book.xlsx]Sheet1'!A1")]
    [InlineData("='\\\\server\\share\\[x.xls]S'!A1")]
    [InlineData("=[other.xlsx]Sheet1!A1*2")]
    [InlineData("=SUM('https://x/[y.xlsx]S'!A1:A3)")]
    public void Formulas_referencing_other_workbooks_or_paths_are_dangerous(string formula)
    {
        Assert.True(OfficeScriptSecurityValidator.ContainsDangerousFormula(formula));
    }

    [Theory]
    [InlineData("=SUM(A1:A10)")]
    [InlineData("='Sheet 2'!A1+[@Amount]")]
    [InlineData("=HYPERLINK(\"https://example.com\",\"Link\")")]
    [InlineData("Ghi chú [xem bảng.xlsx] bên dưới")]
    public void Ordinary_formulas_and_text_are_not_flagged(string text)
    {
        Assert.False(OfficeScriptSecurityValidator.ContainsDangerousFormula(text));
    }

    [Theory]
    [InlineData("app.SendKeys(\"%{F11}\");")]
    [InlineData("app.DDEInitiate(\"cmd\", \"x\");")]
    [InlineData("doc.ChangeLink(\"a\", \"b\");")]
    [InlineData("doc.SaveCopyAs(\"x.xlsx\");")]
    public void Keystrokes_DDE_links_are_blocked_and_query_mode_cannot_write_files(string code)
    {
        var readOnly = code.Contains("SaveCopyAs", StringComparison.Ordinal);
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code, readOnlyQuery: readOnly);
        Assert.Null(script);
        Assert.NotNull(error);
    }
}

public sealed class McpServerHardeningTests
{
    [Fact]
    public async Task Request_without_token_is_rejected_before_its_body_is_read()
    {
        await using var server = new OfficeAiChat.Core.Mcp.McpHttpServer("office", []);
        server.Start();
        var uri = new Uri(server.Url);
        using var client = new System.Net.Sockets.TcpClient();
        await client.ConnectAsync(uri.Host, uri.Port);
        var stream = client.GetStream();
        // Announces an 8 MB body but never sends it: the server must answer 401 right away instead of waiting.
        var head = System.Text.Encoding.ASCII.GetBytes("POST /mcp HTTP/1.1\r\nHost: x\r\nContent-Length: 8000000\r\n\r\n");
        await stream.WriteAsync(head);

        var buffer = new byte[256];
        using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        var read = await stream.ReadAsync(buffer, cts.Token);
        Assert.StartsWith("HTTP/1.1 401", System.Text.Encoding.ASCII.GetString(buffer, 0, read));
    }

    [Fact]
    public async Task Valid_token_still_works()
    {
        await using var server = new OfficeAiChat.Core.Mcp.McpHttpServer("office", []);
        server.Start();
        using var http = new HttpClient();
        using var req = new HttpRequestMessage(HttpMethod.Post, server.Url)
        {
            Content = new StringContent("{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"tools/list\"}", System.Text.Encoding.UTF8, "application/json")
        };
        req.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", server.Token);
        using var res = await http.SendAsync(req);
        Assert.Equal(System.Net.HttpStatusCode.OK, res.StatusCode);
    }
}
