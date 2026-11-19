using System.Dynamic;
using System.Runtime.ExceptionServices;
using System.Windows.Forms;
using OfficeAiChat.Adapters;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Tests for the Adapters layer that do not need a running Office: the real script runner pipeline,
/// the xl toolkit write guards, adapter selection and per-window document binding (with fake COM objects).
/// </summary>
public sealed class AdapterSecurityTests
{
    private static OfficeScriptGlobals NewGlobals(dynamic? targetRange = null)
    {
        return new OfficeScriptGlobals
        {
            app = new ExpandoObject(),
            doc = new ExpandoObject(),
            selection = new ExpandoObject(),
            targetRange = targetRange ?? new ExpandoObject(),
            Highlight = _ => { }
        };
    }

    [Fact]
    public void Runner_QueryThatWritesToDocument_IsRejected()
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile("targetRange.Value2 = 1;", readOnlyQuery: true);

        Assert.Null(script);
        Assert.Contains("office_query", error);
    }

    [Fact]
    public void Runner_InfiniteLoop_IsStoppedByTimeBudget()
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile("var i = 0; while (true) { i++; }");
        Assert.True(script is not null, error);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        Assert.Throws<TimeoutException>(() =>
            OfficeScriptRunner.ExecuteCompiled(script!, NewGlobals(), TimeSpan.FromMilliseconds(300)));
        Assert.True(sw.Elapsed < TimeSpan.FromSeconds(10));
    }

    [Fact]
    public void Runner_FormulaConcatenatedAtRuntime_NeverReachesCom()
    {
        IDictionary<string, object?> range = new ExpandoObject();
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(
            "var f = \"=WEB\" + \"SERVICE(1)\"; targetRange.Formula = f;");
        Assert.True(script is not null, error);

        Assert.Throws<InvalidOperationException>(() =>
            OfficeScriptRunner.ExecuteCompiled(script!, NewGlobals(range), TimeSpan.FromSeconds(5)));
        Assert.False(range.ContainsKey("Formula"));
    }

    [Fact]
    public void Runner_SafeFormula_IsWritten()
    {
        IDictionary<string, object?> range = new ExpandoObject();
        var (script, error) = OfficeScriptRunner.ValidateAndCompile("var n = 2; targetRange.Formula = \"=SUM(A1:A\" + n + \")\";");
        Assert.True(script is not null, error);

        OfficeScriptRunner.ExecuteCompiled(script!, NewGlobals(range), TimeSpan.FromSeconds(5));

        Assert.Equal("=SUM(A1:A2)", range["Formula"]);
    }

    [Fact]
    public void Toolkit_WriteValues_DangerousFormula_IsRejectedBeforeTouchingRange()
    {
        var toolkit = new ExcelScriptToolkit(new ExpandoObject());

        var ex = Assert.Throws<InvalidOperationException>(() =>
            toolkit.WriteValues(new ExpandoObject(), new object?[,] { { "ok", "=WEBSERVICE(\"http://x\")" } }));
        Assert.Contains("WEBSERVICE", ex.Message);
    }

    [Fact]
    public void Toolkit_ReadOnlyMode_RejectsWrites()
    {
        var toolkit = new ExcelScriptToolkit(new ExpandoObject(), isReadOnly: true);

        Assert.Throws<InvalidOperationException>(() =>
            toolkit.SetFormula2(new ExpandoObject(), "=SUM(1,2)"));
    }

    [Theory]
    [InlineData("Microsoft Excel", OfficeAppType.Excel)]
    [InlineData("Microsoft PowerPoint", OfficeAppType.PowerPoint)]
    [InlineData("Microsoft Word", OfficeAppType.Word)]
    public void Factory_PicksAdapterFromHostName(string hostName, OfficeAppType expected)
    {
        dynamic app = new ExpandoObject();
        app.Name = hostName;

        var adapter = OfficeAdapterFactory.Create((object)app, new Control());

        Assert.Equal(expected, adapter.AppType);
    }

    [Fact]
    public void WordAdapter_BoundToUnsavedWindow_GetsUniquePerDocumentId()
    {
        var (first, second) = RunSta(() =>
        {
            var a = new WordAdapter(new ExpandoObject(), new Control(), FakeWordWindow("Document1", ""));
            var b = new WordAdapter(new ExpandoObject(), new Control(), FakeWordWindow("Document1", ""));
            return (a.GetActiveDocumentPath(), b.GetActiveDocumentPath());
        });

        Assert.StartsWith("unsaved://Word/Document1/", first);
        Assert.NotEqual(first, second);
    }

    [Fact]
    public void WordAdapter_BoundToSavedWindow_UsesThatWindowsDocument()
    {
        var path = RunSta(() =>
        {
            dynamic app = new ExpandoObject();
            app.ActiveDocument = FakeDocument(@"C:\Other\Active.docx", @"C:\Other"); // must be ignored
            var adapter = new WordAdapter((object)app, new Control(), FakeWordWindow(@"C:\Docs\Mine.docx", @"C:\Docs"));
            return adapter.GetActiveDocumentPath();
        });

        Assert.Equal(@"C:\Docs\Mine.docx", path);
    }

    [Fact]
    public void WordAdapter_WindowClosed_ReportsNoDocumentInsteadOfUsingAnotherFile()
    {
        var result = RunSta(async () =>
        {
            var adapter = new WordAdapter(new ExpandoObject(), new Control(), new ClosedComObject());
            return await adapter.ReplacePinnedSelectionAsync("_OfficeAiPin_x", "text");
        }).GetAwaiter().GetResult();

        Assert.False(result);
    }

    [Fact]
    public void ExcelAdapter_BoundToWindow_UsesThatWindowsWorkbook()
    {
        var path = RunSta(() =>
        {
            dynamic window = new ExpandoObject();
            window.Parent = FakeDocument(@"C:\Data\Book.xlsx", @"C:\Data");
            var adapter = new ExcelAdapter(new ExpandoObject(), new Control(), (object)window);
            return adapter.GetActiveDocumentPath();
        });

        Assert.Equal(@"C:\Data\Book.xlsx", path);
    }

    private static object FakeWordWindow(string fullName, string path)
    {
        dynamic window = new ExpandoObject();
        window.Document = FakeDocument(fullName, path);
        return window;
    }

    private static object FakeDocument(string fullName, string path)
    {
        dynamic doc = new ExpandoObject();
        doc.FullName = fullName;
        doc.Path = path;
        doc.Name = Path.GetFileName(fullName);
        return doc;
    }

    /// <summary>Behaves like the RCW of a closed Office window: every member access throws.</summary>
    private sealed class ClosedComObject : DynamicObject
    {
        public override bool TryGetMember(GetMemberBinder binder, out object? result) =>
            throw new System.Runtime.InteropServices.COMException("The object invoked has disconnected from its clients.");
    }

    private static T RunSta<T>(Func<T> func)
    {
        T result = default!;
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try { result = func(); }
            catch (Exception ex) { error = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null)
        {
            ExceptionDispatchInfo.Throw(error);
        }

        return result;
    }
}
