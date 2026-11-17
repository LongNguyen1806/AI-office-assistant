using System.Runtime.CompilerServices;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Scripting;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class OfficeScriptSecurityTests : IDisposable
{
    private readonly string _tempDir;
    private readonly SessionManager _sessionStore;

    public OfficeScriptSecurityTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatScriptTests_" + Guid.NewGuid().ToString("N"));
        _sessionStore = new SessionManager(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    [Theory]
    [InlineData("System.IO.File.Delete(\"test.docx\");")]
    [InlineData("File.WriteAllText(\"a.txt\", \"x\");")]
    [InlineData("System.Diagnostics.Process.Start(\"cmd.exe\");")]
    [InlineData("var c = new HttpClient();")]
    [InlineData("[DllImport(\"user32.dll\")] static extern int Foo();")]
    [InlineData("#r \"System.IO.dll\"\napp.Quit();")]
    [InlineData("app.Quit();")]
    [InlineData("doc.Close(0);")]
    [InlineData("var d = doc; d.Close();")]
    [InlineData("doc.SaveCopyAs(\"copy.xlsx\");")]
    [InlineData("app.ExecuteExcel4Macro(\"EXEC(\\\"calc.exe\\\")\");")]
    [InlineData("doc.InlineShapes.AddOLEObject(\"Excel.Sheet\", \"a.xlsx\", false, false);")]
    [InlineData("shape.OLEFormat.DoVerb(-1);")]
    [InlineData("char q = '\"'; System.IO.File.Delete(\"x\"); char q2 = '\"';")]
    [InlineData("var r = \"\"\"hello\"\"\"; System.IO.File.Delete(\"x\");")]
    [InlineData("S\\u0079stem.IO.Fil\\u0065.Delete(\"x\");")]
    [InlineData("using static System.Environment; Exit(0);")]
    [InlineData("var a = AppDomain.CurrentDomain;")]
    [InlineData("var asm = typeof(object).Assembly;")]
    [InlineData("var m = typeof(object).GetMethod(\"ToString\");")]
    [InlineData("await System.Threading.Tasks.Task.Delay(10);")]
    public void Validate_DangerousScript_IsBlocked(string code)
    {
        var res = OfficeScriptSecurityValidator.Validate(code);

        Assert.False(res.IsValid);
        Assert.False(string.IsNullOrWhiteSpace(res.ErrorMessage));
    }

    [Fact]
    public void Validate_ValidWordComScriptWithVietnameseText_IsAllowed()
    {
        const string code = """
            targetRange.Font.Name = "Times New Roman";
            targetRange.Font.Size = 14;
            targetRange.Font.Bold = -1;
            targetRange.ParagraphFormat.Alignment = 1;
            var pathLen = doc.Path.Length;
            doc.Comments.Add(targetRange, "Kiểm tra lại File và Process theo quy định.");
            Highlight(targetRange);
            """;

        var res = OfficeScriptSecurityValidator.Validate(code);

        Assert.True(res.IsValid);
        Assert.Null(res.ErrorMessage);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_ScriptFailsThenSelfHealsOnRetry()
    {
        var officeMock = new Mock<IOfficeAdapter>();
        officeMock.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        officeMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Study\Test\Doc1.docx");
        officeMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Tài liệu Word");

        var pin = new PinnedSelection("pin_s1", OfficeAppType.Word, "Đoạn cần định dạng", "Vùng chọn Word", 4);
        officeMock.Setup(x => x.CaptureCurrentSelectionAsync()).ReturnsAsync(pin);

        officeMock.SetupSequence(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), "pin_s1"))
            .ReturnsAsync(new ScriptExecutionResult(false, "RuntimeBinderException: Bad enum arg"))
            .ReturnsAsync(new ScriptExecutionResult(true));

        var agyMock = new Mock<IAgyClient>();
        agyMock.SetupSequence(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(FakeStream("Đang định dạng.\n<office_script>\ntargetRange.Font.Size = 14;\n</office_script>", "conv_s1"))
            .Returns(FakeStream("Đã sửa lỗi script.\n<office_script>\ntargetRange.Font.Size = 14;\nHighlight(targetRange);\n</office_script>", "conv_s1"));

        var ctrl = new ChatController(agyMock.Object, officeMock.Object, _sessionStore);
        await ctrl.PinCurrentSelectionAsync();

        var result = await ctrl.SendMessageWithAutoEditAsync("Đổi cỡ chữ 14pt cho đoạn này");

        Assert.True(result.AutoApplied);
        Assert.Equal("script", result.AppliedAction);
        Assert.Null(ctrl.CurrentPin);
        officeMock.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), "pin_s1"), Times.Exactly(2));
        agyMock.Verify(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()), Times.Exactly(2));
    }

    private static async IAsyncEnumerable<AgyStreamEvent> FakeStream(
        string text,
        string convId,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, convId, null, true);
    }
}
