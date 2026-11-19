using System.Runtime.CompilerServices;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class ChatControllerTests : IDisposable
{
    private readonly string _tempDir;
    private readonly SessionManager _sessionStore;
    private readonly Mock<IOfficeAdapter> _officeMock;
    private readonly Mock<IAgyClient> _agyMock;

    public ChatControllerTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatCtrl_" + Guid.NewGuid().ToString("N"));
        _sessionStore = new SessionManager(_tempDir);
        _officeMock = new Mock<IOfficeAdapter>();
        _officeMock.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        _officeMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Study\Test\Doc1.docx");
        _officeMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Ngữ cảnh tài liệu mẫu");

        _agyMock = new Mock<IAgyClient>();
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    [Fact]
    public async Task SendMessage_WithoutPin_DoesNotIncludeSelection()
    {
        AgyRequest? capturedRequest = null;
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Callback<AgyRequest, CancellationToken>((req, _) => capturedRequest = req)
            .Returns(FakeStream("```text\nNội dung mới\n```", "conv_1"));

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);
        var response = await ctrl.SendMessageAsync("Viết giúp tôi phần mở đầu");

        Assert.NotNull(capturedRequest);
        Assert.DoesNotContain("[VÙNG ĐÃ GHIM", capturedRequest.Prompt);
        Assert.Equal("conv_1", ctrl.ActiveSession.AgyConversationId);
        Assert.Equal("Nội dung mới", PromptBuilder.ExtractApplicableText(response));
    }

    [Fact]
    public async Task ExplicitPin_ThenSend_ThenReplace_AutoUnpins()
    {
        var pin = new PinnedSelection("pin_1", OfficeAppType.Word, "Đoạn văn gốc", "Đoạn 2", 3);
        _officeMock.Setup(x => x.CaptureCurrentSelectionAsync()).ReturnsAsync(pin);
        _officeMock.Setup(x => x.ReplacePinnedSelectionAsync("pin_1", "Đoạn văn đã sửa")).ReturnsAsync(true);

        AgyRequest? capturedRequest = null;
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Callback<AgyRequest, CancellationToken>((req, _) => capturedRequest = req)
            .Returns(FakeStream("```text\nĐoạn văn đã sửa\n```", "conv_2"));

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);

        var pinned = await ctrl.PinCurrentSelectionAsync();
        Assert.NotNull(pinned);
        Assert.Equal("pin_1", ctrl.CurrentPin?.PinId);

        var response = await ctrl.SendMessageAsync("Sửa trang trọng hơn");
        Assert.Contains("Đoạn văn gốc", capturedRequest!.Prompt);

        var applicable = PromptBuilder.ExtractApplicableText(response);
        var replaced = await ctrl.ApplyReplacePinnedAsync(applicable);

        Assert.True(replaced);
        Assert.Null(ctrl.CurrentPin);
        _officeMock.Verify(x => x.ReleasePinAsync("pin_1"), Times.Once);
    }

    [Fact]
    public async Task ApplyReplace_WithoutPin_ReturnsFalse()
    {
        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);
        var result = await ctrl.ApplyReplacePinnedAsync("abc");
        Assert.False(result);
    }

    [Fact]
    public async Task SendMessage_DeduplicatesFinalResultWhenDeltasAlreadyStreamed()
    {
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(FakeStreamWithFinalDuplicate("Đoạn ", "mới", "conv_dup"));

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);
        var streamed = new List<string>();
        var response = await ctrl.SendMessageAsync("Sửa", onTextDelta: streamed.Add);

        Assert.Equal("Đoạn mới", response);
        Assert.Equal(["Đoạn ", "mới"], streamed);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_OfficeEditReplace_AppliesDirectlyAndUnpins()
    {
        var pin = new PinnedSelection(
            "pin_edit",
            OfficeAppType.Word,
            "Đoạn gốc chưa chuẩn",
            "Vùng chọn Word",
            4,
            "Font Times New Roman, 12pt",
            "<b>Đoạn gốc</b> chưa chuẩn");
        _officeMock.Setup(x => x.CaptureCurrentSelectionAsync()).ReturnsAsync(pin);
        _officeMock.Setup(x => x.GetDocumentContextAsync("pin_edit")).ReturnsAsync("Tài liệu: Doc1.docx");
        _officeMock.Setup(x => x.ReplacePinnedSelectionAsync("pin_edit", "<b>Đoạn mới</b> đã chuẩn hóa")).ReturnsAsync(true);

        AgyRequest? captured = null;
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Callback<AgyRequest, CancellationToken>((req, _) => captured = req)
            .Returns(FakeStream(
                "Đã điều chỉnh theo văn phong hành chính.\n<office_edit action=\"replace\">\n<b>Đoạn mới</b> đã chuẩn hóa\n</office_edit>",
                "conv_auto"));

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);
        await ctrl.PinCurrentSelectionAsync();

        var result = await ctrl.SendMessageWithAutoEditAsync("Sửa lại đoạn này cho chuẩn");

        Assert.NotNull(captured);
        Assert.Contains("[BỐ CỤC & NGỮ CẢNH TÀI LIỆU ĐANG MỞ]", captured.Prompt);
        Assert.Contains("Font Times New Roman, 12pt", captured.Prompt);
        Assert.True(result.AutoApplied);
        Assert.Equal("replace", result.AppliedAction);
        Assert.Equal("Đã điều chỉnh theo văn phong hành chính.", result.ExplanationText);
        Assert.Null(ctrl.CurrentPin);
        _officeMock.Verify(x => x.ReplacePinnedSelectionAsync("pin_edit", "<b>Đoạn mới</b> đã chuẩn hóa"), Times.Once);
        _officeMock.Verify(x => x.ReleasePinAsync("pin_edit"), Times.Once);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_PureQuestion_DoesNotModifyDocument()
    {
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(FakeStream("### Giải thích\n* **Sai số** là chênh lệch đo đạc.", "conv_qa"));

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);
        var result = await ctrl.SendMessageWithAutoEditAsync("Giải thích giúp tôi mục này");

        Assert.False(result.AutoApplied);
        Assert.Null(result.AppliedAction);
        _officeMock.Verify(x => x.ReplacePinnedSelectionAsync(It.IsAny<string>(), It.IsAny<string>()), Times.Never);
        _officeMock.Verify(x => x.InsertAfterPinnedOrCursorAsync(It.IsAny<string?>(), It.IsAny<string>()), Times.Never);
    }

    [Fact]
    public async Task ClearHighlightAndUndo_DelegateToOfficeAdapter()
    {
        _officeMock.Setup(x => x.ClearLastHighlightAsync()).ReturnsAsync(true);
        _officeMock.Setup(x => x.UndoLastActionAsync()).ReturnsAsync(true);

        var ctrl = new ChatController(_agyMock.Object, _officeMock.Object, _sessionStore);

        Assert.True(await ctrl.ClearLastHighlightAsync());
        Assert.True(await ctrl.UndoLastEditAsync());
        _officeMock.Verify(x => x.ClearLastHighlightAsync(), Times.Once);
        _officeMock.Verify(x => x.UndoLastActionAsync(), Times.Once);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_ExcelQueryLoop_FeedsResultBackToAgyAndAnswers()
    {
        var excelMock = new Mock<IOfficeAdapter>();
        excelMock.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        excelMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Book1.xlsx");
        excelMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>()))
            .ReturnsAsync("Workbook: Book1.xlsx | Sheet đang mở: IN8");

        var pin = new PinnedSelection("pin_xl", OfficeAppType.Excel, "K9: 12.17", "IN8!K9:K59", 2);
        excelMock.Setup(x => x.CaptureCurrentSelectionAsync()).ReturnsAsync(pin);
        excelMock.Setup(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), "pin_xl"))
            .ReturnsAsync(new ScriptExecutionResult(
                true,
                null,
                "=SERIES(IN8!$K$7,IN8!$K$9:$K$59,IN8!$A$9:$A$59,11)"));

        var requests = new List<AgyRequest>();
        var callCount = 0;
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Callback<AgyRequest, CancellationToken>((req, _) => requests.Add(req))
            .Returns(() =>
            {
                callCount++;
                return callCount == 1
                    ? FakeStream("<office_query>\nPrint(doc.ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).Formula);\n</office_query>", "conv_xl")
                    : FakeStream("Khớp 100%: Chu kỳ 38 đang lấy dữ liệu từ `IN8!$K$9:$K$59`.", "conv_xl");
            });

        var ctrl = new ChatController(_agyMock.Object, excelMock.Object, _sessionStore);
        await ctrl.PinCurrentSelectionAsync();

        var result = await ctrl.SendMessageWithAutoEditAsync("Kiểm tra cột này đã khớp biểu đồ chưa?");

        excelMock.Verify(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), "pin_xl"), Times.Once);
        excelMock.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Never);
        Assert.Equal(2, requests.Count);
        Assert.Contains("=SERIES(IN8!$K$7,IN8!$K$9:$K$59,IN8!$A$9:$A$59,11)", requests[1].Prompt);
        Assert.NotNull(ctrl.CurrentPin);
        Assert.False(result.AutoApplied);
        Assert.Contains("Khớp 100%", result.ExplanationText);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_ExcelQueryLoop_SupportsUpToSixRounds()
    {
        var excelMock = new Mock<IOfficeAdapter>();
        excelMock.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        excelMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\MultiSheet.xlsx");
        excelMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>()))
            .ReturnsAsync("Workbook: MultiSheet.xlsx | Sheet đang mở: Sheet1");

        var queryRound = 0;
        excelMock.Setup(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(() =>
            {
                queryRound++;
                return new ScriptExecutionResult(true, null, $"QueryResultRound_{queryRound}");
            });

        var callCount = 0;
        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(() =>
            {
                callCount++;
                return callCount <= 6
                    ? FakeStream($"<office_query>Print({callCount});</office_query>", "conv_q6")
                    : FakeStream("Hoàn tất kiểm tra đủ 6 vòng dữ liệu.", "conv_q6");
            });

        var ctrl = new ChatController(_agyMock.Object, excelMock.Object, _sessionStore);
        var result = await ctrl.SendMessageWithAutoEditAsync("Kiểm tra nhiều sheet liên tiếp");

        excelMock.Verify(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Exactly(6));
        Assert.Equal(7, callCount);
        Assert.Contains("Hoàn tất kiểm tra đủ 6 vòng dữ liệu.", result.ExplanationText);
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_SameIdempotencyKey_DoesNotReExecuteWriteScript()
    {
        var excelMock = new Mock<IOfficeAdapter>();
        excelMock.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        excelMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Book1.xlsx");
        excelMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>()))
            .ReturnsAsync("Workbook: Book1.xlsx");
        excelMock.Setup(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(new ScriptExecutionResult(true, null, "OK"));

        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(() => FakeStream("Đã cập nhật.\n<office_script>targetRange.Value2 = 1;</office_script>", "conv_idem"));

        var ctrl = new ChatController(_agyMock.Object, excelMock.Object, _sessionStore);

        var first = await ctrl.SendMessageWithAutoEditAsync("Cập nhật ô", idempotencyKey: "turn_001");
        var duplicate = await ctrl.SendMessageWithAutoEditAsync("Cập nhật ô", idempotencyKey: "turn_001");
        var nextTurn = await ctrl.SendMessageWithAutoEditAsync("Cập nhật ô", idempotencyKey: "turn_002");

        excelMock.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Exactly(2));
        Assert.True(first.AutoApplied);
        Assert.True(duplicate.AutoApplied);
        Assert.True(nextTurn.AutoApplied);
    }

    [Fact]
    public void PromptBuilder_ExcelRulesAndSkill_IncludeExcelComApiAndQueryGuidance()
    {
        var rules = PromptBuilder.BuildRules(OfficeAppType.Excel);
        Assert.Contains("ChartObjects", rules);
        Assert.Contains("SeriesCollection", rules);
        Assert.Contains("<office_query>", rules);
        Assert.Contains("excel-advanced", rules);
        Assert.Contains("CHỐNG ẢO GIÁC", rules);
        Assert.DoesNotContain("doc.Tables.Add", rules);

        var prompt = PromptBuilder.BuildExcelAdvancedSkill();
        Assert.StartsWith("---", prompt);
        Assert.Contains("name: excel-advanced", prompt);
        Assert.Contains("xl.InspectSchema", prompt);
        Assert.Contains("xl.QuerySql", prompt);
        Assert.Contains("xl.FindFormulaErrors", prompt);
        Assert.Contains("xl.FindHardcodedInFormulaColumns", prompt);
        Assert.Contains("xl.ReconcileTables", prompt);
        Assert.Contains("xl.CreatePivotTable", prompt);
        Assert.Contains("xl.SortRange", prompt);
        Assert.Contains("xl.SetupPrintPage", prompt);
        Assert.Contains("xl.CreateChart", prompt);
        Assert.Contains("xl.AddSeries", prompt);
        Assert.Contains("xl.ConfigureAxis", prompt);
        Assert.Contains("xl.InspectChart", prompt);
        Assert.Contains("_excel_row", prompt);
        Assert.DoesNotContain("doc.Tables.Add", prompt);
    }

    [Fact]
    public void PromptBuilder_WithSingleLinkedFile_MarksFileContext()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), "office-aichat-ref-" + Guid.NewGuid().ToString("N") + ".txt");
        File.WriteAllText(tempFile, "data");
        try
        {
            var prompt = PromptBuilder.Build(
                "Đọc file",
                pinnedSelection: null,
                linkedFolderPath: tempFile,
                useLinkedFolder: true,
                documentContext: "Workbook: test.xlsx",
                appType: OfficeAppType.Excel);

            Assert.Contains($"[FILE TÀI LIỆU LIÊN KẾT]: {tempFile}", prompt);
        }
        finally
        {
            File.Delete(tempFile);
        }
    }

    [Fact]
    public async Task SendMessageWithAutoEdit_CancelledDuringQuery_ThrowsOperationCanceled()
    {
        var cts = new CancellationTokenSource();
        var excelMock = new Mock<IOfficeAdapter>();
        excelMock.Setup(x => x.AppType).Returns(OfficeAppType.Excel);
        excelMock.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Book1.xlsx");
        excelMock.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Workbook: Book1.xlsx");
        excelMock.Setup(x => x.ExecuteOfficeQueryAsync(It.IsAny<string>(), It.IsAny<string?>()))
            .ReturnsAsync(() =>
            {
                cts.Cancel();
                return new ScriptExecutionResult(true, null, "partial");
            });

        _agyMock.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns(() => FakeStream("<office_query>Print(1);</office_query>", "conv_cancel"));

        var ctrl = new ChatController(_agyMock.Object, excelMock.Object, _sessionStore);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            ctrl.SendMessageWithAutoEditAsync("Đọc dữ liệu", cancellationToken: cts.Token));
    }

    [Fact]
    public void PromptBuilder_ParseResponse_ScriptContainingQueryLiteral_ReturnsScript()
    {
        const string response = """
            Đang cập nhật sheet.
            <office_script>
            var note = "<office_query>ignored</office_query>";
            targetRange.Value2 = note;
            </office_script>
            """;

        var parsed = PromptBuilder.ParseResponse(response);

        Assert.Equal("script", parsed.Action);
        Assert.NotNull(parsed.ScriptCode);
        Assert.Null(parsed.QueryCode);
        Assert.Contains("<office_query>ignored</office_query>", parsed.ScriptCode);
    }

    [Fact]
    public void PromptBuilder_ExtractApplicableText_MarkdownFence_StripsLanguageHint()
    {
        const string response = "```markdown\nNội dung chuẩn\n```";

        var extracted = PromptBuilder.ExtractApplicableText(response);

        Assert.Equal("Nội dung chuẩn", extracted);
    }

    [Fact]
    public void AppSettings_Load_PreservesConfiguredTimeoutBetween10And60()
    {
        var cfgPath = Path.Combine(_tempDir, "config.json");
        var settings = new AppSettings { TimeoutSeconds = 45 };
        settings.Save(cfgPath);

        var reloaded = AppSettings.Load(cfgPath);

        Assert.Equal(45, reloaded.TimeoutSeconds);
    }

    private static async IAsyncEnumerable<AgyStreamEvent> FakeStream(
        string text,
        string convId,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, convId, null, true);
    }

    private static async IAsyncEnumerable<AgyStreamEvent> FakeStreamWithFinalDuplicate(
        string chunk1,
        string chunk2,
        string convId,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(chunk1, convId, null, false);
        yield return new AgyStreamEvent(chunk2, convId, null, false);
        yield return new AgyStreamEvent(chunk1 + chunk2, convId, null, true);
    }
}
