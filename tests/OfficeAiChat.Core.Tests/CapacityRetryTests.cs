using System.Runtime.CompilerServices;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// When a long agy conversation is rejected with 503 "No capacity", the turn is retried once in a fresh
/// conversation (with a short recap) instead of forcing the user to delete the session.
/// </summary>
public sealed class CapacityRetryTests : IDisposable
{
    private const string CapacityError =
        "API error (attempt 1): UNAVAILABLE (code 503): No capacity available for model gemini-3.8-flash-medium on the server";

    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatCap_" + Guid.NewGuid().ToString("N"));
    private readonly SessionManager _store;
    private readonly Mock<IOfficeAdapter> _office = new();
    private readonly List<AgyRequest> _requests = [];

    public CapacityRetryTests()
    {
        _store = new SessionManager(_tempDir);
        _office.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        _office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\Report.docx");
        _office.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Ngữ cảnh");
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    [Fact]
    public async Task CapacityErrorInOldConversation_RetriesInFreshConversationWithRecap()
    {
        var responses = new Queue<IAsyncEnumerable<AgyStreamEvent>>([
            Error(CapacityError),
            Text("Bảng tóm tắt đã sẵn sàng.", "conv-new")
        ]);
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest r, CancellationToken _) => Record(r, responses.Dequeue()));

        var ctrl = new ChatController(agy.Object, _office.Object, _store);
        ctrl.ActiveSession.AgyConversationId = "conv-old-long";
        ctrl.ActiveSession.Messages.Add(new ChatMessage("user", "Lượt trước", DateTimeOffset.UtcNow));

        var result = await ctrl.SendMessageWithAutoEditAsync("Tóm tắt file srs");

        Assert.Equal("Bảng tóm tắt đã sẵn sàng.", result.ExplanationText);
        Assert.Equal(2, _requests.Count);
        Assert.Equal("conv-old-long", _requests[0].ConversationId);
        Assert.Null(_requests[1].ConversationId);
        Assert.Contains("[TÓM TẮT CÁC LƯỢT TRAO ĐỔI GẦN ĐÂY", _requests[1].Prompt);
        Assert.Equal("conv-new", ctrl.ActiveSession.AgyConversationId);
    }

    [Fact]
    public async Task CapacityErrorOnFreshConversation_IsNotRetriedAndSurfacesError()
    {
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest r, CancellationToken _) => Record(r, Error(CapacityError)));

        var ctrl = new ChatController(agy.Object, _office.Object, _store);

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => ctrl.SendMessageWithAutoEditAsync("Xin chào"));

        Assert.Contains("No capacity", ex.Message);
        Assert.Single(_requests);
    }

    [Fact]
    public async Task QuotaOrOtherErrors_AreNotRetried_AndConversationIsKept()
    {
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest r, CancellationToken _) => Record(r, Error("RESOURCE_EXHAUSTED (code 429): quota exceeded")));

        var ctrl = new ChatController(agy.Object, _office.Object, _store);
        ctrl.ActiveSession.AgyConversationId = "conv-keep";

        await Assert.ThrowsAsync<InvalidOperationException>(() => ctrl.SendMessageWithAutoEditAsync("Xin chào"));

        Assert.Single(_requests);
        Assert.Equal("conv-keep", ctrl.ActiveSession.AgyConversationId);
    }

    [Theory]
    [InlineData(CapacityError, true)]
    [InlineData("UNAVAILABLE (code 503): backend busy", true)]
    [InlineData("RESOURCE_EXHAUSTED (code 429)", false)]
    [InlineData("dial tcp: no such host", false)]
    public void IsServerCapacityError_ClassifiesMessages(string message, bool expected)
    {
        Assert.Equal(expected, ChatController.IsServerCapacityError(message));
    }

    private IAsyncEnumerable<AgyStreamEvent> Record(AgyRequest request, IAsyncEnumerable<AgyStreamEvent> stream)
    {
        _requests.Add(request);
        return stream;
    }

    private static async IAsyncEnumerable<AgyStreamEvent> Error(string message, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(null, null, message, true);
    }

    private static async IAsyncEnumerable<AgyStreamEvent> Text(string text, string convId, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, convId, null, true);
    }
}
