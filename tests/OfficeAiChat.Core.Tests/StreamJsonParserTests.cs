using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class StreamJsonParserTests
{
    [Fact]
    public void ParseLine_EmptyOrWhitespace_ReturnsNull()
    {
        Assert.Null(StreamJsonParser.ParseLine(null));
        Assert.Null(StreamJsonParser.ParseLine("   "));
    }

    [Fact]
    public void ParseLine_AgyInitEvent_ExtractsConversationId()
    {
        const string line = """{"event":"init","conversation_id":"c9b3c9d9-32b4-4a6e-b1b7-21edb2c296fa","init":{"model":"gemini-3.8-flash-low"}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Null(ev.TextDelta);
        Assert.Equal("c9b3c9d9-32b4-4a6e-b1b7-21edb2c296fa", ev.ConversationId);
        Assert.False(ev.IsComplete);
    }

    [Fact]
    public void ParseLine_AgyStepUpdateAgentResponse_ExtractsVietnameseDelta()
    {
        const string line = """{"event":"step_update","step_update":{"conversation_id":"conv_abc123","step_index":1,"state":"ACTIVE","step_type":"agent_response","text_delta":"Cột bê tông đạt chuẩn."}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Equal("Cột bê tông đạt chuẩn.", ev.TextDelta);
        Assert.Equal("conv_abc123", ev.ConversationId);
        Assert.Null(ev.ErrorMessage);
        Assert.False(ev.IsComplete);
    }

    [Fact]
    public void ParseLine_AgyStepUpdateUserInput_DoesNotEmitTextDelta()
    {
        const string line = """{"event":"step_update","step_update":{"conversation_id":"conv_abc123","step_index":0,"state":"DONE","step_type":"user_input"}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Null(ev.TextDelta);
        Assert.Equal("conv_abc123", ev.ConversationId);
    }

    [Fact]
    public void ParseLine_AgyResultSuccess_MarksComplete()
    {
        const string line = """{"event":"result","result":{"conversation_id":"sess_99","status":"SUCCESS","response":"Hoàn tất"}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Equal("Hoàn tất", ev.TextDelta);
        Assert.Equal("sess_99", ev.ConversationId);
        Assert.Null(ev.ErrorMessage);
        Assert.True(ev.IsComplete);
    }

    [Fact]
    public void ParseLine_AgyResultError_ExtractsErrorMessage()
    {
        const string line = """{"event":"result","result":{"conversation_id":"sess_99","status":"ERROR","response":"","error":"Error: empty prompt"}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Equal("Error: empty prompt", ev.ErrorMessage);
        Assert.Equal("sess_99", ev.ConversationId);
        Assert.True(ev.IsComplete);
    }

    [Fact]
    public void ParseLine_PlainTextLine_PassesThrough()
    {
        var ev = StreamJsonParser.ParseLine("Dòng văn bản thuần");

        Assert.NotNull(ev);
        Assert.Equal("Dòng văn bản thuần", ev.TextDelta);
        Assert.False(ev.IsComplete);
    }

    [Fact]
    public void ParseLine_MalformedJson_ReturnsNullSafely()
    {
        Assert.Null(StreamJsonParser.ParseLine("{broken_json"));
    }

    [Fact]
    public void ParseLine_ResultErrorAsObject_ExtractsMessage()
    {
        const string line = """{"event":"result","result":{"conversation_id":"sess_obj","status":"ERROR","error":{"message":"Quota exceeded"}}}""";
        var ev = StreamJsonParser.ParseLine(line);

        Assert.NotNull(ev);
        Assert.Equal("Quota exceeded", ev.ErrorMessage);
        Assert.Equal("sess_obj", ev.ConversationId);
        Assert.True(ev.IsComplete);
    }
}

public sealed class AgyErrorHintsTests
{
    [Xunit.Theory]
    [Xunit.InlineData("invalid model selection (--model \"gemini-3.8-flash-medium\" --effort \"\"): model gemini-3.8-flash-medium is not recognized as a known model or custom model in settings", "danh sách model")]
    [Xunit.InlineData("dial tcp: lookup daily-cloudcode-pa.googleapis.com: no such host", "Internet")]
    [Xunit.InlineData("error getting token source: You are not logged into Antigravity.", "đăng nhập")]
    public void Explain_KnownAgyErrors_AddVietnameseHintAndKeepDetails(string raw, string expectedHint)
    {
        var text = OfficeAiChat.Core.Agy.AgyErrorHints.Explain(raw);

        Xunit.Assert.Contains(expectedHint, text);
        Xunit.Assert.Contains(raw, text);
    }

    [Xunit.Fact]
    public void Explain_UnknownError_IsReturnedUnchanged()
    {
        Xunit.Assert.Equal("something else", OfficeAiChat.Core.Agy.AgyErrorHints.Explain("something else"));
    }
}
