using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using Moq;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Server capacity errors (503 "No capacity") must stop the turn right away with a clear message,
/// keep the same agy conversation, and never leave the user waiting until the timeout.
/// </summary>
public sealed class ServerCapacityTests : IDisposable
{
    private const string CapacityError =
        "API error (attempt 1): UNAVAILABLE (code 503): No capacity available for model gemini-3.8-flash-medium on the server";

    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatCap_" + Guid.NewGuid().ToString("N"));
    private readonly SessionManager _store;
    private readonly Mock<IOfficeAdapter> _office = new();

    public ServerCapacityTests()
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
    public async Task CapacityError_StopsTurn_KeepsConversation_AndIsNotRetried()
    {
        var calls = 0;
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest _, CancellationToken _) =>
            {
                calls++;
                return Error(CapacityError);
            });

        var ctrl = new ChatController(agy.Object, _office.Object, _store);
        ctrl.ActiveSession.AgyConversationId = "conv-keep";

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => ctrl.SendMessageWithAutoEditAsync("Tóm tắt"));

        Assert.Contains("No capacity", ex.Message);
        Assert.Equal(1, calls);
        Assert.Equal("conv-keep", ctrl.ActiveSession.AgyConversationId);
        _office.Verify(x => x.ExecuteOfficeScriptAsync(It.IsAny<string>(), It.IsAny<string?>()), Times.Never);
    }

    [Fact]
    public async Task FailedFirstTurn_KeepsAndPersistsTheNewAgyConversation_SoDeleteCanRemoveIt()
    {
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Returns((AgyRequest _, CancellationToken _) => CreatedThenFailed("conv-created-by-agy", CapacityError));

        var ctrl = new ChatController(agy.Object, _office.Object, _store);
        Assert.Null(ctrl.ActiveSession.AgyConversationId);

        await Assert.ThrowsAsync<InvalidOperationException>(() => ctrl.SendMessageWithAutoEditAsync("Tóm tắt"));

        Assert.Equal("conv-created-by-agy", ctrl.ActiveSession.AgyConversationId);
        Assert.Equal("conv-created-by-agy", _store.LoadSession(ctrl.ActiveSession.Id)?.AgyConversationId);
    }

    private static async IAsyncEnumerable<AgyStreamEvent> CreatedThenFailed(string convId, string error, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(null, convId, null, false);
        yield return new AgyStreamEvent(null, null, error, true);
    }

    [Fact]
    public void Hint_ForCapacityError_SaysStoppedAndSessionKept()
    {
        var text = AgyErrorHints.Explain(CapacityError);

        Assert.Contains("Đã dừng", text);
        Assert.Contains("Phiên chat vẫn giữ nguyên", text);
        Assert.Contains(CapacityError, text);
    }

    [Theory]
    [InlineData("I1119 23:12:07.410572 782 run.go:317] Run: attempt 1 failed (UNAVAILABLE (code 503): No capacity available for model gemini-3.8-flash-medium on the server), retrying in 56.2s",
        "UNAVAILABLE (code 503): No capacity available for model gemini-3.8-flash-medium on the server")]
    [InlineData("W ... No capacity available for model x on the server", "No capacity available for model x on the server")]
    [InlineData("I1119 http_helpers.go:709] URL: https://daily-cloudcode-pa.googleapis.com/v1internal:streamGenerateContent", null)]
    [InlineData("E1119 errorreport.go:285] error getting token source: You are not logged into Antigravity.", null)]
    public void DetectServerCapacityError_FindsOnlyCapacityFailures(string logLine, string? expected)
    {
        Assert.Equal(expected, AgyCliClient.DetectServerCapacityError(logLine));
    }

    [Fact]
    public void BuildStartInfo_WithLogFile_PassesLogFileFlag()
    {
        var psi = AgyCliClient.BuildStartInfo("agy", new AgyRequest("hi", "m"), @"C:\logs\run.log");

        var idx = psi.ArgumentList.IndexOf("--log-file");
        Assert.True(idx >= 0);
        Assert.Equal(@"C:\logs\run.log", psi.ArgumentList[idx + 1]);
    }

    /// <summary>
    /// End-to-end with a fake agy that logs a 503 and then "retries" silently for 60 s (like the real CLI):
    /// the client must stop within a few seconds and report the server error, not wait for the timeout.
    /// </summary>
    [Fact]
    public async Task SilentServerRetry_IsDetectedFromLog_AndStoppedQuickly()
    {
        var dir = Path.Combine(Path.GetTempPath(), "mock-agy-503-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var ps1 = Path.Combine(dir, "agy.ps1");
        var cmd = Path.Combine(dir, "agy.cmd");
        await File.WriteAllTextAsync(ps1,
            "$i = [Array]::IndexOf($args, '--log-file'); $log = $args[$i + 1]\r\n" +
            "Add-Content -Path $log -Value 'I1119 23:12:07 782 run.go:317] Run: attempt 1 failed (UNAVAILABLE (code 503): No capacity available for model m on the server), retrying in 56s'\r\n" +
            "Start-Sleep -Seconds 60\r\n",
            Encoding.ASCII);
        await File.WriteAllTextAsync(cmd, $"@echo off\r\npowershell -NoProfile -ExecutionPolicy Bypass -File \"{ps1}\" %*\r\n", Encoding.ASCII);

        try
        {
            var client = new AgyCliClient(() => cmd);
            var events = new List<AgyStreamEvent>();
            var sw = Stopwatch.StartNew();

            await foreach (var ev in client.StreamPromptAsync(new AgyRequest("hello", "m", TimeoutSeconds: 120)))
            {
                events.Add(ev);
            }

            sw.Stop();
            var last = Assert.Single(events);
            Assert.True(last.IsComplete);
            Assert.Contains("No capacity", last.ErrorMessage);
            Assert.True(sw.Elapsed < TimeSpan.FromSeconds(20), $"took {sw.Elapsed}");
        }
        finally
        {
            try { Directory.Delete(dir, recursive: true); } catch { }
        }
    }

    private static async IAsyncEnumerable<AgyStreamEvent> Error(string message, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(null, null, message, true);
    }
}
