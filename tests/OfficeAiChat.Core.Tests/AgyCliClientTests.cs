using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class AgyCliClientTests
{
    [Fact]
    public void BuildStartInfo_LargePrompt_UsesStdinInsteadOfCommandLineArgument()
    {
        var largePrompt = "- Dữ liệu tiếng Việt\n" + new string('X', 45_000);
        var request = new AgyRequest(largePrompt, "gemini-3.8-flash");

        var psi = AgyCliClient.BuildStartInfo("agy.exe", request);

        Assert.True(psi.RedirectStandardInput);
        Assert.Equal(Encoding.UTF8.WebName, psi.StandardInputEncoding?.WebName);
        Assert.Empty(psi.StandardInputEncoding!.GetPreamble());
        Assert.Contains("--output-format", psi.ArgumentList);
        Assert.Contains("stream-json", psi.ArgumentList);
        Assert.Contains("--input-format", psi.ArgumentList);
        Assert.Contains("text", psi.ArgumentList);
        Assert.DoesNotContain(psi.ArgumentList, arg => arg.StartsWith("--print", StringComparison.Ordinal));
        Assert.DoesNotContain(psi.ArgumentList, arg => arg.Length > 200);
    }

    [Fact]
    public void BuildStartInfo_OptionalFlags_IncludedWhenProvided()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "office-aichat-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try
        {
            var request = new AgyRequest(
                Prompt: "hello",
                Model: "model-a",
                ConversationId: "conv-123",
                LinkedFolderPath: tempDir,
                TimeoutSeconds: 60,
                Effort: "high");

            var psi = AgyCliClient.BuildStartInfo("agy.exe", request);

            Assert.Equal(tempDir, psi.WorkingDirectory);
            Assert.Equal(
                ["--output-format", "stream-json", "--input-format", "text", "--model", "model-a", "--effort", "high", "--conversation", "conv-123", "--add-dir", tempDir],
                psi.ArgumentList);
        }
        finally
        {
            Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void BuildStartInfo_SingleLinkedFile_UsesParentDirectory()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "office-aichat-file-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        var linkedFile = Path.Combine(tempDir, "BangGia.xlsx");
        File.WriteAllText(linkedFile, "dummy");
        try
        {
            var request = new AgyRequest("hello", "model-a", LinkedFolderPath: linkedFile);
            var psi = AgyCliClient.BuildStartInfo("agy.exe", request);

            Assert.Equal(tempDir, psi.WorkingDirectory);
            var addDirIdx = psi.ArgumentList.IndexOf("--add-dir");
            Assert.True(addDirIdx >= 0);
            Assert.Equal(tempDir, psi.ArgumentList[addDirIdx + 1]);
        }
        finally
        {
            Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public async Task StreamPromptAsync_LargeUnicodePrompt_StreamsViaStdinWithoutCommandLineLimit()
    {
        var tempCmd = Path.Combine(Path.GetTempPath(), $"mock-agy-{Guid.NewGuid():N}.cmd");
        await File.WriteAllTextAsync(
            tempCmd,
            """
            @echo off
            powershell -NoProfile -Command "[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); $reader = [System.IO.StreamReader]::new([Console]::OpenStandardInput(), [System.Text.UTF8Encoding]::new($false)); $text = $reader.ReadToEnd(); $firstLine = ($text -split '\r?\n')[0]; $b64 = [Convert]::ToBase64String([System.Text.UTF8Encoding]::new($false).GetBytes($firstLine)); $obj = @{ event = 'result'; result = @{ conversation_id = 'conv-large'; status = 'SUCCESS'; response = ('len=' + $text.Length + ';b64=' + $b64) } }; $obj | ConvertTo-Json -Compress -Depth 4"
            """,
            Encoding.ASCII);

        try
        {
            const string firstLine = "Bảng lương";
            var largePrompt = firstLine + "\n" + new string('A', 40_000);
            var client = new AgyCliClient(() => tempCmd);
            var events = new List<AgyStreamEvent>();

            await foreach (var ev in client.StreamPromptAsync(new AgyRequest(largePrompt, "test-model", TimeoutSeconds: 30)))
            {
                events.Add(ev);
            }

            var finalEvent = Assert.Single(events);
            Assert.True(finalEvent.IsComplete);
            Assert.Null(finalEvent.ErrorMessage);
            Assert.Equal("conv-large", finalEvent.ConversationId);
            var expectedB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(firstLine));
            Assert.Equal($"len={largePrompt.Length};b64={expectedB64}", finalEvent.TextDelta);
        }
        finally
        {
            if (File.Exists(tempCmd))
            {
                File.Delete(tempCmd);
            }
        }
    }

    [Fact]
    public async Task StreamPromptAsync_ExitZeroWithNoOutput_EmitsErrorEvent()
    {
        var tempCmd = Path.Combine(Path.GetTempPath(), $"mock-agy-empty-{Guid.NewGuid():N}.cmd");
        await File.WriteAllTextAsync(tempCmd, "@echo off\r\nexit /b 0\r\n", Encoding.ASCII);

        try
        {
            var client = new AgyCliClient(() => tempCmd);
            var events = new List<AgyStreamEvent>();

            await foreach (var ev in client.StreamPromptAsync(new AgyRequest("hello", "test-model", TimeoutSeconds: 10)))
            {
                events.Add(ev);
            }

            var finalEvent = Assert.Single(events);
            Assert.True(finalEvent.IsComplete);
            Assert.False(string.IsNullOrWhiteSpace(finalEvent.ErrorMessage));
        }
        finally
        {
            if (File.Exists(tempCmd))
            {
                File.Delete(tempCmd);
            }
        }
    }
}
