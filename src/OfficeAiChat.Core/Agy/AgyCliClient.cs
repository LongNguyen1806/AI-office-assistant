using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Executes agy CLI asynchronously and streams parsed NDJSON events.
/// </summary>
public sealed class AgyCliClient : IAgyClient
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
    private readonly Func<string> _executablePathProvider;

    public AgyCliClient(Func<string> executablePathProvider)
    {
        _executablePathProvider = executablePathProvider;
    }

    public async IAsyncEnumerable<AgyStreamEvent> StreamPromptAsync(
        AgyRequest request,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        var exePath = _executablePathProvider();
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        if (request.TimeoutSeconds > 0)
        {
            timeoutCts.CancelAfter(TimeSpan.FromSeconds(request.TimeoutSeconds));
        }

        var psi = BuildStartInfo(exePath, request);
        using var process = new Process { StartInfo = psi };

        string? startError = null;
        try
        {
            if (!process.Start())
            {
                startError = "Không thể khởi chạy agy CLI.";
            }
        }
        catch (Exception ex)
        {
            startError = $"Lỗi khởi chạy agy CLI ({exePath}): {ex.Message}";
        }

        if (startError is not null)
        {
            yield return new AgyStreamEvent(null, null, startError, true);
            yield break;
        }

        try
        {
            var stderrTask = process.StandardError.ReadToEndAsync(CancellationToken.None);

            // Write the prompt concurrently with reading stdout: if agy starts streaming output before it has
            // consumed a large prompt, a sequential write-then-read would deadlock on full pipe buffers.
            var stdinTask = WritePromptAsync(process, request.Prompt, timeoutCts.Token);

            var streamedAnyDelta = false;
            var receivedAnyOutput = false;
            while (!timeoutCts.Token.IsCancellationRequested)
            {
                string? line = null;
                string? cancelReason = null;
                try
                {
                    line = await process.StandardOutput.ReadLineAsync(timeoutCts.Token);
                }
                catch (OperationCanceledException)
                {
                    TryKillProcess(process);
                    cancelReason = BuildCancelReason(cancellationToken, request.TimeoutSeconds);
                }

                if (cancelReason is not null)
                {
                    yield return new AgyStreamEvent(null, null, cancelReason, true);
                    yield break;
                }

                if (line is null)
                {
                    break;
                }

                if (request.TimeoutSeconds > 0)
                {
                    // Sliding activity timeout: keep extending while agy streams progress reading documents.
                    timeoutCts.CancelAfter(TimeSpan.FromSeconds(request.TimeoutSeconds));
                }

                var parsed = StreamJsonParser.ParseLine(line);
                if (parsed is null)
                {
                    continue;
                }

                if (parsed.IsComplete && streamedAnyDelta && string.IsNullOrEmpty(parsed.ErrorMessage))
                {
                    // Avoid duplicating full response text when deltas were already streamed.
                    yield return new AgyStreamEvent(null, parsed.ConversationId, null, true);
                    yield break;
                }

                if (!string.IsNullOrEmpty(parsed.TextDelta) && !parsed.IsComplete && line.TrimStart().StartsWith('{'))
                {
                    streamedAnyDelta = true;
                }

                if (!string.IsNullOrEmpty(parsed.TextDelta) || !string.IsNullOrEmpty(parsed.ErrorMessage) || parsed.IsComplete)
                {
                    receivedAnyOutput = true;
                }

                yield return parsed;
                if (parsed.IsComplete)
                {
                    yield break;
                }
            }

            if (timeoutCts.IsCancellationRequested)
            {
                TryKillProcess(process);
                yield return new AgyStreamEvent(null, null, BuildCancelReason(cancellationToken, request.TimeoutSeconds), true);
                yield break;
            }

            await stdinTask;
            await process.WaitForExitAsync(CancellationToken.None);
            var stderr = await stderrTask;

            if (process.ExitCode != 0)
            {
                var errMsg = string.IsNullOrWhiteSpace(stderr)
                    ? $"agy CLI kết thúc với mã lỗi {process.ExitCode}."
                    : stderr.Trim();
                yield return new AgyStreamEvent(null, null, errMsg, true);
                yield break;
            }

            if (!receivedAnyOutput)
            {
                var emptyMsg = string.IsNullOrWhiteSpace(stderr)
                    ? "agy CLI kết thúc nhưng không trả về phản hồi nào (kiểm tra đăng nhập agy hoặc cấu hình model)."
                    : stderr.Trim();
                yield return new AgyStreamEvent(null, null, emptyMsg, true);
                yield break;
            }

            yield return new AgyStreamEvent(null, null, null, true);
        }
        finally
        {
            TryKillProcess(process);
        }
    }

    public static ProcessStartInfo BuildStartInfo(string exePath, AgyRequest request)
    {
        var linkedDir = ResolveLinkedDirectory(request.LinkedFolderPath);
        var workspaceDir = linkedDir ?? GetIsolatedWorkspaceDirectory();

        var psi = new ProcessStartInfo
        {
            FileName = exePath,
            WorkingDirectory = workspaceDir,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = Utf8NoBom,
            StandardOutputEncoding = Utf8NoBom,
            StandardErrorEncoding = Utf8NoBom,
            UseShellExecute = false,
            CreateNoWindow = true
        };

        psi.ArgumentList.Add("--output-format");
        psi.ArgumentList.Add("stream-json");
        psi.ArgumentList.Add("--input-format");
        psi.ArgumentList.Add("text");

        if (!string.IsNullOrWhiteSpace(request.Model))
        {
            psi.ArgumentList.Add("--model");
            psi.ArgumentList.Add(request.Model);
        }

        if (!string.IsNullOrWhiteSpace(request.Effort))
        {
            psi.ArgumentList.Add("--effort");
            psi.ArgumentList.Add(request.Effort);
        }

        if (!string.IsNullOrWhiteSpace(request.ConversationId))
        {
            psi.ArgumentList.Add("--conversation");
            psi.ArgumentList.Add(request.ConversationId);
        }

        if (request.Sandbox)
        {
            psi.ArgumentList.Add("--sandbox");
        }

        if (linkedDir is not null)
        {
            psi.ArgumentList.Add("--add-dir");
            psi.ArgumentList.Add(linkedDir);
        }

        return psi;
    }

    public async Task<IReadOnlyList<AgyModelOption>> ListModelsAsync(CancellationToken cancellationToken = default)
    {
        var exePath = _executablePathProvider();
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(TimeSpan.FromSeconds(10));

        var psi = new ProcessStartInfo
        {
            FileName = exePath,
            WorkingDirectory = GetIsolatedWorkspaceDirectory(),
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Utf8NoBom,
            StandardErrorEncoding = Utf8NoBom,
            UseShellExecute = false,
            CreateNoWindow = true
        };
        psi.ArgumentList.Add("models");

        using var process = new Process { StartInfo = psi };
        try
        {
            if (!process.Start())
            {
                return [];
            }

            var outputTask = process.StandardOutput.ReadToEndAsync(timeoutCts.Token);
            var stderrTask = process.StandardError.ReadToEndAsync(timeoutCts.Token);
            await process.WaitForExitAsync(timeoutCts.Token);
            var stdout = await outputTask;
            _ = await stderrTask;

            if (process.ExitCode != 0 || string.IsNullOrWhiteSpace(stdout))
            {
                return [];
            }

            var results = new List<AgyModelOption>();
            foreach (var rawLine in stdout.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
            {
                var tabIdx = rawLine.IndexOf('\t');
                if (tabIdx <= 0)
                {
                    continue;
                }

                var id = rawLine[..tabIdx].Trim();
                var displayName = rawLine[(tabIdx + 1)..].Trim();
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(displayName))
                {
                    results.Add(new AgyModelOption(id, displayName));
                }
            }

            return results;
        }
        catch
        {
            TryKillProcess(process);
            return [];
        }
    }

    /// <summary>Writes the prompt to stdin and closes it; never throws (errors surface via stdout/stderr/exit code).</summary>
    private static async Task WritePromptAsync(Process process, string? prompt, CancellationToken cancellationToken)
    {
        try
        {
            if (!string.IsNullOrEmpty(prompt))
            {
                await process.StandardInput.WriteAsync(prompt.AsMemory(), cancellationToken);
                await process.StandardInput.FlushAsync(cancellationToken);
            }
        }
        catch (OperationCanceledException)
        {
            TryKillProcess(process);
        }
        catch (Exception ex) when (ex is IOException or ObjectDisposedException or InvalidOperationException)
        {
            // Process exited early or was killed; the read loop reports the real outcome.
        }
        finally
        {
            try
            {
                process.StandardInput.Close();
            }
            catch
            {
                // Stream already closed or disposed.
            }
        }
    }

    private static string BuildCancelReason(CancellationToken cancellationToken, int timeoutSeconds)
    {
        return cancellationToken.IsCancellationRequested
            ? "Đã dừng theo yêu cầu người dùng."
            : $"Quá thời gian chờ ({timeoutSeconds}s).";
    }

    private static string? ResolveLinkedDirectory(string? linkedPath)
    {
        if (string.IsNullOrWhiteSpace(linkedPath))
        {
            return null;
        }

        if (Directory.Exists(linkedPath))
        {
            return linkedPath;
        }

        if (File.Exists(linkedPath))
        {
            var parent = Path.GetDirectoryName(linkedPath);
            if (!string.IsNullOrWhiteSpace(parent) && Directory.Exists(parent))
            {
                return parent;
            }
        }

        return null;
    }

    private static string GetIsolatedWorkspaceDirectory()
    {
        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OfficeAiChat",
            "agy-workspace");
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static void TryKillProcess(Process process)
    {
        try
        {
            if (!process.HasExited)
            {
                process.Kill(entireProcessTree: true);
            }
        }
        catch
        {
            // Process already exited.
        }
    }
}
