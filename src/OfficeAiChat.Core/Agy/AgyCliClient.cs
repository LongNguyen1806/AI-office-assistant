using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Executes agy CLI asynchronously and streams parsed NDJSON events.
/// </summary>
public sealed partial class AgyCliClient : IAgyClient
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
    private readonly Func<string> _executablePathProvider;
    private readonly TimeSpan _serverBusyGrace;

    /// <summary>
    /// How long agy may keep retrying a busy server (503 "No capacity") before the add-in stops the run.
    /// agy retries on its own and the turn often succeeds, so it is not stopped at the first error.
    /// </summary>
    public static readonly TimeSpan DefaultServerBusyGrace = TimeSpan.FromMinutes(5);

    public AgyCliClient(Func<string> executablePathProvider, TimeSpan? serverBusyGrace = null)
    {
        _executablePathProvider = executablePathProvider;
        _serverBusyGrace = serverBusyGrace is { } g && g > TimeSpan.Zero ? g : DefaultServerBusyGrace;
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

        // agy reports server-side failures (e.g. 503 "No capacity") only in its log while it silently retries,
        // so give each run its own log file and watch it: tell the user the server is busy, let agy keep
        // retrying for up to the grace period, and stop only if it has made no progress by then.
        var runLogPath = CreateRunLogPath();
        var psi = BuildStartInfo(exePath, request, runLogPath);
        using var process = new Process { StartInfo = psi };
        using var serverErrorCts = new CancellationTokenSource();
        using var readCts = CancellationTokenSource.CreateLinkedTokenSource(timeoutCts.Token, serverErrorCts.Token);
        string? serverError = null;      // set when the grace period ran out: the run is stopped
        string? serverBusyError = null;  // set while agy is retrying a busy server
        long lastProgressTicks = Environment.TickCount64;
        var statusQueue = new ConcurrentQueue<string>();
        using var statusSignal = new SemaphoreSlim(0);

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
            void PostStatus(string status)
            {
                statusQueue.Enqueue(status);
                try { statusSignal.Release(); } catch (ObjectDisposedException) { }
            }

            _ = runLogPath is null
                ? Task.CompletedTask
                : WatchRunLogAsync(
                    runLogPath,
                    _serverBusyGrace,
                    () => Interlocked.Read(ref lastProgressTicks),
                    onBusy: error =>
                    {
                        serverBusyError = error;
                        // The sliding activity timeout must not cut the retries short.
                        var keepAlive = _serverBusyGrace + TimeSpan.FromSeconds(30);
                        if (request.TimeoutSeconds > 0 && TimeSpan.FromSeconds(request.TimeoutSeconds) < keepAlive)
                        {
                            try { timeoutCts.CancelAfter(keepAlive); } catch (ObjectDisposedException) { }
                        }

                        PostStatus(BuildServerBusyStatus(_serverBusyGrace));
                    },
                    onRecovered: () =>
                    {
                        serverBusyError = null;
                        PostStatus(string.Empty);
                    },
                    onGiveUp: error =>
                    {
                        serverError ??= error;
                        try { serverErrorCts.Cancel(); } catch (ObjectDisposedException) { }
                    },
                    cancellationToken: readCts.Token);

            var streamedAnyDelta = false;
            var receivedAnyOutput = false;
            Task<string?>? pendingRead = null;
            Task? pendingStatus = null;
            while (!readCts.Token.IsCancellationRequested)
            {
                string? line = null;
                string? cancelReason = null;
                var gotStatus = false;
                try
                {
                    pendingRead ??= process.StandardOutput.ReadLineAsync(readCts.Token).AsTask();
                    pendingStatus ??= statusSignal.WaitAsync(readCts.Token);
                    var done = await Task.WhenAny(pendingRead, pendingStatus);
                    if (done == pendingStatus)
                    {
                        await pendingStatus;
                        pendingStatus = null;
                        gotStatus = true;
                    }
                    else
                    {
                        line = await pendingRead;
                        pendingRead = null;
                    }
                }
                catch (OperationCanceledException)
                {
                    TryKillProcess(process);
                    cancelReason = StopReason(serverError, serverBusyError, cancellationToken, request.TimeoutSeconds);
                }

                if (cancelReason is not null)
                {
                    yield return new AgyStreamEvent(null, null, cancelReason, true);
                    yield break;
                }

                if (gotStatus)
                {
                    while (statusQueue.TryDequeue(out var status))
                    {
                        yield return new AgyStreamEvent(null, null, null, false, status);
                    }

                    continue;
                }

                if (line is null)
                {
                    break;
                }

                Interlocked.Exchange(ref lastProgressTicks, Environment.TickCount64);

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

            if (readCts.IsCancellationRequested)
            {
                TryKillProcess(process);
                var reason = StopReason(serverError, serverBusyError, cancellationToken, request.TimeoutSeconds);
                yield return new AgyStreamEvent(null, null, reason, true);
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
            try { serverErrorCts.Cancel(); } catch (ObjectDisposedException) { }
            TryDeleteRunLog(runLogPath);
        }
    }

    /// <summary>
    /// Server-side errors that agy keeps retrying silently (it only logs them). Matching one starts the grace period.
    /// </summary>
    [GeneratedRegex(@"failed \((?<err>UNAVAILABLE \(code 503\):.*?)\), retrying|(?<err>No capacity available[^\r\n)]*)", RegexOptions.IgnoreCase)]
    private static partial Regex ServerCapacityLogRegex();

    /// <summary>Returns the server capacity error found in agy log text, or null.</summary>
    public static string? DetectServerCapacityError(string? logText)
    {
        if (string.IsNullOrEmpty(logText))
        {
            return null;
        }

        var match = ServerCapacityLogRegex().Match(logText);
        return match.Success ? match.Groups["err"].Value.Trim() : null;
    }

    /// <summary>Status shown in the chat while agy retries a busy server.</summary>
    public static string BuildServerBusyStatus(TimeSpan grace) =>
        $"⏳ Máy chủ Gemini đang quá tải (503). agy đang tự thử lại — chờ tối đa {grace.TotalMinutes:0} phút rồi mới dừng. Bạn có thể bấm Dừng bất cứ lúc nào.";

    private static string StopReason(string? serverError, string? serverBusyError, CancellationToken userToken, int timeoutSeconds)
    {
        if (serverError is not null)
        {
            return BuildServerErrorReason(serverError);
        }

        // Timed out while agy was still retrying a busy server: report the server error, not a plain timeout.
        if (!userToken.IsCancellationRequested && serverBusyError is not null)
        {
            return BuildServerErrorReason(serverBusyError);
        }

        return BuildCancelReason(userToken, timeoutSeconds);
    }

    private static string BuildServerErrorReason(string serverError)
    {
        return serverError.Contains("No capacity", StringComparison.OrdinalIgnoreCase) ||
               serverError.Contains("503", StringComparison.Ordinal)
            ? serverError
            : $"UNAVAILABLE (code 503): {serverError}";
    }

    /// <summary>
    /// Polls the run's log file. On a server capacity error it reports <paramref name="onBusy"/> and lets agy retry;
    /// if agy produces output again it reports <paramref name="onRecovered"/>; if there is still no progress after
    /// <paramref name="grace"/> it reports <paramref name="onGiveUp"/> and stops watching.
    /// </summary>
    private static async Task WatchRunLogAsync(
        string path,
        TimeSpan grace,
        Func<long> lastProgressTicks,
        Action<string> onBusy,
        Action onRecovered,
        Action<string> onGiveUp,
        CancellationToken cancellationToken)
    {
        long offset = 0;
        var carry = string.Empty;
        long? busySince = null;
        long? lastBusyOrigin = null;
        long? recoveredAt = null;
        string? lastError = null;
        var rebusyWindow = TimeSpan.FromMinutes(2);
        try
        {
            while (!cancellationToken.IsCancellationRequested)
            {
                await Task.Delay(TimeSpan.FromSeconds(1), cancellationToken);

                var complete = string.Empty;
                if (File.Exists(path))
                {
                    try
                    {
                        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                        if (stream.Length > offset)
                        {
                            stream.Seek(offset, SeekOrigin.Begin);
                            using var reader = new StreamReader(stream, Utf8NoBom);
                            var chunk = await reader.ReadToEndAsync(cancellationToken);
                            offset = stream.Length;
                            var text = carry + chunk;
                            var lastNewline = text.LastIndexOf('\n');
                            carry = lastNewline >= 0 ? text[(lastNewline + 1)..] : text;
                            complete = lastNewline >= 0 ? text[..lastNewline] : string.Empty;
                        }
                    }
                    catch (IOException)
                    {
                        // Log temporarily locked; try again on the next poll.
                    }
                }

                var now = Environment.TickCount64;
                var error = DetectServerCapacityError(complete);
                if (error is not null)
                {
                    lastError = error;
                    if (busySince is null)
                    {
                        // A new 503 shortly after a brief recovery continues the same wait instead of restarting it,
                        // so a run that keeps failing still stops after the grace period.
                        busySince = recoveredAt is { } r && lastBusyOrigin is { } origin &&
                                    TimeSpan.FromMilliseconds(now - r) < rebusyWindow
                            ? origin
                            : now;
                        lastBusyOrigin = busySince;
                        onBusy(error);
                    }
                }

                if (busySince is { } since && error is null)
                {
                    if (lastProgressTicks() > since && lastProgressTicks() > (recoveredAt ?? long.MinValue))
                    {
                        // agy got through and is working again: never stop a run that is making progress.
                        busySince = null;
                        recoveredAt = now;
                        onRecovered();
                    }
                    else if (TimeSpan.FromMilliseconds(now - since) >= grace)
                    {
                        onGiveUp(lastError!);
                        return;
                    }
                }
            }
        }
        catch (OperationCanceledException)
        {
            // Run finished or was stopped.
        }
    }

    private static string? CreateRunLogPath()
    {
        try
        {
            var dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAiChat",
                "agy-run-logs");
            Directory.CreateDirectory(dir);
            foreach (var old in Directory.EnumerateFiles(dir, "*.log"))
            {
                try
                {
                    if (File.GetLastWriteTimeUtc(old) < DateTime.UtcNow.AddDays(-1))
                    {
                        File.Delete(old);
                    }
                }
                catch
                {
                    // Still in use by a running agy.
                }
            }

            return Path.Combine(dir, $"run-{Guid.NewGuid():N}.log");
        }
        catch
        {
            return null; // without a log file we simply cannot detect silent retries
        }
    }

    private static void TryDeleteRunLog(string? path)
    {
        if (path is null)
        {
            return;
        }

        try
        {
            File.Delete(path);
        }
        catch
        {
            // agy may still hold it for a moment after being killed; old logs are pruned on the next run.
        }
    }
}
