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

    public static ProcessStartInfo BuildStartInfo(
        string exePath,
        AgyRequest request,
        string? logFilePath = null,
        string? workspaceRoot = null)
    {
        var linkedDir = ResolveLinkedDirectory(request.LinkedFolderPath);

        // With workspace files (rules, skills, agent), agy always runs in the add-in's own per-app workspace so it
        // loads them from there (never a global customization, and never a file in the user's folder).
        // The linked folder is reachable through --add-dir only.
        var workspaceDir = request.WorkspaceFiles is { Count: > 0 }
            ? EnsureWorkspace(workspaceRoot ?? GetIsolatedWorkspaceDirectory(), request.WorkspaceProfile, request.WorkspaceFiles)
            : linkedDir ?? workspaceRoot ?? GetIsolatedWorkspaceDirectory();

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
        ApplyAddInEnvironment(psi);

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

        if (!string.IsNullOrWhiteSpace(logFilePath))
        {
            psi.ArgumentList.Add("--log-file");
            psi.ArgumentList.Add(logFilePath);
        }

        foreach (var dir in ResolveLinkedDirectories(request.LinkedFolderPath))
        {
            psi.ArgumentList.Add("--add-dir");
            psi.ArgumentList.Add(dir);
        }

        return psi;
    }

    /// <summary>
    /// Runs `agy models` once: the model list, and whether agy is installed and signed in
    /// (listing models needs a valid sign-in).
    /// </summary>
    public async Task<AgyProbeResult> ProbeAsync(CancellationToken cancellationToken = default)
    {
        var exePath = _executablePathProvider();
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(TimeSpan.FromSeconds(20));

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
        ApplyAddInEnvironment(psi);
        // agy's own log of this run: signed out, the output only says "Fetching available models...", the log
        // says "not logged into Antigravity"; offline it shows the network error; signed in, the account.
        var probeLog = Path.Combine(Path.GetTempPath(), $"officeai-agy-probe-{Guid.NewGuid():N}.log");
        psi.ArgumentList.Add("--log-file");
        psi.ArgumentList.Add(probeLog);
        psi.ArgumentList.Add("models");

        using var process = new Process { StartInfo = psi };
        try
        {
            try
            {
                if (!process.Start())
                {
                    return new AgyProbeResult(AgySetupState.Unknown, []);
                }
            }
            catch (Exception ex) when (AgySetup.IsMissingAgyError(ex))
            {
                return new AgyProbeResult(AgySetupState.AgyMissing, [], ex.Message);
            }

            var outputTask = process.StandardOutput.ReadToEndAsync(timeoutCts.Token);
            var stderrTask = process.StandardError.ReadToEndAsync(timeoutCts.Token);
            await process.WaitForExitAsync(timeoutCts.Token);
            var stdout = await outputTask;
            var stderr = await stderrTask;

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

            var state = AgySetup.Classify(process.ExitCode, stdout, stderr, results.Count, ReadSharedText(probeLog), out var account);
            var detail = state == AgySetupState.Ready ? string.Empty : (stderr.Length > 0 ? stderr : stdout).Trim();
            return new AgyProbeResult(state, process.ExitCode == 0 ? results : [], detail.Length > 600 ? detail[..600] : detail, account);
        }
        catch
        {
            TryKillProcess(process);
            return new AgyProbeResult(AgySetupState.Unknown, []);
        }
        finally
        {
            try { File.Delete(probeLog); } catch { }
        }
    }

    /// <summary>
    /// The account's usage limits and AI credits: agy answers its read-only slash commands in print mode with one
    /// tab-separated record per line (`agy -p "/quota"`, `agy -p "/credits"`). Both run at once (~3–5 s each).
    /// Null when agy is missing, not signed in, offline, or printed nothing usable.
    /// </summary>
    public async Task<AgyQuotaReport?> GetQuotaAsync(CancellationToken cancellationToken = default)
    {
        var quotaTask = RunPrintCommandAsync("/quota", cancellationToken);
        var creditsTask = RunPrintCommandAsync("/credits", cancellationToken);
        var quota = await quotaTask.ConfigureAwait(false);
        var credits = await creditsTask.ConfigureAwait(false);
        var limits = AgyQuotaParser.ParseLimits(quota);
        var (remaining, upgrade) = AgyQuotaParser.ParseCredits(credits);
        return limits.Count == 0 && remaining is null
            ? null
            : new AgyQuotaReport(limits, remaining, upgrade, DateTimeOffset.UtcNow);
    }

    /// <summary>Output of `agy -p &lt;command&gt;` (exit code 0 only); null on failure or after 20 s.</summary>
    private async Task<string?> RunPrintCommandAsync(string command, CancellationToken cancellationToken)
    {
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(TimeSpan.FromSeconds(20));
        var psi = new ProcessStartInfo
        {
            FileName = _executablePathProvider(),
            WorkingDirectory = GetIsolatedWorkspaceDirectory(),
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Utf8NoBom,
            StandardErrorEncoding = Utf8NoBom,
            UseShellExecute = false,
            CreateNoWindow = true
        };
        ApplyAddInEnvironment(psi);
        psi.ArgumentList.Add("-p");
        psi.ArgumentList.Add(command);

        using var process = new Process { StartInfo = psi };
        try
        {
            if (!process.Start())
            {
                return null;
            }

            var outputTask = process.StandardOutput.ReadToEndAsync(timeoutCts.Token);
            var stderrTask = process.StandardError.ReadToEndAsync(timeoutCts.Token);
            await process.WaitForExitAsync(timeoutCts.Token).ConfigureAwait(false);
            var stdout = await outputTask.ConfigureAwait(false);
            _ = await stderrTask.ConfigureAwait(false);
            return process.ExitCode == 0 ? stdout : null;
        }
        catch
        {
            TryKillProcess(process);
            return null;
        }
    }

    /// <summary>A file another process may still hold open (agy's log); null when it cannot be read.</summary>
    private static string? ReadSharedText(string path)
    {
        try
        {
            if (!File.Exists(path)) return null;
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var reader = new StreamReader(stream, Utf8NoBom);
            return reader.ReadToEnd();
        }
        catch
        {
            return null;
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

    /// <summary>The first linked folder (or the folder of the first linked file); null when nothing linked exists.</summary>
    public static string? ResolveLinkedDirectory(string? linkedPath) =>
        OfficeAiChat.Core.Scripting.LinkedPaths.PrimaryDirectory(linkedPath);

    /// <summary>Every folder agy needs for the linked items (one --add-dir each).</summary>
    public static IReadOnlyList<string> ResolveLinkedDirectories(string? linkedPath) =>
        OfficeAiChat.Core.Scripting.LinkedPaths.Directories(linkedPath);

    public const string RulesFileName = "GEMINI.md";

    /// <summary>
    /// agy's auto-updater starts a separate background process at most every 15 minutes, and that process
    /// briefly shows a console window over Office. agy reads this variable (value must be "true") and then
    /// skips the check. It is set only for the agy processes the add-in starts, so agy used on its own
    /// still updates itself.
    /// </summary>
    public const string DisableAutoUpdateVariable = "AGY_CLI_DISABLE_AUTO_UPDATE";

    /// <summary>Environment settings for every agy process the add-in starts.</summary>
    public static void ApplyAddInEnvironment(ProcessStartInfo psi)
    {
        psi.Environment[DisableAutoUpdateVariable] = "true";
    }

    /// <summary>
    /// Writes the add-in's customization files (relative path → content) into &lt;root&gt;/&lt;profile&gt;/ and returns that folder.
    /// Each file is rewritten when its content differs, so an edited or stale copy is restored on the next run, and
    /// any other file agy would load from there (GEMINI.md, AGENTS.md, anything under .agents/) is removed.
    /// </summary>
    public static string EnsureWorkspace(string root, string? profile, IReadOnlyDictionary<string, string> files)
    {
        var dir = Path.GetFullPath(Path.Combine(root, SanitizeProfile(profile)));
        Directory.CreateDirectory(dir);

        var wanted = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (relativePath, content) in files)
        {
            var path = ResolveInside(dir, relativePath);
            wanted.Add(path);
            WriteIfChanged(path, content);
        }

        RemoveUnmanagedCustomizations(dir, wanted);
        return dir;
    }

    private static string ResolveInside(string dir, string relativePath)
    {
        if (string.IsNullOrWhiteSpace(relativePath) || Path.IsPathRooted(relativePath))
        {
            throw new ArgumentException($"Workspace file path must be relative: '{relativePath}'.");
        }

        var full = Path.GetFullPath(Path.Combine(dir, relativePath));
        if (!full.StartsWith(dir + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException($"Workspace file path escapes the workspace: '{relativePath}'.");
        }

        return full;
    }

    private static void WriteIfChanged(string path, string content)
    {
        try
        {
            if (File.Exists(path) && string.Equals(File.ReadAllText(path, Utf8NoBom), content, StringComparison.Ordinal))
            {
                return;
            }

            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(path, content);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Another Office window is writing the same file at this moment; its copy is just as good.
            if (!File.Exists(path))
            {
                throw;
            }
        }
    }

    private static void RemoveUnmanagedCustomizations(string dir, HashSet<string> wanted)
    {
        var candidates = new List<string>();
        foreach (var name in new[] { "GEMINI.md", "AGENTS.md" })
        {
            var path = Path.Combine(dir, name);
            if (File.Exists(path))
            {
                candidates.Add(path);
            }
        }

        var agentsDir = Path.Combine(dir, ".agents");
        if (Directory.Exists(agentsDir))
        {
            candidates.AddRange(Directory.EnumerateFiles(agentsDir, "*", SearchOption.AllDirectories));
        }

        foreach (var path in candidates)
        {
            if (wanted.Contains(path) || path.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            try
            {
                File.Delete(path);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Best effort; retried on the next run.
            }
        }
    }

    private static string SanitizeProfile(string? profile)
    {
        var clean = new string((profile ?? string.Empty).Trim().ToLowerInvariant()
            .Where(c => c is (>= 'a' and <= 'z') or (>= '0' and <= '9') or '-').ToArray());
        return clean.Length == 0 ? "default" : clean;
    }

    public static string GetIsolatedWorkspaceDirectory()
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
