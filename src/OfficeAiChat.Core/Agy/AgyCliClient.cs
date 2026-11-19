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

        // agy reports server-side failures (e.g. 503 "No capacity") only in its log while it silently retries,
        // so give each run its own log file and watch it to stop at once instead of waiting until timeout.
        var runLogPath = CreateRunLogPath();
        var psi = BuildStartInfo(exePath, request, runLogPath);
        using var process = new Process { StartInfo = psi };
        using var serverErrorCts = new CancellationTokenSource();
        using var readCts = CancellationTokenSource.CreateLinkedTokenSource(timeoutCts.Token, serverErrorCts.Token);
        string? serverError = null;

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
            _ = runLogPath is null
                ? Task.CompletedTask
                : WatchRunLogAsync(runLogPath, error =>
                {
                    serverError ??= error;
                    try { serverErrorCts.Cancel(); } catch (ObjectDisposedException) { }
                }, readCts.Token);

            var streamedAnyDelta = false;
            var receivedAnyOutput = false;
            while (!readCts.Token.IsCancellationRequested)
            {
                string? line = null;
                string? cancelReason = null;
                try
                {
                    line = await process.StandardOutput.ReadLineAsync(readCts.Token);
                }
                catch (OperationCanceledException)
                {
                    TryKillProcess(process);
                    cancelReason = serverError is not null
                        ? BuildServerErrorReason(serverError)
                        : BuildCancelReason(cancellationToken, request.TimeoutSeconds);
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

            if (readCts.IsCancellationRequested)
            {
                TryKillProcess(process);
                var reason = serverError is not null
                    ? BuildServerErrorReason(serverError)
                    : BuildCancelReason(cancellationToken, request.TimeoutSeconds);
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
    /// Server-side errors that agy keeps retrying silently (it only logs them). Matching any of these stops the run.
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

    private static string BuildServerErrorReason(string serverError)
    {
        return serverError.Contains("No capacity", StringComparison.OrdinalIgnoreCase) ||
               serverError.Contains("503", StringComparison.Ordinal)
            ? serverError
            : $"UNAVAILABLE (code 503): {serverError}";
    }

    /// <summary>Polls the run's log file and reports the first server capacity error (stops on cancellation).</summary>
    private static async Task WatchRunLogAsync(string path, Action<string> onServerError, CancellationToken cancellationToken)
    {
        long offset = 0;
        var carry = string.Empty;
        try
        {
            while (!cancellationToken.IsCancellationRequested)
            {
                await Task.Delay(TimeSpan.FromSeconds(1), cancellationToken);
                if (!File.Exists(path))
                {
                    continue;
                }

                string chunk;
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                {
                    if (stream.Length <= offset)
                    {
                        continue;
                    }

                    stream.Seek(offset, SeekOrigin.Begin);
                    using var reader = new StreamReader(stream, Utf8NoBom);
                    chunk = await reader.ReadToEndAsync(cancellationToken);
                    offset = stream.Length;
                }

                var text = carry + chunk;
                var lastNewline = text.LastIndexOf('\n');
                carry = lastNewline >= 0 ? text[(lastNewline + 1)..] : text;
                var complete = lastNewline >= 0 ? text[..lastNewline] : string.Empty;

                var error = DetectServerCapacityError(complete);
                if (error is not null)
                {
                    onServerError(error);
                    return;
                }
            }
        }
        catch (OperationCanceledException)
        {
            // Run finished or was stopped.
        }
        catch (IOException)
        {
            // Log temporarily locked; monitoring is best-effort.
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

    public const string RulesFileName = "GEMINI.md";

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

            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            var tmp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tmp, content, Utf8NoBom);
            try
            {
                File.Move(tmp, path, overwrite: true);
            }
            finally
            {
                if (File.Exists(tmp))
                {
                    File.Delete(tmp);
                }
            }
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
