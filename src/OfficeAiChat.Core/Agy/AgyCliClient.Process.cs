using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

public sealed partial class AgyCliClient
{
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
