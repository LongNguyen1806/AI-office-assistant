namespace OfficeAiChat.Core.Sandbox;

public enum SandboxKind
{
    Python,
    Shell
}

/// <param name="Code">Python source (Python) or a cmd.exe command line (Shell).</param>
/// <param name="LinkedPath">The chat's linked folder/file: readable (never writable) inside the sandbox.</param>
/// <param name="WorkDirectory">Per-turn folder the sandbox may write to; its "out" subfolder is the working directory.</param>
public sealed record SandboxRunRequest(
    SandboxKind Kind,
    string Code,
    string? LinkedPath,
    string WorkDirectory,
    TimeSpan Timeout,
    bool AllowNetwork);

public sealed record SandboxRunResult(
    int ExitCode,
    string StdOut,
    string StdErr,
    bool TimedOut,
    IReadOnlyList<string> OutputFiles,
    string? Error = null);

/// <summary>
/// Runs Python or shell commands for the agent in an OS-enforced sandbox (Windows AppContainer + Job Object):
/// no access to the user's files except the linked folder (read-only) and the per-turn work folder, no loopback,
/// network only when allowed, time and memory limits, the whole process tree killed at the end.
/// </summary>
public interface ISandboxRunner
{
    /// <summary>False (with the reason) when the sandbox cannot run here, e.g. no Python found.</summary>
    bool IsAvailable(SandboxKind kind, out string? reason);

    Task<SandboxRunResult> RunAsync(SandboxRunRequest request, CancellationToken cancellationToken);

    /// <summary>
    /// Top-level import names of the Python runtime the sandbox uses, from its manifest; null when unknown
    /// (no bundled runtime). Read without starting a process: it is asked for while the tool list is built.
    /// </summary>
    IReadOnlyCollection<string>? PythonImports => null;
}
