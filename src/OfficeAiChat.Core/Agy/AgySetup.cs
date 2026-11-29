using System.ComponentModel;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

/// <summary>Whether the machine can run the agent: agy installed, and signed in.</summary>
public enum AgySetupState
{
    /// <summary>agy ran and listed models: installed and signed in.</summary>
    Ready,

    /// <summary>agy.exe was not found (new machine, or the configured path no longer exists).</summary>
    AgyMissing,

    /// <summary>agy runs but has no valid sign-in.</summary>
    LoginRequired,

    /// <summary>Could not tell (timeout, unexpected output): no setup prompt is shown.</summary>
    Unknown,

    /// <summary>agy runs (and may be signed in) but cannot reach Google's servers: no network, proxy, firewall.</summary>
    Offline
}

/// <param name="Account">The signed-in Google account agy reported (shown to the user only, never sent anywhere).</param>
public sealed record AgyProbeResult(AgySetupState State, IReadOnlyList<AgyModelOption> Models, string Detail = "", string? Account = null);

/// <summary>
/// First-run setup for agy (the Antigravity CLI): where it is, how to install it and how to sign in.
/// Install steps follow the official guide: https://antigravity.google/docs/cli/install
/// </summary>
public static class AgySetup
{
    public const string InstallDocsUrl = "https://antigravity.google/docs/cli/install";

    /// <summary>The official Windows install command (PowerShell); the installer puts agy in %LOCALAPPDATA%\agy\bin.</summary>
    public const string InstallCommand = "irm https://antigravity.google/cli/install.ps1 | iex";

    public static string DefaultInstallPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "agy", "bin", "agy.exe");

    /// <summary>
    /// The agy.exe to run: the configured file when it exists, else the default install location, else agy.exe on
    /// PATH. Null when none exists. (Office keeps the PATH it started with, so an agy installed while Office is open
    /// is only found through its default location.)
    /// </summary>
    public static string? ResolveExecutable(string? configured, Func<string, bool>? fileExists = null, string? pathVariable = null)
    {
        fileExists ??= File.Exists;
        var value = (configured ?? string.Empty).Trim().Trim('"');
        if (value.Length > 0 && !string.Equals(value, "agy", StringComparison.OrdinalIgnoreCase) &&
            Path.IsPathRooted(value) && fileExists(value))
        {
            return value;
        }

        if (fileExists(DefaultInstallPath))
        {
            return DefaultInstallPath;
        }

        foreach (var dir in (pathVariable ?? Environment.GetEnvironmentVariable("PATH") ?? string.Empty)
                     .Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            try
            {
                var candidate = Path.Combine(dir.Trim('"'), "agy.exe");
                if (Path.IsPathRooted(candidate) && fileExists(candidate))
                {
                    return candidate;
                }
            }
            catch (ArgumentException)
            {
                // Malformed PATH entry.
            }
        }

        return null;
    }

    public static bool IsLoginError(string? text) =>
        Has(text, "not logged into") || Has(text, "not logged in") || Has(text, "unauthenticated") ||
        Has(text, "token source") || Has(text, "please log in") || Has(text, "please login") ||
        Has(text, "authentication required") || Has(text, "auth_required") || Has(text, "invalid_grant");

    public static bool IsMissingAgyError(Exception? ex)
    {
        for (var e = ex; e is not null; e = e.InnerException)
        {
            if (e is Win32Exception { NativeErrorCode: 2 or 3 } || e is FileNotFoundException)
            {
                return true;
            }
        }

        return false;
    }

    public static bool IsMissingAgyError(string? text) =>
        Has(text, "cannot find the file") || Has(text, "The system cannot find") ||
        (Has(text, "Không khởi chạy được agy") && Has(text, "find"));

    /// <summary>Classifies one `agy models` run from its output only (no agy log available).</summary>
    public static AgySetupState Classify(int exitCode, string stdout, string stderr, int modelCount) =>
        Classify(exitCode, stdout, stderr, modelCount, agyLog: null, out _);

    /// <summary>
    /// Classifies one `agy --log-file &lt;file&gt; models` run. Signed out, agy prints nothing a user would recognise
    /// ("Fetching available models..." and an empty list): only its own log says why, so the log decides:
    /// <list type="bullet">
    /// <item>models listed → <see cref="AgySetupState.Ready"/>;</item>
    /// <item>network errors (no route, proxy, DNS, "timed out waiting for available models") → <see cref="AgySetupState.Offline"/>
    ///       — checked first: offline, agy still signs in from the Windows credential store;</item>
    /// <item>no "authenticated successfully" but "not logged into Antigravity" → <see cref="AgySetupState.LoginRequired"/>
    ///       (every run logs "not logged into" once before reading the stored sign-in, so only its absence of a
    ///       successful sign-in counts);</item>
    /// <item>otherwise <see cref="AgySetupState.Unknown"/>.</item>
    /// </list>
    /// </summary>
    public static AgySetupState Classify(int exitCode, string stdout, string stderr, int modelCount, string? agyLog, out string? account)
    {
        account = SignedInAccount(agyLog);
        if (exitCode == 0 && modelCount > 0)
        {
            return AgySetupState.Ready;
        }

        if (HasNetworkError(stdout) || HasNetworkError(stderr) || HasNetworkError(agyLog))
        {
            return AgySetupState.Offline;
        }

        if (!string.IsNullOrEmpty(agyLog) && account is null && Has(agyLog, "not logged into"))
        {
            return AgySetupState.LoginRequired;
        }

        return IsLoginError(stdout) || IsLoginError(stderr) ? AgySetupState.LoginRequired : AgySetupState.Unknown;
    }

    /// <summary>The account in agy's "OAuth: authenticated successfully as &lt;email&gt;" log line (the last one), or null.</summary>
    public static string? SignedInAccount(string? agyLog)
    {
        if (string.IsNullOrEmpty(agyLog))
        {
            return null;
        }

        var matches = System.Text.RegularExpressions.Regex.Matches(agyLog, @"authenticated successfully as (\S+@[^\s,;]+)");
        return matches.Count == 0 ? null : matches[^1].Groups[1].Value.TrimEnd('.');
    }

    public static bool HasNetworkError(string? text) =>
        Has(text, "dial tcp") || Has(text, "connectex") || Has(text, "proxyconnect") || Has(text, "no such host") ||
        Has(text, "timed out waiting for available models") || Has(text, "context deadline exceeded") ||
        Has(text, "i/o timeout") || Has(text, "network is unreachable") || Has(text, "connection refused") ||
        Has(text, "TLS handshake timeout") || Has(text, "Client.Timeout exceeded");

    private static bool Has(string? text, string value) =>
        !string.IsNullOrEmpty(text) && text.Contains(value, StringComparison.OrdinalIgnoreCase);
}
