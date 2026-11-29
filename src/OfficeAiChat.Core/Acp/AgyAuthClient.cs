using System.Diagnostics;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Acp;

/// <summary>Outcome of an ACP sign-in / sign-out.</summary>
/// <param name="Unsupported">This agy does not offer the operation over ACP (an older version): fall back to its own window.</param>
/// <param name="LoginUrl">A Google sign-in address agy reported, if any (shown as a link in case no browser opened).</param>
public sealed record AgyAuthResult(bool Success, bool Unsupported = false, string? Error = null, string? LoginUrl = null);

/// <summary>
/// Signs agy in or out through its Agent Client Protocol server — no terminal for the user. agy (1.5.20+) answers
/// <c>initialize</c> with <c>authMethods</c> ("oauth-personal" = Log in with Google: the browser opens the Google
/// sign-in and agy receives the result on a local loopback address) and the <c>auth.logout</c> capability. Both are
/// plain requests: the reply tells when the sign-in / sign-out is done, so nothing has to be polled.
/// A short-lived <c>agy acp</c> process is used, separate from the chat's own; the sign-in is stored in the Windows
/// credential store shared by every agy, so the chat's process is restarted afterwards by the caller.
/// </summary>
public sealed class AgyAuthClient
{
    public const string GoogleMethodId = "oauth-personal";

    /// <summary>How long a sign-in may wait for the user in the browser.</summary>
    public static readonly TimeSpan SignInTimeout = TimeSpan.FromMinutes(5);

    private static readonly Regex UrlRegex = new(@"https://accounts\.google\.com/[^\s""'<>]+", RegexOptions.Compiled);

    private readonly Func<string> _executablePathProvider;

    public AgyAuthClient(Func<string> executablePathProvider)
    {
        _executablePathProvider = executablePathProvider ?? throw new ArgumentNullException(nameof(executablePathProvider));
    }

    /// <summary>Raised when agy reports a Google sign-in address (so the host can offer it as a link).</summary>
    public event Action<string>? LoginUrlFound;

    /// <summary>"Log in with Google" through ACP. Completes when the user finished (or abandoned) the browser sign-in.</summary>
    public Task<AgyAuthResult> SignInAsync(CancellationToken cancellationToken) =>
        RunAsync(async (connection, init, ct) =>
        {
            var methods = init?["authMethods"] as JsonArray;
            if (methods is null || !methods.Any(m => (string?)m?["id"] == GoogleMethodId))
            {
                return new AgyAuthResult(false, Unsupported: true);
            }

            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(SignInTimeout);
            await connection.RequestAsync("authenticate", new JsonObject { ["methodId"] = GoogleMethodId }, timeout.Token)
                .ConfigureAwait(false);
            return new AgyAuthResult(true);
        }, cancellationToken);

    /// <summary>agy's own sign-out through ACP (the <c>auth.logout</c> capability).</summary>
    public Task<AgyAuthResult> SignOutAsync(CancellationToken cancellationToken) =>
        RunAsync(async (connection, init, ct) =>
        {
            if (init?["agentCapabilities"]?["auth"]?["logout"] is null)
            {
                return new AgyAuthResult(false, Unsupported: true);
            }

            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromSeconds(45));
            try
            {
                await connection.RequestAsync("logout", new JsonObject(), timeout.Token).ConfigureAwait(false);
            }
            catch (AcpException ex) when (ex.Code == -32601)
            {
                // Method not found under that name: the capability is "auth.logout".
                await connection.RequestAsync("auth/logout", new JsonObject(), timeout.Token).ConfigureAwait(false);
            }

            return new AgyAuthResult(true);
        }, cancellationToken);

    private async Task<AgyAuthResult> RunAsync(
        Func<AcpConnection, JsonNode?, CancellationToken, Task<AgyAuthResult>> operation,
        CancellationToken cancellationToken)
    {
        var psi = new ProcessStartInfo
        {
            FileName = _executablePathProvider(),
            WorkingDirectory = Path.GetTempPath(),
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true
        };
        Agy.AgyCliClient.ApplyAddInEnvironment(psi);
        psi.ArgumentList.Add("acp");
        psi.ArgumentList.Add("--app-data-dir");
        psi.ArgumentList.Add(AgyAcpRunner.AgentAppDataDirName);

        Process process;
        try
        {
            process = Process.Start(psi) ?? throw new InvalidOperationException("agy không khởi động được.");
        }
        catch (Exception ex)
        {
            return new AgyAuthResult(false, Error: $"Không chạy được agy: {ex.Message}");
        }

        string? loginUrl = null;
        void Seen(string? text)
        {
            if (loginUrl is null && text is not null && UrlRegex.Match(text) is { Success: true } m)
            {
                loginUrl = m.Value;
                try { LoginUrlFound?.Invoke(loginUrl); } catch { }
            }
        }

        process.ErrorDataReceived += (_, e) => Seen(e.Data);
        process.BeginErrorReadLine();
        try
        {
            await using var connection = new AcpConnection(process.StandardInput.BaseStream, process.StandardOutput.BaseStream);
            connection.Notification += (_, payload) => Seen(payload?.ToJsonString());
            connection.RequestHandler = (_, payload) =>
            {
                Seen(payload?.ToJsonString());
                return Task.FromResult<JsonNode?>(new JsonObject());
            };

            using var initTimeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            initTimeout.CancelAfter(TimeSpan.FromSeconds(60));
            var init = await connection.RequestAsync("initialize", new JsonObject
            {
                ["protocolVersion"] = 1,
                ["clientCapabilities"] = new JsonObject
                {
                    ["fs"] = new JsonObject { ["readTextFile"] = false, ["writeTextFile"] = false },
                    ["terminal"] = false
                },
                ["clientInfo"] = new JsonObject { ["name"] = "Office AI", ["version"] = "1.0" }
            }, initTimeout.Token).ConfigureAwait(false);

            var result = await operation(connection, init, cancellationToken).ConfigureAwait(false);
            return result with { LoginUrl = loginUrl };
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            return new AgyAuthResult(false, Error: "Đã hủy.", LoginUrl: loginUrl);
        }
        catch (OperationCanceledException)
        {
            return new AgyAuthResult(false, Error: "Quá thời gian chờ.", LoginUrl: loginUrl);
        }
        catch (Exception ex)
        {
            return new AgyAuthResult(false, Error: ex.Message, LoginUrl: loginUrl);
        }
        finally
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
                // already gone
            }

            process.Dispose();
        }
    }
}
