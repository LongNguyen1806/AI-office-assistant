using System.Diagnostics;
using System.Text;
using System.Text.Json.Nodes;
using OfficeAiChat.Core.Agy;

namespace OfficeAiChat.Core.Acp;

/// <summary>
/// Keeps one `agy acp` process alive for a chat pane and runs each user request as ONE agent turn:
/// the agent reads and edits the open document itself through the add-in's MCP tools, sees the real
/// results and answers — no restart of agy between reading, editing and verifying.
/// </summary>
public sealed class AgyAcpRunner : IAgentRunner
{
    /// <summary>
    /// agy data folder of the add-in (relative to ~/.gemini). Its own settings.json sets toolPermission=request-review,
    /// so the user's global agy setting (often "always-proceed") never applies to the add-in: every edit and command
    /// of agy's built-in tools is sent to <see cref="AgentPermissionPolicy"/>. Sign-in is shared with the normal agy.
    /// </summary>
    public const string AgentAppDataDirName = "officeai-agy";

    public static string AgentDataDirectory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".gemini", AgentAppDataDirName);

    /// <summary>Writes the add-in's agy settings (tool permission review) before agy starts.</summary>
    internal static void EnsureAgentSettings(string? directory = null)
    {
        var dir = directory ?? AgentDataDirectory;
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "settings.json");
        JsonObject settings;
        try
        {
            settings = File.Exists(path) && JsonNode.Parse(File.ReadAllText(path)) is JsonObject existing ? existing : new JsonObject();
        }
        catch (Exception)
        {
            settings = new JsonObject();
        }

        if (settings["toolPermission"]?.GetValue<string>() == "request-review")
        {
            return;
        }

        settings["toolPermission"] = "request-review";
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(path, settings.ToJsonString(new System.Text.Json.JsonSerializerOptions { WriteIndented = true }));
    }

    private readonly Func<string> _executablePathProvider;
    private readonly TimeSpan _serverBusyGrace;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly Func<string?, string?, bool, string, (Stream ToAgent, Stream FromAgent, IDisposable Lifetime)>? _transportFactory;

    private Process? _process;
    private IDisposable? _lifetime;
    private AcpConnection? _connection;
    private string? _launchKey;
    private string? _logFilePath;
    private readonly StringBuilder _stderr = new();

    private string? _sessionId;
    private string? _sessionModel;
    private string? _sessionToolsUrl;
    private bool _supportsPromptImages;

    // Turn state (only one turn at a time, guarded by _gate).
    private volatile bool _turnActive;
    private Action<AgentEvent>? _sink;
    private AgentPermissionScope _permissionScope = new(null, null, null);
    private readonly StringBuilder _turnText = new();
    private long _lastProgressTicks;

    public AgyAcpRunner(Func<string> executablePathProvider, TimeSpan? serverBusyGrace = null)
    {
        _executablePathProvider = executablePathProvider;
        _serverBusyGrace = serverBusyGrace is { } g && g > TimeSpan.Zero ? g : AgyCliClient.DefaultServerBusyGrace;
    }

    /// <summary>Test hook: supplies the agent's stdio instead of starting `agy acp`.</summary>
    internal AgyAcpRunner(
        Func<string?, string?, bool, string, (Stream, Stream, IDisposable)> transportFactory,
        TimeSpan? serverBusyGrace = null)
        : this(() => "agy", serverBusyGrace)
    {
        _transportFactory = transportFactory;
    }

    /// <summary>Number of times an agent process was started (one per pane unless the linked folder/sandbox changes).</summary>
    public int ProcessStarts { get; private set; }

    /// <summary>True when the active ACP agent advertised <c>promptCapabilities.image = true</c> in <c>initialize</c>.</summary>
    public bool SupportsPromptImages => _supportsPromptImages;

    public async Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            await EnsureProcessAsync(request, cancellationToken).ConfigureAwait(false);
            var startedNew = await EnsureSessionAsync(request, onEvent, cancellationToken).ConfigureAwait(false);
            onEvent?.Invoke(new AgentEvent(AgentEventKind.SessionReady, _sessionId!));
            await EnsureModelAsync(request.Model, cancellationToken).ConfigureAwait(false);
            return await PromptAsync(request, onEvent, startedNew, cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            _gate.Release();
        }
    }

    // ---------------------------------------------------------------- process

    private async Task EnsureProcessAsync(AgentTurnRequest request, CancellationToken ct)
    {
        var key = $"{request.WorkspaceDirectory}|{request.LinkedDirectory}|{request.Sandbox}|{request.WorkspaceFingerprint}";
        if (_connection is { IsClosed: false } && key == _launchKey)
        {
            return;
        }

        await StopProcessAsync().ConfigureAwait(false);
        _launchKey = key;
        _sessionId = null;
        _sessionModel = null;
        _sessionToolsUrl = null;
        _toolsConfirmedFor = null;

        Stream toAgent, fromAgent;
        if (_transportFactory is not null)
        {
            (toAgent, fromAgent, _lifetime) = _transportFactory(request.WorkspaceDirectory, request.LinkedDirectory, request.Sandbox, string.Empty);
        }
        else
        {
            _logFilePath = CreateLogPath();
            var psi = new ProcessStartInfo
            {
                FileName = _executablePathProvider(),
                WorkingDirectory = request.WorkspaceDirectory,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            };
            OfficeAiChat.Core.Agy.AgyCliClient.ApplyAddInEnvironment(psi);
            EnsureAgentSettings();
            psi.ArgumentList.Add("acp");
            psi.ArgumentList.Add("--app-data-dir");
            psi.ArgumentList.Add(AgentAppDataDirName);
            psi.ArgumentList.Add("--log-file");
            psi.ArgumentList.Add(_logFilePath);
            // LinkedDirectory may list several folders joined with '|': one --add-dir each.
            foreach (var dir in OfficeAiChat.Core.Scripting.LinkedPaths.Split(request.LinkedDirectory))
            {
                psi.ArgumentList.Add("--add-dir");
                psi.ArgumentList.Add(dir);
            }

            if (request.Sandbox)
            {
                psi.ArgumentList.Add("--sandbox");
            }

            _process = new Process { StartInfo = psi, EnableRaisingEvents = true };
            try
            {
                _process.Start();
            }
            catch (Exception ex)
            {
                throw new AgentUnavailableException($"Không khởi chạy được agy ({psi.FileName}): {ex.Message}", ex);
            }

            _stderr.Clear();
            _process.ErrorDataReceived += (_, e) =>
            {
                if (e.Data is not null)
                {
                    lock (_stderr)
                    {
                        if (_stderr.Length < 8000) _stderr.AppendLine(e.Data);
                    }
                }
            };
            _process.BeginErrorReadLine();
            toAgent = _process.StandardInput.BaseStream;
            fromAgent = _process.StandardOutput.BaseStream;
        }

        ProcessStarts++;
        _connection = new AcpConnection(toAgent, fromAgent);
        _connection.Notification += OnNotification;
        _connection.RequestHandler = OnAgentRequestAsync;

        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(60));
        try
        {
            var initResult = await _connection.RequestAsync("initialize", new JsonObject
            {
                ["protocolVersion"] = 1,
                ["clientCapabilities"] = new JsonObject
                {
                    ["fs"] = new JsonObject { ["readTextFile"] = false, ["writeTextFile"] = false },
                    ["terminal"] = false
                },
                ["clientInfo"] = new JsonObject { ["name"] = "Office AI", ["version"] = "1.0" }
            }, timeout.Token).ConfigureAwait(false);
            _supportsPromptImages = initResult?["agentCapabilities"]?["promptCapabilities"]?["image"]?.GetValue<bool>() == true;
        }
        catch (Exception ex) when (ex is not OperationCanceledException || !ct.IsCancellationRequested)
        {
            _supportsPromptImages = false;
            var detail = StderrText();
            await StopProcessAsync().ConfigureAwait(false);
            throw new AgentUnavailableException(
                $"agy ACP không khởi động được: {ex.Message}{(detail.Length > 0 ? "\n" + detail : string.Empty)}", ex);
        }
    }

    private async Task StopProcessAsync()
    {
        _supportsPromptImages = false;
        var connection = _connection;
        _connection = null;
        if (connection is not null)
        {
            connection.Notification -= OnNotification;
            await connection.DisposeAsync().ConfigureAwait(false);
        }

        if (_process is not null)
        {
            try
            {
                if (!_process.HasExited)
                {
                    _process.Kill(entireProcessTree: true);
                }
            }
            catch
            {
                // already gone
            }

            _process.Dispose();
            _process = null;
        }

        _lifetime?.Dispose();
        _lifetime = null;
        TryDelete(_logFilePath);
        _logFilePath = null;
    }

    // ---------------------------------------------------------------- session

    private JsonArray McpServers(McpServerEndpoint? tools)
    {
        var list = new JsonArray();
        if (tools is not null)
        {
            list.Add(new JsonObject
            {
                ["type"] = "http",
                ["name"] = tools.Name,
                ["url"] = tools.Url,
                ["headers"] = new JsonArray(new JsonObject
                {
                    ["name"] = "Authorization",
                    ["value"] = "Bearer " + tools.BearerToken
                })
            });
        }

        return list;
    }

    /// <returns>True when a new agy conversation was started (none to resume, or it no longer exists).</returns>
    private async Task<bool> EnsureSessionAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken ct)
    {
        var toolsUrl = request.OfficeTools?.Url;
        var wanted = string.IsNullOrWhiteSpace(request.SessionId) ? null : request.SessionId.Trim();
        // No conversation id = the chat has no agy conversation yet (new chat, or history was compacted):
        // always start a fresh one instead of continuing whatever this process talked about last.
        if (_sessionId is not null && wanted is not null && toolsUrl == _sessionToolsUrl &&
            string.Equals(wanted, _sessionId, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var connection = _connection!;
        var toolsServer = request.OfficeTools?.Server;
        var listedBefore = toolsServer?.ToolsListCount ?? 0;
        if (wanted is not null)
        {
            try
            {
                await connection.RequestAsync("session/load", new JsonObject
                {
                    ["sessionId"] = wanted,
                    ["cwd"] = request.WorkspaceDirectory,
                    ["mcpServers"] = McpServers(request.OfficeTools)
                }, ct).ConfigureAwait(false);
                _sessionId = wanted;
                _sessionModel = null;
                _sessionToolsUrl = toolsUrl;
                await SetAutoModeAsync(ct).ConfigureAwait(false);
                await EnsureToolsLoadedAsync(toolsServer, listedBefore, onEvent, ct).ConfigureAwait(false);
                return false;
            }
            catch (AcpException)
            {
                onEvent?.Invoke(new AgentEvent(AgentEventKind.Status, "Hội thoại cũ không còn trong agy, đã bắt đầu hội thoại mới."));
            }
        }

        var created = await connection.RequestAsync("session/new", new JsonObject
        {
            ["cwd"] = request.WorkspaceDirectory,
            ["mcpServers"] = McpServers(request.OfficeTools)
        }, ct).ConfigureAwait(false);

        _sessionId = created?["sessionId"]?.GetValue<string>()
                     ?? throw new InvalidOperationException("agy không trả về mã phiên (sessionId).");
        _sessionModel = created?["models"]?["currentModelId"]?.GetValue<string>();
        _sessionToolsUrl = toolsUrl;
        await SetAutoModeAsync(ct).ConfigureAwait(false);
        await EnsureToolsLoadedAsync(toolsServer, listedBefore, onEvent, ct).ConfigureAwait(false);
        return true;
    }

    /// <summary>How long a new session may take to fetch the office_* tools before the turn goes on without them.</summary>
    internal static TimeSpan ToolsLoadTimeout { get; set; } = TimeSpan.FromSeconds(10);

    /// <summary>The tool server this agy process has already fetched the tools from (agy fetches once per process).</summary>
    private OfficeAiChat.Core.Mcp.McpHttpServer? _toolsConfirmedFor;

    /// <summary>
    /// agy loads a session's MCP servers in the background: a prompt sent before that finishes runs without the office_*
    /// tools and the model answers "không có công cụ office_*". So on the first session of each agy process, wait until
    /// agy has actually fetched tools/list from our server (about 1 s). Later sessions of the same process reuse them.
    /// </summary>
    private async Task EnsureToolsLoadedAsync(OfficeAiChat.Core.Mcp.McpHttpServer? server, long listedBefore, Action<AgentEvent>? onEvent, CancellationToken ct)
    {
        if (server is null || ReferenceEquals(server, _toolsConfirmedFor))
        {
            return;
        }

        if (await server.WaitForToolsListAsync(listedBefore, ToolsLoadTimeout, ct).ConfigureAwait(false))
        {
            _toolsConfirmedFor = server;
            return;
        }

        onEvent?.Invoke(new AgentEvent(AgentEventKind.Status,
            $"⚠ agy chưa nạp bộ công cụ Office sau {ToolsLoadTimeout.TotalSeconds:0} giây; lượt này có thể không sửa được tài liệu."));
    }

    private async Task SetAutoModeAsync(CancellationToken ct)
    {
        // "default" asks before edits and commands; AgentPermissionPolicy answers each request.
        // ("auto" would let agy approve edits and commands it considers safe on its own.)
        try
        {
            await _connection!.RequestAsync("session/set_mode", new JsonObject
            {
                ["sessionId"] = _sessionId,
                ["modeId"] = "default"
            }, ct).ConfigureAwait(false);
        }
        catch (AcpException)
        {
            // Older agy without modes: permission requests are still auto-answered.
        }
    }

    private async Task EnsureModelAsync(string model, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(model) || string.Equals(model, _sessionModel, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        try
        {
            await _connection!.RequestAsync("session/set_model", new JsonObject
            {
                ["sessionId"] = _sessionId,
                ["modelId"] = model
            }, ct).ConfigureAwait(false);
            _sessionModel = model;
        }
        catch (AcpException ex)
        {
            throw new InvalidOperationException($"invalid model selection: {model} ({ex.Message})", ex);
        }
    }

    // ---------------------------------------------------------------- prompt

    private async Task<AgentTurnResult> PromptAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, bool startedNew, CancellationToken ct)
    {
        var connection = _connection!;
        _turnText.Clear();
        _sink = onEvent;
        _permissionScope = new AgentPermissionScope(request.LinkedDirectory, request.WorkspaceDirectory, AgentDataDirectory);
        Interlocked.Exchange(ref _lastProgressTicks, Environment.TickCount64);
        _turnActive = true;

        using var turnCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        string? serverError = null;
        var monitor = MonitorAsync(request.TimeoutSeconds, onEvent, error =>
        {
            serverError = error;
            try { turnCts.Cancel(); } catch (ObjectDisposedException) { }
        }, turnCts.Token);

        try
        {
            var promptBlocks = new JsonArray(new JsonObject { ["type"] = "text", ["text"] = request.Prompt });
            if (_supportsPromptImages && request.Images is { Count: > 0 })
            {
                foreach (var img in request.Images)
                {
                    if (!string.IsNullOrWhiteSpace(img.Base64Data) && !string.IsNullOrWhiteSpace(img.MimeType))
                    {
                        promptBlocks.Add(new JsonObject
                        {
                            ["type"] = "image",
                            ["data"] = img.Base64Data,
                            ["mimeType"] = img.MimeType
                        });
                    }
                }
            }

            var promptTask = connection.RequestAsync("session/prompt", new JsonObject
            {
                ["sessionId"] = _sessionId,
                ["prompt"] = promptBlocks
            }, CancellationToken.None);

            var finished = await Task.WhenAny(promptTask, Task.Delay(Timeout.Infinite, turnCts.Token)).ConfigureAwait(false);
            if (finished != promptTask)
            {
                // User pressed Stop, the server stayed busy too long, or nothing happened before the timeout.
                try { await connection.NotifyAsync("session/cancel", new JsonObject { ["sessionId"] = _sessionId }).ConfigureAwait(false); } catch { }
                await Task.WhenAny(promptTask, Task.Delay(TimeSpan.FromSeconds(10))).ConfigureAwait(false);
                if (ct.IsCancellationRequested)
                {
                    throw new InvalidOperationException("Đã dừng theo yêu cầu người dùng.");
                }

                throw new InvalidOperationException(serverError ?? $"Quá thời gian chờ ({request.TimeoutSeconds}s) mà agy không có tiến triển.");
            }

            JsonNode? result;
            try
            {
                result = await promptTask.ConfigureAwait(false);
            }
            catch (AcpException ex)
            {
                throw new InvalidOperationException(ex.Message, ex);
            }
            catch (IOException ex)
            {
                var detail = StderrText();
                throw new InvalidOperationException($"{ex.Message}{(detail.Length > 0 ? "\n" + detail : string.Empty)}", ex);
            }

            var stopReason = result?["stopReason"]?.GetValue<string>() ?? "end_turn";
            AgentUsage? usage = null;
            if (result?["usage"] is JsonObject u)
            {
                usage = new AgentUsage(
                    Long(u, "inputTokens"), Long(u, "outputTokens"), Long(u, "cachedReadTokens"),
                    Long(u, "thoughtTokens"), Long(u, "totalTokens"));
            }

            if (stopReason == "refusal")
            {
                throw new InvalidOperationException("AI từ chối thực hiện yêu cầu này.");
            }

            return new AgentTurnResult(_sessionId!, _turnText.ToString(), stopReason, usage, startedNew);
        }
        finally
        {
            _turnActive = false;
            _sink = null;
            turnCts.Cancel();
            try { await monitor.ConfigureAwait(false); } catch { }
        }
    }

    private static long Long(JsonObject o, string name)
    {
        try { return o[name]?.GetValue<long>() ?? 0; } catch { return 0; }
    }

    /// <summary>
    /// Watches the turn: a 503 in agy's log shows a busy status and is tolerated for the grace period as long as
    /// nothing else happens; no progress at all for the timeout stops the turn too.
    /// </summary>
    private async Task MonitorAsync(int timeoutSeconds, Action<AgentEvent>? onEvent, Action<string> stop, CancellationToken ct)
    {
        var logPath = _logFilePath;
        long offset = 0;
        try
        {
            if (logPath is not null && File.Exists(logPath))
            {
                offset = new FileInfo(logPath).Length;
            }
        }
        catch { }

        long? busySince = null;
        string? busyError = null;
        var timeout = TimeSpan.FromSeconds(Math.Max(30, timeoutSeconds));
        try
        {
            while (!ct.IsCancellationRequested)
            {
                await Task.Delay(TimeSpan.FromSeconds(1), ct).ConfigureAwait(false);
                var now = Environment.TickCount64;
                var lastProgress = Interlocked.Read(ref _lastProgressTicks);

                var error = ReadNewCapacityError(logPath, ref offset);
                if (error is not null)
                {
                    busyError = error;
                    if (busySince is null)
                    {
                        busySince = now;
                        onEvent?.Invoke(new AgentEvent(AgentEventKind.Status, AgyCliClient.BuildServerBusyStatus(_serverBusyGrace)));
                    }
                }
                else if (busySince is { } since && lastProgress > since)
                {
                    busySince = null; // agy got through
                    onEvent?.Invoke(new AgentEvent(AgentEventKind.Status, string.Empty));
                }

                if (busySince is { } b && TimeSpan.FromMilliseconds(now - b) >= _serverBusyGrace)
                {
                    stop(busyError ?? "UNAVAILABLE (code 503)");
                    return;
                }

                if (busySince is null && TimeSpan.FromMilliseconds(now - lastProgress) >= timeout)
                {
                    stop($"Quá thời gian chờ ({timeout.TotalSeconds:0}s) mà agy không có tiến triển.");
                    return;
                }
            }
        }
        catch (OperationCanceledException)
        {
        }
    }

    private static string? ReadNewCapacityError(string? path, ref long offset)
    {
        if (path is null || !File.Exists(path))
        {
            return null;
        }

        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (stream.Length <= offset)
            {
                return null;
            }

            stream.Seek(offset, SeekOrigin.Begin);
            using var reader = new StreamReader(stream, new UTF8Encoding(false));
            var text = reader.ReadToEnd();
            var lastNewline = text.LastIndexOf('\n');
            if (lastNewline < 0)
            {
                return null;
            }

            offset += Encoding.UTF8.GetByteCount(text[..(lastNewline + 1)]);
            return AgyCliClient.DetectServerCapacityError(text[..lastNewline]);
        }
        catch (IOException)
        {
            return null;
        }
    }

    // ---------------------------------------------------------------- agent → client

    private void OnNotification(string method, JsonNode? parameters)
    {
        if (method != "session/update" || !_turnActive)
        {
            return; // history replayed by session/load, or updates outside a turn
        }

        if (!string.Equals(parameters?["sessionId"]?.GetValue<string>(), _sessionId, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        var update = parameters?["update"];
        var kind = update?["sessionUpdate"]?.GetValue<string>();
        if (kind is null or "usage_update" or "available_commands_update")
        {
            return;
        }

        Interlocked.Exchange(ref _lastProgressTicks, Environment.TickCount64);
        switch (kind)
        {
            case "agent_message_chunk":
                var text = update?["content"]?["text"]?.GetValue<string>();
                if (!string.IsNullOrEmpty(text))
                {
                    _turnText.Append(text);
                    _sink?.Invoke(new AgentEvent(AgentEventKind.TextDelta, text));
                }

                break;

            case "tool_call":
                var title = update?["title"]?.GetValue<string>() ?? "công cụ";
                _sink?.Invoke(new AgentEvent(AgentEventKind.ToolStarted, title));
                break;

            case "tool_call_update":
                var updateStatus = update?["status"]?.GetValue<string>();
                if (string.Equals(updateStatus, "failed", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(updateStatus, "error", StringComparison.OrdinalIgnoreCase))
                {
                    var failedTitle = update?["title"]?.GetValue<string>() ?? "công cụ";
                    var rawDetail = update?["rawOutput"]?.ToString() ?? update?["content"]?.ToString();
                    var compactDetail = string.IsNullOrWhiteSpace(rawDetail)
                        ? string.Empty
                        : rawDetail.Replace('\r', ' ').Replace('\n', ' ').Trim();
                    if (compactDetail.Length > 200)
                    {
                        compactDetail = compactDetail[..200] + "…";
                    }

                    var statusText = string.IsNullOrWhiteSpace(compactDetail)
                        ? $"⚠ Công cụ báo lỗi: {failedTitle}"
                        : $"⚠ Công cụ báo lỗi: {failedTitle} — {compactDetail}";
                    _sink?.Invoke(new AgentEvent(AgentEventKind.Status, statusText));
                }

                break;
        }
    }

    private Task<JsonNode?> OnAgentRequestAsync(string method, JsonNode? parameters)
    {
        if (method == "session/request_permission")
        {
            var toolCall = parameters?["toolCall"];
            var decision = AgentPermissionPolicy.Decide(toolCall, _permissionScope);
            if (!decision.Allow)
            {
                var title = toolCall?["title"]?.GetValue<string>() ?? toolCall?["name"]?.GetValue<string>() ?? "công cụ";
                if (title.Length > 100) title = title[..100] + "…";
                _sink?.Invoke(new AgentEvent(AgentEventKind.Status, $"⛔ Đã chặn: {title} — {decision.Reason}"));
            }

            return Task.FromResult<JsonNode?>(AgentPermissionPolicy.Answer(parameters, decision));
        }

        throw new AcpException(-32601, $"Office AI không hỗ trợ {method}.");
    }

    // ---------------------------------------------------------------- helpers

    private string StderrText()
    {
        lock (_stderr)
        {
            return _stderr.ToString().Trim();
        }
    }

    private static string CreateLogPath()
    {
        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeAiChat", "agy-run-logs");
        Directory.CreateDirectory(dir);
        return Path.Combine(dir, $"acp-{Guid.NewGuid():N}.log");
    }

    private static void TryDelete(string? path)
    {
        if (path is null)
        {
            return;
        }

        try { File.Delete(path); } catch { }
    }

    /// <summary>
    /// Stops the running agy process: it keeps the signed-in account in memory, so after a logout or an account
    /// switch the next turn must start a fresh one (which happens by itself on the next RunTurnAsync).
    /// </summary>
    public async Task ResetProcessAsync()
    {
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            await StopProcessAsync().ConfigureAwait(false);
        }
        finally
        {
            _gate.Release();
        }
    }

    public async ValueTask DisposeAsync()
    {
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            await StopProcessAsync().ConfigureAwait(false);
        }
        finally
        {
            _gate.Release();
        }
    }
}
