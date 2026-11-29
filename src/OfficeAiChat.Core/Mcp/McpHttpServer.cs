using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace OfficeAiChat.Core.Mcp;

/// <summary>A tool the add-in offers to the agent over MCP.</summary>
public sealed record McpTool(
    string Name,
    string Description,
    JsonObject InputSchema,
    Func<JsonObject, CancellationToken, Task<McpToolResult>> Handler);

public sealed record McpImageContent(string Base64Data, string MimeType);

public sealed record McpToolResult(string Text, bool IsError = false, IReadOnlyList<McpImageContent>? Images = null);

/// <summary>
/// Minimal MCP server (Streamable HTTP transport, JSON responses) bound to 127.0.0.1 on a random port.
/// Every request must carry the per-server bearer token, so other local programs cannot call the tools.
/// Written on raw sockets (no HttpListener) so no URL reservation or admin rights are needed.
/// </summary>
public sealed class McpHttpServer : IAsyncDisposable
{
    private const string ProtocolVersion = "2025-03-26";
    private const int MaxBodyBytes = 8 * 1024 * 1024;
    private const int MaxHeaderBytes = 64 * 1024;
    private const int MaxConnections = 16;
    private static readonly TimeSpan ReadTimeout = TimeSpan.FromSeconds(30);
    private static readonly TimeSpan IdleTimeout = TimeSpan.FromMinutes(10);
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

    private readonly IReadOnlyList<McpTool> _tools;
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _cts = new();
    private readonly byte[] _tokenBytes;
    private Task? _acceptLoop;
    private int _openConnections;

    public McpHttpServer(string serverName, IReadOnlyList<McpTool> tools)
    {
        ServerName = serverName;
        _tools = tools;
        Token = Convert.ToHexString(RandomNumberGenerator.GetBytes(24)).ToLowerInvariant();
        _tokenBytes = Encoding.ASCII.GetBytes("Bearer " + Token);
        _listener = new TcpListener(IPAddress.Loopback, 0);
    }

    public string ServerName { get; }

    public string Token { get; }

    public string Url { get; private set; } = string.Empty;

    private long _toolsListCount;
    private readonly object _toolsListLock = new();
    private TaskCompletionSource _toolsListed = new(TaskCreationOptions.RunContinuationsAsynchronously);

    /// <summary>How many times an agent has fetched the tool list (tools/list) from this server.</summary>
    public long ToolsListCount => Interlocked.Read(ref _toolsListCount);

    /// <summary>
    /// Waits until an agent fetches the tool list again after <paramref name="seenCount"/> fetches. This is the only
    /// reliable sign that agy really has the office_* tools: it loads a session's MCP servers in the background, and
    /// a prompt sent before that finishes runs without them (the model then answers "no office_* tools").
    /// </summary>
    public async Task<bool> WaitForToolsListAsync(long seenCount, TimeSpan timeout, CancellationToken ct)
    {
        var deadline = DateTime.UtcNow + timeout;
        while (ToolsListCount <= seenCount)
        {
            Task listed;
            lock (_toolsListLock)
            {
                listed = _toolsListed.Task;
            }

            if (ToolsListCount > seenCount)
            {
                break;
            }

            var remaining = deadline - DateTime.UtcNow;
            if (remaining <= TimeSpan.Zero)
            {
                return false;
            }

            await Task.WhenAny(listed, Task.Delay(remaining, ct)).ConfigureAwait(false);
            ct.ThrowIfCancellationRequested();
        }

        return true;
    }

    private void NotifyToolsListed()
    {
        Interlocked.Increment(ref _toolsListCount);
        TaskCompletionSource previous;
        lock (_toolsListLock)
        {
            previous = _toolsListed;
            _toolsListed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        }

        previous.TrySetResult();
    }

    public void Start()
    {
        if (_acceptLoop is not null)
        {
            return;
        }

        _listener.Start();
        var port = ((IPEndPoint)_listener.LocalEndpoint).Port;
        Url = $"http://127.0.0.1:{port}/mcp";
        _acceptLoop = Task.Run(AcceptLoopAsync);
    }

    private async Task AcceptLoopAsync()
    {
        while (!_cts.IsCancellationRequested)
        {
            TcpClient client;
            try
            {
                client = await _listener.AcceptTcpClientAsync(_cts.Token).ConfigureAwait(false);
            }
            catch
            {
                break;
            }

            // A local program that opens many idle connections must not exhaust the add-in.
            if (Interlocked.Increment(ref _openConnections) > MaxConnections)
            {
                Interlocked.Decrement(ref _openConnections);
                client.Dispose();
                continue;
            }

            _ = Task.Run(async () =>
            {
                try
                {
                    await HandleConnectionAsync(client).ConfigureAwait(false);
                }
                finally
                {
                    Interlocked.Decrement(ref _openConnections);
                }
            });
        }
    }

    private async Task HandleConnectionAsync(TcpClient client)
    {
        using (client)
        {
            try
            {
                var stream = client.GetStream();
                while (!_cts.IsCancellationRequested)
                {
                    HttpRequest? request;
                    using (var idle = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token))
                    {
                        // Keep-alive connections may sit idle while the model thinks; a request that has started
                        // must arrive completely within ReadTimeout (slow or stalled senders are dropped).
                        idle.CancelAfter(IdleTimeout);
                        request = await ReadRequestAsync(stream, _tokenBytes, idle.Token).ConfigureAwait(false);
                    }

                    if (request is null)
                    {
                        return;
                    }

                    if (request.Unauthorized)
                    {
                        // Only /mcp answers 401; anything else (agy's OAuth discovery, GET /.well-known/
                        // oauth-protected-resource[/mcp], sent without the token) is 404 = "no OAuth here".
                        var refusal = IsMcpPath(request.Path) ? 401 : 404;
                        if (HasBody(request.Headers))
                        {
                            // The body was not read (unauthenticated callers cannot make the add-in buffer 8 MB), so the
                            // connection cannot be reused: say so, so the client does not send its next request into it.
                            await WriteResponseAsync(stream, refusal, [], null, close: true).ConfigureAwait(false);
                            return;
                        }

                        // No body: keep the connection. Closing it silently was the cause of agy sometimes never loading
                        // the office_* tools — it reused the connection for tools/list, the request was lost, and the
                        // model then answered "không có công cụ office_*".
                        await WriteResponseAsync(stream, refusal, [], null).ConfigureAwait(false);
                        continue;
                    }

                    var (status, body, contentType) = await RouteAsync(request).ConfigureAwait(false);
                    await WriteResponseAsync(stream, status, body, contentType, close: request.Close).ConfigureAwait(false);
                    if (request.Close)
                    {
                        return;
                    }
                }
            }
            catch
            {
                // Connection dropped.
            }
        }
    }

    private sealed record HttpRequest(string Method, string Path, Dictionary<string, string> Headers, byte[] Body, bool Close, bool Unauthorized = false);

    private static async Task<HttpRequest?> ReadRequestAsync(NetworkStream stream, byte[] expectedAuthorization, CancellationToken idleCt)
    {
        var header = new List<byte>(512);
        var buffer = new byte[1];
        if (await stream.ReadAsync(buffer, idleCt).ConfigureAwait(false) == 0)
        {
            return null;
        }

        header.Add(buffer[0]);
        using var requestTimeout = CancellationTokenSource.CreateLinkedTokenSource(idleCt);
        requestTimeout.CancelAfter(ReadTimeout);
        var ct = requestTimeout.Token;
        while (!(header.Count >= 4 && header[^4] == '\r' && header[^3] == '\n' && header[^2] == '\r' && header[^1] == '\n'))
        {
            var read = await stream.ReadAsync(buffer, ct).ConfigureAwait(false);
            if (read == 0 || header.Count > MaxHeaderBytes)
            {
                return null;
            }

            header.Add(buffer[0]);
        }

        var lines = Encoding.ASCII.GetString(header.ToArray()).Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        if (lines.Length == 0)
        {
            return null;
        }

        var requestLine = lines[0].Split(' ');
        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var line in lines.Skip(1))
        {
            var colon = line.IndexOf(':');
            if (colon > 0)
            {
                headers[line[..colon].Trim()] = line[(colon + 1)..].Trim();
            }
        }

        var method = requestLine.Length > 0 ? requestLine[0] : string.Empty;
        var path = requestLine.Length > 1 ? requestLine[1] : string.Empty;
        var close = headers.TryGetValue("Connection", out var conn) && conn.Equals("close", StringComparison.OrdinalIgnoreCase);
        if (!headers.TryGetValue("Authorization", out var auth) ||
            !CryptographicOperations.FixedTimeEquals(Encoding.ASCII.GetBytes(auth), expectedAuthorization))
        {
            return new HttpRequest(method, path, headers, [], true, Unauthorized: true);
        }

        var length = headers.TryGetValue("Content-Length", out var cl) && int.TryParse(cl, out var n) ? n : 0;
        if (length < 0 || length > MaxBodyBytes)
        {
            return null;
        }

        var body = new byte[length];
        var offset = 0;
        while (offset < length)
        {
            var read = await stream.ReadAsync(body.AsMemory(offset, length - offset), ct).ConfigureAwait(false);
            if (read == 0)
            {
                return null;
            }

            offset += read;
        }

        return new HttpRequest(method, path, headers, body, close);
    }

    private static bool HasBody(Dictionary<string, string> headers) =>
        headers.ContainsKey("Transfer-Encoding") ||
        (headers.TryGetValue("Content-Length", out var cl) && (!int.TryParse(cl, out var n) || n != 0));

    private static async Task WriteResponseAsync(NetworkStream stream, int status, byte[] body, string? contentType, bool close = false)
    {
        var reason = status switch { 200 => "OK", 202 => "Accepted", 401 => "Unauthorized", 404 => "Not Found", 405 => "Method Not Allowed", _ => "Bad Request" };
        var head = new StringBuilder();
        head.Append($"HTTP/1.1 {status} {reason}\r\n");
        if (contentType is not null)
        {
            head.Append($"Content-Type: {contentType}\r\n");
        }

        if (close)
        {
            head.Append("Connection: close\r\n");
        }

        head.Append($"Content-Length: {body.Length}\r\n\r\n");
        await stream.WriteAsync(Encoding.ASCII.GetBytes(head.ToString())).ConfigureAwait(false);
        if (body.Length > 0)
        {
            await stream.WriteAsync(body).ConfigureAwait(false);
        }

        await stream.FlushAsync().ConfigureAwait(false);
    }

    private static bool IsMcpPath(string rawPath) => string.Equals(rawPath.Split('?')[0], "/mcp", StringComparison.Ordinal);

    private async Task<(int Status, byte[] Body, string? ContentType)> RouteAsync(HttpRequest request)
    {
        if (!IsMcpPath(request.Path))
        {
            return (404, [], null);
        }

        if (!IsAuthorized(request))
        {
            return (401, [], null);
        }

        if (!request.Method.Equals("POST", StringComparison.OrdinalIgnoreCase))
        {
            return (405, [], null); // no server-initiated stream (GET/SSE) and nothing to delete
        }

        JsonNode? message;
        try
        {
            message = JsonNode.Parse(request.Body);
        }
        catch (JsonException)
        {
            return (400, Json(Error(null, -32700, "Parse error")), "application/json");
        }

        if (message is JsonArray batch)
        {
            var responses = new JsonArray();
            foreach (var item in batch.OfType<JsonObject>())
            {
                var r = await HandleMessageAsync(item).ConfigureAwait(false);
                if (r is not null) responses.Add(r);
            }

            return responses.Count == 0 ? (202, [], null) : (200, Json(responses), "application/json");
        }

        if (message is not JsonObject obj)
        {
            return (400, Json(Error(null, -32600, "Invalid Request")), "application/json");
        }

        var response = await HandleMessageAsync(obj).ConfigureAwait(false);
        return response is null ? (202, [], null) : (200, Json(response), "application/json");
    }

    private bool IsAuthorized(HttpRequest request)
    {
        if (!request.Headers.TryGetValue("Authorization", out var auth))
        {
            return false;
        }

        var given = Encoding.ASCII.GetBytes(auth);
        return CryptographicOperations.FixedTimeEquals(given, _tokenBytes);
    }

    /// <summary>Handles one JSON-RPC message; returns null for notifications.</summary>
    internal async Task<JsonObject?> HandleMessageAsync(JsonObject message)
    {
        var id = message["id"]?.DeepClone();
        var method = message["method"]?.GetValue<string>() ?? string.Empty;
        if (id is null)
        {
            return null; // notifications/initialized, cancelled, roots/list_changed ...
        }

        try
        {
            switch (method)
            {
                case "initialize":
                    return Result(id, new JsonObject
                    {
                        ["protocolVersion"] = message["params"]?["protocolVersion"]?.GetValue<string>() ?? ProtocolVersion,
                        ["capabilities"] = new JsonObject { ["tools"] = new JsonObject { ["listChanged"] = false } },
                        ["serverInfo"] = new JsonObject { ["name"] = ServerName, ["version"] = "1.0" }
                    });

                case "tools/list":
                    var list = new JsonArray();
                    foreach (var tool in _tools)
                    {
                        list.Add(new JsonObject
                        {
                            ["name"] = tool.Name,
                            ["description"] = tool.Description,
                            ["inputSchema"] = tool.InputSchema.DeepClone()
                        });
                    }

                    NotifyToolsListed();
                    return Result(id, new JsonObject { ["tools"] = list });

                case "tools/call":
                    var name = message["params"]?["name"]?.GetValue<string>() ?? string.Empty;
                    var args = message["params"]?["arguments"] as JsonObject ?? new JsonObject();
                    var target = _tools.FirstOrDefault(t => t.Name == name);
                    if (target is null)
                    {
                        return Error(id, -32602, $"Unknown tool: {name}");
                    }

                    McpToolResult toolResult;
                    try
                    {
                        toolResult = await target.Handler((JsonObject)args.DeepClone(), _cts.Token).ConfigureAwait(false);
                    }
                    catch (Exception ex) when (ex is UnauthorizedAccessException or InvalidOperationException or ArgumentException or IOException or TimeoutException or NotSupportedException)
                    {
                        // Expected refusals and tool errors: the message tells the agent what to do instead.
                        toolResult = new McpToolResult($"{ex.GetType().Name}: {ex.Message}", IsError: true);
                    }
                    catch (Exception ex)
                    {
                        toolResult = new McpToolResult($"Lỗi nội bộ của công cụ ({ex.GetType().Name}).", IsError: true);
                    }

                    var content = new JsonArray(new JsonObject { ["type"] = "text", ["text"] = toolResult.Text });
                    if (toolResult.Images is { Count: > 0 })
                    {
                        foreach (var img in toolResult.Images)
                        {
                            if (!string.IsNullOrWhiteSpace(img.Base64Data) && !string.IsNullOrWhiteSpace(img.MimeType))
                            {
                                content.Add(new JsonObject
                                {
                                    ["type"] = "image",
                                    ["data"] = img.Base64Data,
                                    ["mimeType"] = img.MimeType
                                });
                            }
                        }
                    }

                    return Result(id, new JsonObject
                    {
                        ["content"] = content,
                        ["isError"] = toolResult.IsError
                    });

                default:
                    // ping, server/discover, resources/list ...: answer with an empty result.
                    return Result(id, new JsonObject());
            }
        }
        catch (Exception ex)
        {
            return Error(id, -32603, $"Internal error ({ex.GetType().Name})");
        }
    }

    private static JsonObject Result(JsonNode? id, JsonNode result) =>
        new() { ["jsonrpc"] = "2.0", ["id"] = id, ["result"] = result };

    private static JsonObject Error(JsonNode? id, int code, string message) =>
        new() { ["jsonrpc"] = "2.0", ["id"] = id, ["error"] = new JsonObject { ["code"] = code, ["message"] = message } };

    private static byte[] Json(JsonNode node) => Utf8NoBom.GetBytes(node.ToJsonString());

    public async ValueTask DisposeAsync()
    {
        _cts.Cancel();
        try { _listener.Stop(); } catch { }
        if (_acceptLoop is not null)
        {
            try { await _acceptLoop.ConfigureAwait(false); } catch { }
        }

        _cts.Dispose();
    }
}
