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

public sealed record McpToolResult(string Text, bool IsError = false);

/// <summary>
/// Minimal MCP server (Streamable HTTP transport, JSON responses) bound to 127.0.0.1 on a random port.
/// Every request must carry the per-server bearer token, so other local programs cannot call the tools.
/// Written on raw sockets (no HttpListener) so no URL reservation or admin rights are needed.
/// </summary>
public sealed class McpHttpServer : IAsyncDisposable
{
    private const string ProtocolVersion = "2025-03-26";
    private const int MaxBodyBytes = 8 * 1024 * 1024;
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

    private readonly IReadOnlyList<McpTool> _tools;
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _cts = new();
    private readonly byte[] _tokenBytes;
    private Task? _acceptLoop;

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

            _ = Task.Run(() => HandleConnectionAsync(client));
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
                    var request = await ReadRequestAsync(stream, _cts.Token).ConfigureAwait(false);
                    if (request is null)
                    {
                        return;
                    }

                    var (status, body, contentType) = await RouteAsync(request).ConfigureAwait(false);
                    await WriteResponseAsync(stream, status, body, contentType).ConfigureAwait(false);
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

    private sealed record HttpRequest(string Method, string Path, Dictionary<string, string> Headers, byte[] Body, bool Close);

    private static async Task<HttpRequest?> ReadRequestAsync(NetworkStream stream, CancellationToken ct)
    {
        var header = new List<byte>(512);
        var buffer = new byte[1];
        while (!(header.Count >= 4 && header[^4] == '\r' && header[^3] == '\n' && header[^2] == '\r' && header[^1] == '\n'))
        {
            var read = await stream.ReadAsync(buffer, ct).ConfigureAwait(false);
            if (read == 0 || header.Count > 64 * 1024)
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

        var close = headers.TryGetValue("Connection", out var conn) && conn.Equals("close", StringComparison.OrdinalIgnoreCase);
        return new HttpRequest(
            requestLine.Length > 0 ? requestLine[0] : string.Empty,
            requestLine.Length > 1 ? requestLine[1] : string.Empty,
            headers,
            body,
            close);
    }

    private static async Task WriteResponseAsync(NetworkStream stream, int status, byte[] body, string? contentType)
    {
        var reason = status switch { 200 => "OK", 202 => "Accepted", 401 => "Unauthorized", 404 => "Not Found", 405 => "Method Not Allowed", _ => "Bad Request" };
        var head = new StringBuilder();
        head.Append($"HTTP/1.1 {status} {reason}\r\n");
        if (contentType is not null)
        {
            head.Append($"Content-Type: {contentType}\r\n");
        }

        head.Append($"Content-Length: {body.Length}\r\n\r\n");
        await stream.WriteAsync(Encoding.ASCII.GetBytes(head.ToString())).ConfigureAwait(false);
        if (body.Length > 0)
        {
            await stream.WriteAsync(body).ConfigureAwait(false);
        }

        await stream.FlushAsync().ConfigureAwait(false);
    }

    private async Task<(int Status, byte[] Body, string? ContentType)> RouteAsync(HttpRequest request)
    {
        var path = request.Path.Split('?')[0];
        if (!string.Equals(path, "/mcp", StringComparison.Ordinal))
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
                    catch (Exception ex)
                    {
                        toolResult = new McpToolResult($"{ex.GetType().Name}: {ex.Message}", IsError: true);
                    }

                    return Result(id, new JsonObject
                    {
                        ["content"] = new JsonArray(new JsonObject { ["type"] = "text", ["text"] = toolResult.Text }),
                        ["isError"] = toolResult.IsError
                    });

                default:
                    // ping, server/discover, resources/list ...: answer with an empty result.
                    return Result(id, new JsonObject());
            }
        }
        catch (Exception ex)
        {
            return Error(id, -32603, ex.Message);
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
