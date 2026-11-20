using System.Collections.Concurrent;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace OfficeAiChat.Core.Acp;

/// <summary>Error returned by the agent for a JSON-RPC request.</summary>
public sealed class AcpException(int code, string message) : Exception(message)
{
    public int Code { get; } = code;
}

/// <summary>
/// JSON-RPC 2.0 over newline-delimited JSON (the Agent Client Protocol stdio transport).
/// One instance talks to one running agent process: requests and responses are matched by id,
/// notifications (e.g. session/update) are raised as events, and requests the agent sends to us
/// (e.g. session/request_permission) are answered through <see cref="RequestHandler"/>.
/// </summary>
public sealed class AcpConnection : IAsyncDisposable
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);
    private readonly Stream _toAgent;
    private readonly Stream _fromAgent;
    private readonly SemaphoreSlim _writeLock = new(1, 1);
    private readonly ConcurrentDictionary<long, TaskCompletionSource<JsonNode?>> _pending = new();
    private readonly CancellationTokenSource _cts = new();
    private readonly Task _readLoop;
    private long _nextId;
    private volatile bool _closed;

    public AcpConnection(Stream toAgent, Stream fromAgent)
    {
        _toAgent = toAgent;
        _fromAgent = fromAgent;
        _readLoop = Task.Run(ReadLoopAsync);
    }

    /// <summary>Raised for every notification from the agent (method, params).</summary>
    public event Action<string, JsonNode?>? Notification;

    /// <summary>Answers requests the agent sends to the client (method, params) → result.</summary>
    public Func<string, JsonNode?, Task<JsonNode?>>? RequestHandler { get; set; }

    /// <summary>Raised once when the agent closes its output (process exited).</summary>
    public event Action? Closed;

    public bool IsClosed => _closed;

    public async Task<JsonNode?> RequestAsync(string method, JsonNode? parameters, CancellationToken cancellationToken)
    {
        if (_closed)
        {
            throw new IOException("agy ACP đã dừng.");
        }

        var id = Interlocked.Increment(ref _nextId);
        var tcs = new TaskCompletionSource<JsonNode?>(TaskCreationOptions.RunContinuationsAsynchronously);
        _pending[id] = tcs;
        try
        {
            await WriteAsync(new JsonObject
            {
                ["jsonrpc"] = "2.0",
                ["id"] = id,
                ["method"] = method,
                ["params"] = parameters
            });

            using var reg = cancellationToken.Register(() => tcs.TrySetCanceled(cancellationToken));
            return await tcs.Task.ConfigureAwait(false);
        }
        finally
        {
            _pending.TryRemove(id, out _);
        }
    }

    public Task NotifyAsync(string method, JsonNode? parameters)
    {
        return WriteAsync(new JsonObject
        {
            ["jsonrpc"] = "2.0",
            ["method"] = method,
            ["params"] = parameters
        });
    }

    private async Task WriteAsync(JsonObject message)
    {
        var bytes = Utf8NoBom.GetBytes(message.ToJsonString() + "\n");
        await _writeLock.WaitAsync().ConfigureAwait(false);
        try
        {
            await _toAgent.WriteAsync(bytes).ConfigureAwait(false);
            await _toAgent.FlushAsync().ConfigureAwait(false);
        }
        finally
        {
            _writeLock.Release();
        }
    }

    private async Task ReadLoopAsync()
    {
        try
        {
            using var reader = new StreamReader(_fromAgent, Utf8NoBom);
            while (!_cts.IsCancellationRequested)
            {
                var line = await reader.ReadLineAsync(_cts.Token).ConfigureAwait(false);
                if (line is null)
                {
                    break;
                }

                if (string.IsNullOrWhiteSpace(line))
                {
                    continue;
                }

                JsonNode? node;
                try
                {
                    node = JsonNode.Parse(line);
                }
                catch (JsonException)
                {
                    continue; // not a protocol message (stray log line)
                }

                if (node is JsonObject obj)
                {
                    Dispatch(obj);
                }
            }
        }
        catch
        {
            // Stream closed or cancelled.
        }
        finally
        {
            _closed = true;
            foreach (var pending in _pending.Values)
            {
                pending.TrySetException(new IOException("agy ACP đã dừng giữa chừng."));
            }

            Closed?.Invoke();
        }
    }

    private void Dispatch(JsonObject message)
    {
        var method = message["method"]?.GetValue<string>();
        var idNode = message["id"];

        if (method is null)
        {
            if (idNode is not null && TryGetId(idNode, out var id) && _pending.TryGetValue(id, out var tcs))
            {
                if (message["error"] is JsonObject error)
                {
                    tcs.TrySetException(new AcpException(
                        error["code"]?.GetValue<int>() ?? -1,
                        error["message"]?.GetValue<string>() ?? "Lỗi không rõ từ agy."));
                }
                else
                {
                    tcs.TrySetResult(message["result"]?.DeepClone());
                }
            }

            return;
        }

        var parameters = message["params"]?.DeepClone();
        if (idNode is null)
        {
            try { Notification?.Invoke(method, parameters); } catch { }
            return;
        }

        var requestId = idNode.DeepClone();
        _ = Task.Run(async () =>
        {
            JsonObject response;
            try
            {
                var handler = RequestHandler ?? throw new AcpException(-32601, $"Method not found: {method}");
                var result = await handler(method, parameters).ConfigureAwait(false);
                response = new JsonObject { ["jsonrpc"] = "2.0", ["id"] = requestId, ["result"] = result ?? new JsonObject() };
            }
            catch (Exception ex)
            {
                var code = ex is AcpException acp ? acp.Code : -32603;
                response = new JsonObject
                {
                    ["jsonrpc"] = "2.0",
                    ["id"] = requestId,
                    ["error"] = new JsonObject { ["code"] = code, ["message"] = ex.Message }
                };
            }

            try { await WriteAsync(response).ConfigureAwait(false); } catch { }
        });
    }

    private static bool TryGetId(JsonNode node, out long id)
    {
        id = 0;
        try
        {
            id = node.GetValue<long>();
            return true;
        }
        catch
        {
            return long.TryParse(node.ToString(), out id);
        }
    }

    public async ValueTask DisposeAsync()
    {
        _cts.Cancel();
        try { _toAgent.Dispose(); } catch { }
        try { await _readLoop.ConfigureAwait(false); } catch { }
        _cts.Dispose();
    }
}
