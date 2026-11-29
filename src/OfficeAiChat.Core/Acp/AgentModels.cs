using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Acp;

/// <summary>The agent process could not be started at all (e.g. agy without ACP); the add-in falls back to tags.</summary>
public sealed class AgentUnavailableException(string message, Exception? inner = null) : InvalidOperationException(message, inner);

/// <summary>An MCP server the agent should connect to for this session (the add-in's Office tools).</summary>
/// <param name="Server">The in-process server, when there is one: lets the runner see when agy has fetched the tools.</param>
public sealed record McpServerEndpoint(string Name, string Url, string BearerToken, OfficeAiChat.Core.Mcp.McpHttpServer? Server = null);

/// <summary>One user request handled as one agent turn.</summary>
public sealed record AgentTurnRequest(
    string Prompt,
    string Model,
    string? SessionId,
    string WorkspaceDirectory,
    string? LinkedDirectory,
    bool Sandbox,
    McpServerEndpoint? OfficeTools,
    int TimeoutSeconds = 600)
{
    public IReadOnlyList<OfficeImagePayload>? Images { get; init; }
    public string? WorkspaceFingerprint { get; init; }
}

public sealed record AgentUsage(long InputTokens, long OutputTokens, long CachedReadTokens, long ThoughtTokens, long TotalTokens);

public sealed record AgentTurnResult(
    string SessionId,
    string Text,
    string StopReason,
    AgentUsage? Usage,
    bool StartedNewSession);

public enum AgentEventKind
{
    /// <summary>Part of the agent's visible answer.</summary>
    TextDelta,

    /// <summary>The agent started a tool (Text = tool title as reported by agy).</summary>
    ToolStarted,

    /// <summary>Progress notice for the user (e.g. server busy); empty Text clears it.</summary>
    Status,

    /// <summary>The agy session id is known (new or loaded) — persist it right away.</summary>
    SessionReady
}

public sealed record AgentEvent(AgentEventKind Kind, string Text);

/// <summary>Runs user requests as agent turns on a long-lived agent process.</summary>
public interface IAgentRunner : IAsyncDisposable
{
    Task<AgentTurnResult> RunTurnAsync(AgentTurnRequest request, Action<AgentEvent>? onEvent, CancellationToken cancellationToken);
}
