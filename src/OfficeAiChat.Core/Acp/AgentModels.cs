namespace OfficeAiChat.Core.Acp;

/// <summary>An MCP server the agent should connect to for this session (the add-in's Office tools).</summary>
public sealed record McpServerEndpoint(string Name, string Url, string BearerToken);

/// <summary>One user request handled as one agent turn.</summary>
public sealed record AgentTurnRequest(
    string Prompt,
    string Model,
    string? SessionId,
    string WorkspaceDirectory,
    string? LinkedDirectory,
    bool Sandbox,
    McpServerEndpoint? OfficeTools,
    int TimeoutSeconds = 600);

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
