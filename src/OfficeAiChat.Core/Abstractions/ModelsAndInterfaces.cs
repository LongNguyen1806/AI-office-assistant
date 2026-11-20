namespace OfficeAiChat.Core.Abstractions;

/// <summary>
/// Supported Microsoft Office host applications.
/// </summary>
public enum OfficeAppType
{
    Word,
    Excel,
    PowerPoint
}

/// <summary>
/// Represents an explicitly pinned selection from the active Office document.
/// </summary>
public sealed record PinnedSelection(
    string PinId,
    OfficeAppType AppType,
    string Text,
    string LocationLabel,
    int WordCount,
    string? FormatSummary = null,
    string? StructuredContent = null);

/// <summary>
/// Parsed response splitting chat explanation from an optional direct Office edit, COM script, or read-only query.
/// </summary>
public sealed record ParsedOfficeEdit(
    string ExplanationText,
    string? Action,
    string? EditContent,
    string? ScriptCode = null,
    string? QueryCode = null);

/// <summary>
/// Result of executing a dynamic Office COM script or read-only inspection query.
/// </summary>
public sealed record ScriptExecutionResult(
    bool Success,
    string? ErrorMessage = null,
    string? Output = null);

/// <summary>
/// Result of sending a message, including whether an edit was automatically applied to Office.
/// </summary>
public sealed record SendMessageResult(
    string FullResponse,
    string ExplanationText,
    bool AutoApplied,
    string? AppliedAction);

/// <summary>
/// Represents a single message in a document's chat history.
/// </summary>
public sealed record ChatMessage(
    string Role,
    string Content,
    DateTimeOffset Timestamp,
    string? PinnedSnippet = null);

/// <summary>
/// Represents a persisted chat session tied to a document path.
/// </summary>
public sealed class ChatSession
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string? AgyConversationId { get; set; }
    public string DocumentPath { get; set; } = string.Empty;
    public OfficeAppType AppType { get; set; } = OfficeAppType.Word;
    public string? LinkedFolderPath { get; set; }
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
    public DateTimeOffset LastUpdatedAt { get; set; } = DateTimeOffset.UtcNow;
    public List<ChatMessage> Messages { get; set; } = [];
}

/// <summary>
/// Summary info for displaying and managing stored sessions.
/// </summary>
public sealed record SessionSummary(
    string Id,
    string DocumentPath,
    OfficeAppType AppType,
    DateTimeOffset LastUpdatedAt,
    int MessageCount,
    long SizeBytes);

/// <summary>
/// Parsed event emitted by agy CLI stream-json output.
/// </summary>
public sealed record AgyStreamEvent(
    string? TextDelta,
    string? ConversationId,
    string? ErrorMessage,
    bool IsComplete,
    string? StatusMessage = null);

/// <summary>
/// Model option exposed by `agy models`.
/// </summary>
public sealed record AgyModelOption(string Id, string DisplayName);

/// <summary>
/// Request payload sent to the agy CLI client.
/// </summary>
public sealed record AgyRequest(
    string Prompt,
    string Model,
    string? ConversationId = null,
    string? LinkedFolderPath = null,
    int TimeoutSeconds = 300,
    string? Effort = null,
    bool Sandbox = false,
    IReadOnlyDictionary<string, string>? WorkspaceFiles = null,
    string? WorkspaceProfile = null);

/// <summary>
/// Abstraction for running agy CLI prompts asynchronously.
/// </summary>
public interface IAgyClient
{
    IAsyncEnumerable<AgyStreamEvent> StreamPromptAsync(
        AgyRequest request,
        CancellationToken cancellationToken = default);
}

/// <summary>
/// Abstraction over Office COM host operations (implemented per host on STA UI thread).
/// </summary>
public interface IOfficeAdapter
{
    OfficeAppType AppType { get; }

    /// <summary>Linked folder/file of the chat, readable by scripts through ReadLinkedFile/ListLinkedFiles.</summary>
    string? LinkedFolder { get; set; }
    string GetActiveDocumentPath();
    Task<string> GetDocumentContextAsync(string? activePinId = null);
    Task<PinnedSelection?> CaptureCurrentSelectionAsync();
    Task<bool> ReplacePinnedSelectionAsync(string pinId, string newText);
    Task<bool> InsertAfterPinnedOrCursorAsync(string? pinId, string newText);
    Task ReleasePinAsync(string pinId);
    Task<bool> ClearLastHighlightAsync();
    Task<bool> UndoLastActionAsync();
    Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null);
    Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null);
}

/// <summary>
/// Abstraction for persisting and pruning chat sessions on disk.
/// </summary>
public interface ISessionStore
{
    ChatSession GetOrCreateForDocument(string documentPath, OfficeAppType appType);
    ChatSession CreateNewSession(string documentPath, OfficeAppType appType);
    ChatSession? LoadSession(string sessionId);
    void SaveSession(ChatSession session);
    bool DeleteSession(string sessionId);
    int ClearAllSessions();
    int ApplyRetentionPolicy(int maxAgeDays, int maxSessionCount);
    IReadOnlyList<SessionSummary> ListSessions();
    long GetTotalStorageBytes();

    /// <summary>
    /// Records that agy has just created this conversation for the add-in. Only conversations recorded here are
    /// cleaned up without re-checking their content signature.
    /// </summary>
    void RecordCreatedAgyConversation(string agyConversationId) { }
}
