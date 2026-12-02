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
/// Normalized image payload sent to multimodal models or returned from visual inspection tools.
/// </summary>
public sealed record OfficeImagePayload(
    string Id,
    string MimeType,
    string Base64Data,
    string Label,
    int Width = 0,
    int Height = 0,
    string? SourceKind = null);

/// <summary>
/// Lightweight metadata describing an image, chart, SmartArt, shape, page, or slide in the active document.
/// </summary>
public sealed record VisualItemDescriptor(
    string Id,
    string Kind,
    string Label,
    string Location,
    int WidthPx = 0,
    int HeightPx = 0,
    string? AltText = null);

/// <summary>
/// Lightweight image attachment summary persisted in chat history (without raw multi-MB base64 payloads).
/// </summary>
public sealed record ChatImageAttachmentSummary(
    string Label,
    string MimeType,
    string? ThumbnailDataUrl = null,
    int Width = 0,
    int Height = 0);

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
    string? StructuredContent = null,
    IReadOnlyList<OfficeImagePayload>? Images = null);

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
    string? Output = null)
{
    /// <summary>
    /// Mouse clicks / key presses the user made in the Office window while the script was writing; they were
    /// dropped instead of being replayed into the changed document afterwards.
    /// </summary>
    public int DiscardedUserInput { get; init; }
}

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
    string? PinnedSnippet = null,
    IReadOnlyList<ChatImageAttachmentSummary>? Images = null);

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

    /// <summary>The sandbox OUTPUT_DIR of this turn, readable by scripts through ReadSandboxFile/ReadSandboxTable.</summary>
    string? SandboxOutputFolder { get => null; set { } }

    /// <summary>
    /// A new chat session starts: data the AI created in the previous session counts as the document's original
    /// data again (changing it needs the user's approval).
    /// </summary>
    void ResetSessionOwnership() { }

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

    Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args) =>
        ExecuteOfficeScriptAsync(csharpCode, pinId);

    Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args) =>
        ExecuteOfficeQueryAsync(csharpCode, pinId);

    Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync() =>
        Task.FromResult<IReadOnlyList<VisualItemDescriptor>>([]);

    Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default) =>
        Task.FromResult<OfficeImagePayload?>(null);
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

    string ReadSessionNotes(string sessionId) => string.Empty;
    string WriteSessionNotes(string sessionId, string content, string? section = null) => content ?? string.Empty;

    /// <summary>Section write that can append instead of replace (see SessionManager).</summary>
    string WriteSessionNotes(string sessionId, string content, string? section, bool replaceSection) =>
        WriteSessionNotes(sessionId, content, section);
    bool HasSessionNotes(string sessionId) => !string.IsNullOrWhiteSpace(ReadSessionNotes(sessionId));
}
