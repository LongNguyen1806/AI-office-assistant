using System.Diagnostics;
using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Chat;

/// <summary>
/// Coordinates explicit pinning, document context capture, streaming agy CLI calls,
/// direct native edits & Roslyn COM scripting with self-healing retries, and session persistence.
/// </summary>
public sealed partial class ChatController
{
    private const int MaxScriptSelfHealRetries = 2;
    private const int MaxQueryRounds = 6;
    private const int MaxShownScriptOutput = 1500;
    private const int MaxTurnImages = 6;
    private static readonly TimeSpan MediaRetentionAge = TimeSpan.FromHours(24);

    private readonly IAgyClient _agyClient;
    private readonly IOfficeAdapter _officeAdapter;
    private readonly ISessionStore _sessionStore;
    private readonly AppSettings _settings;
    private readonly Dictionary<string, SendMessageResult> _committedOperations = new(StringComparer.Ordinal);
    private readonly Queue<string> _committedOperationOrder = new();
    private readonly HashSet<string> _inFlightOperations = new(StringComparer.Ordinal);
    private readonly object _cacheGate = new();
    private readonly SemaphoreSlim _turnGate = new(1, 1);
    private Action<string>? _turnStatus; // status callback of the running turn (only set while holding _turnGate)
    private IAgentRunner? _agent;
    private OfficeMcpTools? _agentTools;
    private Func<McpServerEndpoint>? _agentEndpoint;
    private readonly OfficeSkillLibraryStore? _skillLibrary;
    private bool _agentUnavailable;
    private int _lastTurnUndoSteps = 1;
    private OfficeAiChat.Core.Scripting.FileJournal? _lastTurnFiles;
    private string? _lastTurnLinkedPath;
    private string? _lastInjectedCatalogSessionId;
    private string? _lastInjectedToolCatalogHash;
    private string? _lastInjectedNotesKey;

    // A turn that read outside sources without recording them in the notes: the next turn is reminded,
    // and history compaction waits one turn so the findings are written down before the conversation is dropped.
    private string? _pendingNotesReminderSessionId;
    private string? _pendingNotesReminder;
    private bool _compactionDeferred;
    private const int MaxCommittedOperationsCache = 50;

    public ChatSession ActiveSession
    {
        get => _activeSession;
        private set
        {
            // Another chat session: what the AI created in the previous one is the document's original data again
            // (changing it needs the user's approval).
            if (_activeSession is not null && !string.Equals(_activeSession.Id, value.Id, StringComparison.Ordinal))
            {
                _officeAdapter.ResetSessionOwnership();
            }

            _activeSession = value;
        }
    }

    private ChatSession _activeSession = null!;
    public PinnedSelection? CurrentPin { get; private set; }
    public bool UseLinkedFolder { get; set; } = true;

    public ChatController(
        IAgyClient agyClient,
        IOfficeAdapter officeAdapter,
        ISessionStore sessionStore,
        AppSettings? settings = null,
        OfficeSkillLibraryStore? skillLibrary = null)
    {
        _agyClient = agyClient;
        _officeAdapter = officeAdapter;
        _sessionStore = sessionStore;
        _settings = settings ?? new AppSettings();
        _skillLibrary = skillLibrary;

        var docPath = _officeAdapter.GetActiveDocumentPath();
        ActiveSession = _sessionStore.GetOrCreateForDocument(docPath, _officeAdapter.AppType);
    }

    public string GetActiveSessionNotes() => _sessionStore.ReadSessionNotes(ActiveSession.Id);
    public bool HasActiveSessionNotes() => _sessionStore.HasSessionNotes(ActiveSession.Id);
    public string SaveActiveSessionNotes(string content, string? section = "full") =>
        _sessionStore.WriteSessionNotes(ActiveSession.Id, content, section);

    /// <summary>
    /// Switches to "one request = one agent turn": the long-lived agent edits the document itself through
    /// <paramref name="tools"/>, which the pane serves over MCP at <paramref name="endpoint"/>.
    /// </summary>
    public void UseAgent(IAgentRunner runner, OfficeMcpTools tools, Func<McpServerEndpoint> endpoint)
    {
        _agent = runner;
        _agentTools = tools;
        _agentEndpoint = endpoint;
        _agentUnavailable = false;
    }

    /// <summary>Same as <see cref="UseAgent(IAgentRunner, OfficeMcpTools, Func{McpServerEndpoint})"/> for a running tool server.</summary>
    public void UseAgent(IAgentRunner runner, OfficeMcpTools tools, McpHttpServer server) =>
        UseAgent(runner, tools, () => new McpServerEndpoint(server.ServerName, server.Url, server.Token, server));

    /// <summary>The last agent turn (answer, token usage), for diagnostics and measurements.</summary>
    public AgentTurnResult? LastAgentTurn { get; private set; }

    /// <summary>Office tool calls of the last agent turn (name + code), for diagnostics.</summary>
    public IReadOnlyList<string> LastAgentToolCalls { get; private set; } = [];

    /// <summary>True when requests currently run as agent turns with Office tools.</summary>
    public bool AgentModeActive => _agent is not null && _settings.UseAgentTools && !_agentUnavailable;

    /// <summary>
    /// Explicitly captures and pins the current Office selection. Never called implicitly on cursor move.
    /// </summary>
    public async Task<PinnedSelection?> PinCurrentSelectionAsync()
    {
        var captured = await _officeAdapter.CaptureCurrentSelectionAsync();
        if (captured is null || (string.IsNullOrWhiteSpace(captured.Text) && captured.Images is not { Count: > 0 }))
        {
            return null;
        }

        if (CurrentPin is not null)
        {
            await _officeAdapter.ReleasePinAsync(CurrentPin.PinId);
        }

        CurrentPin = captured;
        return CurrentPin;
    }

    public async Task UnpinAsync()
    {
        var pin = CurrentPin;
        if (pin is null)
        {
            return;
        }

        CurrentPin = null;
        await _officeAdapter.ReleasePinAsync(pin.PinId);
    }

    /// <summary>Replaces every linked folder/file with <paramref name="folderPath"/> (null unlinks everything).</summary>
    public void SetLinkedFolder(string? folderPath)
    {
        ActiveSession.LinkedFolderPath = folderPath;
        _sessionStore.SaveSession(ActiveSession);
    }

    /// <summary>Adds folders/files to the chat's linked set (one already linked is kept once).</summary>
    public void AddLinkedPaths(IEnumerable<string> paths)
    {
        var value = ActiveSession.LinkedFolderPath;
        foreach (var p in paths)
        {
            value = OfficeAiChat.Core.Scripting.LinkedPaths.Add(value, p);
        }

        SetLinkedFolder(value);
    }

    /// <summary>Stops using one linked folder/file (nothing on disk is touched).</summary>
    public void RemoveLinkedPath(string path) =>
        SetLinkedFolder(OfficeAiChat.Core.Scripting.LinkedPaths.Remove(ActiveSession.LinkedFolderPath, path));

    public async Task<string> SendMessageAsync(
        string userInstruction,
        string? model = null,
        Action<string>? onTextDelta = null,
        CancellationToken cancellationToken = default,
        string? effort = null)
    {
        var result = await SendMessageWithAutoEditAsync(
            userInstruction,
            model,
            onTextDelta,
            cancellationToken,
            effort);
        return result.FullResponse;
    }

    /// <summary>
    /// A blank document's session is keyed "unsaved://..."; once the user saves the file, re-key the session
    /// to the real path so reopening that file later restores this chat.
    /// </summary>
    private void RefreshDocumentPathIfSaved(ChatSession session)
    {
        if (!session.DocumentPath.StartsWith("unsaved://", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        try
        {
            var current = _officeAdapter.GetActiveDocumentPath();
            if (!string.IsNullOrWhiteSpace(current) &&
                !current.StartsWith("unsaved://", StringComparison.OrdinalIgnoreCase))
            {
                session.DocumentPath = current;
            }
        }
        catch
        {
            // Keep the unsaved key if the host cannot report a path right now.
        }
    }

    /// <summary>
    /// Replaces the pinned selection in the Office host and automatically unpins on success.
    /// </summary>
    public async Task<bool> ApplyReplacePinnedAsync(string proposedText)
    {
        if (CurrentPin is null)
        {
            return false;
        }

        var ok = await _officeAdapter.ReplacePinnedSelectionAsync(CurrentPin.PinId, proposedText);
        if (ok)
        {
            await UnpinAsync();
        }

        return ok;
    }

    public Task<bool> ApplyInsertAfterAsync(string proposedText)
    {
        return _officeAdapter.InsertAfterPinnedOrCursorAsync(CurrentPin?.PinId, proposedText);
    }

    public Task<bool> ClearLastHighlightAsync() => _officeAdapter.ClearLastHighlightAsync();

    /// <summary>Undoes everything the last request changed (an agent turn may have edited the document several times).</summary>
    public async Task<bool> UndoLastEditAsync()
    {
        var steps = Math.Max(1, _lastTurnUndoSteps);
        _lastTurnUndoSteps = 1;
        var files = _lastTurnFiles;
        _lastTurnFiles = null;
        var allUndone = true;
        if (files is null || files.Count == 0 || _lastTurnOfficeEdits > 0)
        {
            for (var i = 0; i < steps; i++)
            {
                allUndone &= await _officeAdapter.UndoLastActionAsync();
            }
        }

        // Files the agent wrote, moved or deleted in that turn come back from the linked folder's trash.
        if (files is { Count: > 0 })
        {
            var expected = files.Count;
            allUndone &= files.Revert(_lastTurnLinkedPath) == expected;
        }

        _lastTurnOfficeEdits = 0;
        return allUndone;
    }

    private int _lastTurnOfficeEdits;

    public void StartNewSession()
    {
        var docPath = _officeAdapter.GetActiveDocumentPath();
        ActiveSession = _sessionStore.CreateNewSession(docPath, _officeAdapter.AppType);
    }

    public bool SwitchToSession(string sessionId)
    {
        var loaded = _sessionStore.LoadSession(sessionId);
        if (loaded is null)
        {
            return false;
        }

        ActiveSession = loaded;
        return true;
    }

    public bool DeleteCurrentSession()
    {
        var deleted = _sessionStore.DeleteSession(ActiveSession.Id);
        StartNewSession();
        return deleted;
    }
}
