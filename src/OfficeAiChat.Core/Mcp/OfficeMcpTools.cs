using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sandbox;
using OfficeAiChat.Core.Scripting;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Mcp;

/// <summary>What the agent changed in the document during one turn.</summary>
public sealed record OfficeTurnSummary(
    int EditCount,
    string? LastAction,
    bool PinReplaced,
    IReadOnlyList<string> ScriptOutputs,
    IReadOnlyList<string> ToolCalls,
    FileJournal? Files = null);

/// <summary>
/// The Office tools one chat pane offers to the agent: read the document, run read-only C# queries,
/// run C# scripts that change the document (through all the add-in's safety layers), replace/insert text,
/// inspect visual items (images, charts, SmartArt, pages, slides), and (when enabled) run/search/save reusable tools.
/// Tool calls are accepted only while a turn of this pane is running and are executed one at a time.
/// </summary>
public sealed partial class OfficeMcpTools
{
    public const string ServerName = "office";
    private const int MaxOutputChars = 24000;
    private const int MaxVisualInspectionsPerTurn = 8;
    private const int MaxTrackedExecutions = 64;

    [GeneratedRegex(@"^\s*</?du_lieu_tai_lieu\b[^>]*>\s*\r?\n?", RegexOptions.IgnoreCase | RegexOptions.Multiline)]
    private static partial Regex UntrustedWrapperLineRegex();

    private static readonly JsonSerializerOptions CompactJsonOptions = new()
    {
        WriteIndented = true
    };

    private readonly IOfficeAdapter _adapter;
    private readonly OfficeToolLibraryStore? _toolLibrary;
    private readonly ISessionStore? _sessionStore;
    private readonly Func<string?>? _activeSessionIdProvider;
    private readonly Action<string, string>? _onSessionNotesUpdated;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly object _stateLock = new();
    private bool _turnActive;
    private string? _pinId;
    private string? _turnMediaDirectory;
    private string? _turnWorkspaceRoot;
    private Action<ExecutionLogEntry>? _onLog;
    /// <summary>Long edge of images returned by office_inspect_visual unless detail="high" is asked for.</summary>
    public const int DefaultInspectLongEdgePx = 1024;

    private readonly Func<OfficeImagePayload, int, OfficeImagePayload?>? _imageResizer;
    private int _visualInspections;
    private string? _turnLinkedPath;
    private readonly ISandboxRunner? _sandbox;
    private readonly string _sandboxRoot = string.Empty;

    /// <summary>Whether sandboxed code may use the internet (pip install, downloads). Off unless the user enables it.</summary>
    public Func<bool>? SandboxNetworkProvider { get; set; }
    private FileJournal _turnFiles = new();

    /// <summary>Folder that the sandbox tools write their output into for this turn (set by the host, may be null).</summary>
    public Func<string?>? SandboxOutputDirectoryProvider { get; set; }

    /// <summary>How long a question to the user may stay open before it counts as "Từ chối".</summary>
    public static TimeSpan ContentApprovalTimeout { get; set; } = TimeSpan.FromMinutes(3);

    /// <summary>
    /// Runs a script; when it stopped on content that needs the user's decision (document already restored), asks the
    /// user and runs the same script again with a grant for exactly that content. Repeats for further findings.
    /// </summary>
    /// <summary>Name of the log entry telling the pane that clicks/keys made during an edit were dropped.</summary>
    public const string InputDiscardedLogName = "office_input_discarded";

    /// <summary>The chat's linked folder or file for this turn: the only place office_fs_* may touch.</summary>
    public void SetTurnLinkedPath(string? linkedPath)
    {
        lock (_stateLock)
        {
            _turnLinkedPath = linkedPath;
        }
    }
    private int _editCount;
    private string? _lastAction;
    private bool _pinReplaced;
    private readonly List<string> _scriptOutputs = [];
    private readonly List<string> _toolCalls = [];
    private readonly Dictionary<string, (string Kind, string Code)> _successfulExecutions = new(StringComparer.Ordinal);
    private readonly Queue<string> _executionOrder = new();

    public OfficeMcpTools(
        IOfficeAdapter adapter,
        OfficeToolLibraryStore? toolLibrary = null,
        ISessionStore? sessionStore = null,
        Func<string?>? activeSessionIdProvider = null,
        Action<string, string>? onSessionNotesUpdated = null,
        Func<OfficeImagePayload, int, OfficeImagePayload?>? imageResizer = null,
        ISandboxRunner? sandbox = null)
    {
        _adapter = adapter;
        _imageResizer = imageResizer;
        _sandbox = sandbox;
        if (sandbox is not null)
        {
            _sandboxRoot = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAiChat", "sandbox", Guid.NewGuid().ToString("N"));
            SandboxOutputDirectoryProvider ??= () => Path.Combine(_sandboxRoot, "out");

            // Scripts read what Python wrote (ReadSandboxTable...) from the same folder.
            adapter.SandboxOutputFolder = Path.Combine(_sandboxRoot, "out");
        }
        _toolLibrary = toolLibrary;
        _sessionStore = sessionStore;
        _activeSessionIdProvider = activeSessionIdProvider;
        _onSessionNotesUpdated = onSessionNotesUpdated;
        Tools = BuildTools();
    }

    public OfficeToolLibraryStore? ToolLibrary => _toolLibrary;

    public IReadOnlyList<McpTool> Tools { get; }

    public void BeginTurn(PinnedSelection? pin) => BeginTurn(pin, mediaDirectory: null, onLog: null);

    public void BeginTurn(PinnedSelection? pin, string? mediaDirectory) => BeginTurn(pin, mediaDirectory, onLog: null);

    public void BeginTurn(PinnedSelection? pin, string? mediaDirectory, Action<ExecutionLogEntry>? onLog)
    {
        lock (_stateLock)
        {
            _turnActive = true;
            _pinId = pin?.PinId;
            _turnMediaDirectory = mediaDirectory;
            _turnWorkspaceRoot = ResolveWorkspaceRoot(mediaDirectory);
            _onLog = onLog;
            _visualInspections = 0;
            _editCount = 0;
            _lastAction = null;
            _pinReplaced = false;
            _scriptOutputs.Clear();
            _toolCalls.Clear();
            _turnFiles = new FileJournal();
        }

        ResetSandboxFolder();
    }

    /// <summary>Each turn starts with an empty sandbox work folder (files from older turns never leak in).</summary>
    private void ResetSandboxFolder()
    {
        if (_sandbox is null)
        {
            return;
        }

        foreach (var sub in new[] { "out", "job" })
        {
            try
            {
                var dir = Path.Combine(_sandboxRoot, sub);
                if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true);
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }

    public OfficeTurnSummary EndTurn()
    {
        lock (_stateLock)
        {
            _turnActive = false;
            _onLog = null;
            return new OfficeTurnSummary(_editCount, _lastAction, _pinReplaced, _scriptOutputs.ToList(), _toolCalls.ToList(), _turnFiles);
        }
    }

    /// <summary>
    /// Wraps Python code so it sees ARGS (a dict of the run's args). The code is compiled as "script.py" and
    /// registered with linecache, so tracebacks show the agent's own line numbers and source lines, whatever its
    /// first line is (def, if, from __future__...).
    /// </summary>
        internal static string WithPythonArgs(string code, IReadOnlyDictionary<string, object?>? scriptArgs)
    {
        static string B64(string s) => Convert.ToBase64String(Encoding.UTF8.GetBytes(s));
        var json = JsonSerializer.Serialize(scriptArgs ?? new Dictionary<string, object?>());
        var source = code.Replace("\r\n", "\n");
        return
            "import base64 as __b64, json as __json, linecache as __lc, os as __os\n" +
            // The sandbox passes these as environment variables; as Python names too, the way agents write them.
            "LINKED_DIR = __os.environ.get(\"LINKED_DIR\", \"\")\n" +
            "LINKED_PATHS = __os.environ.get(\"LINKED_PATHS\", \"\")\n" +
            "OUTPUT_DIR = __os.environ.get(\"OUTPUT_DIR\", __os.getcwd())\n" +
            $"ARGS = __json.loads(__b64.b64decode(\"{B64(json)}\").decode(\"utf-8\"))\n" +
            $"__src = __b64.b64decode(\"{B64(source)}\").decode(\"utf-8\")\n" +
            "__lc.cache[\"script.py\"] = (len(__src), None, __src.splitlines(True), \"script.py\")\n" +
            "del __b64, __json, __lc, __os\n" +
            "exec(compile(__src, \"script.py\", \"exec\"))\n";
    }

    private async Task<McpToolResult> RunAsync(
        Func<Task<McpToolResult>> action,
        string? callLabel = null,
        string? toolName = null,
        string? runningSummary = null,
        string? inputDetail = null,
        Func<McpToolResult, string?>? outputSummarizer = null)
    {
        lock (_stateLock)
        {
            if (!_turnActive)
            {
                return new McpToolResult("Không có yêu cầu nào của người dùng đang chạy trong khung chat này.", IsError: true);
            }

            if (callLabel is not null)
            {
                _toolCalls.Add(callLabel);
            }
        }

        var effectiveToolName = string.IsNullOrWhiteSpace(toolName) ? ExtractToolName(callLabel) : toolName;
        var stepId = ExecutionLogSanitizer.NextStepId("mcp");
        var cleanInput = ExecutionLogSanitizer.SanitizeDetail(inputDetail, ExecutionLogSanitizer.MaxInputChars);
        var startSummary = string.IsNullOrWhiteSpace(runningSummary) ? effectiveToolName : runningSummary;

        EmitLog(new ExecutionLogEntry(
            stepId,
            ExecutionLogSanitizer.NowUtc(),
            ExecutionLogLevel.Running,
            ExecutionLogCategory.Mcp,
            effectiveToolName,
            startSummary,
            DurationMs: null,
            InputDetail: cleanInput));

        var sw = Stopwatch.StartNew();
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            var result = await action().ConfigureAwait(false);
            sw.Stop();
            var rawOutput = outputSummarizer is not null ? outputSummarizer(result) : result.Text;
            var strippedOutput = StripUntrustedWrapper(rawOutput);
            var cleanOutput = ExecutionLogSanitizer.SanitizeDetail(strippedOutput, ExecutionLogSanitizer.MaxOutputChars);
            EmitLog(new ExecutionLogEntry(
                stepId,
                ExecutionLogSanitizer.NowUtc(),
                result.IsError ? ExecutionLogLevel.Error : ExecutionLogLevel.Success,
                ExecutionLogCategory.Mcp,
                effectiveToolName,
                BuildCompletedSummary(startSummary, result.IsError),
                DurationMs: sw.ElapsedMilliseconds,
                // A failed script is logged in full: the error names its line, which must be in the log to be found.
                InputDetail: result.IsError ? FullInputForFailure(inputDetail, cleanInput) : cleanInput,
                OutputDetail: cleanOutput));
            return result;
        }
        catch (Exception ex)
        {
            sw.Stop();
            EmitLog(new ExecutionLogEntry(
                stepId,
                ExecutionLogSanitizer.NowUtc(),
                ExecutionLogLevel.Error,
                ExecutionLogCategory.Mcp,
                effectiveToolName,
                $"Lỗi ngoại lệ: {startSummary}",
                DurationMs: sw.ElapsedMilliseconds,
                InputDetail: FullInputForFailure(inputDetail, cleanInput),
                OutputDetail: ExecutionLogSanitizer.SanitizeDetail($"{ex.GetType().Name}: {ex.Message}", ExecutionLogSanitizer.MaxOutputChars)));
            throw;
        }
        finally
        {
            _gate.Release();
        }
    }

    private static string? FullInputForFailure(string? inputDetail, string? cleanInput) =>
        ExecutionLogSanitizer.SanitizeDetail(inputDetail, ExecutionLogSanitizer.MaxFailedInputChars) ?? cleanInput;

    private void EmitLog(ExecutionLogEntry entry)
    {
        Action<ExecutionLogEntry>? callback;
        lock (_stateLock)
        {
            callback = _onLog;
        }

        try
        {
            callback?.Invoke(entry);
        }
        catch
        {
            // Never let UI logging failures abort an Office tool call.
        }
    }

    private static string ExtractToolName(string? callLabel)
    {
        if (string.IsNullOrWhiteSpace(callLabel))
        {
            return "office_tool";
        }

        var colon = callLabel.IndexOf(':');
        return (colon > 0 ? callLabel[..colon] : callLabel).Trim();
    }

    private static string BuildCompletedSummary(string startSummary, bool isError)
    {
        return isError ? $"Lỗi: {startSummary}" : startSummary;
    }

    private static string? StripUntrustedWrapper(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return raw;
        }

        return UntrustedWrapperLineRegex().Replace(raw, string.Empty).Trim();
    }

    private string? CurrentPinId()
    {
        lock (_stateLock)
        {
            return _pinReplaced ? null : _pinId;
        }
    }

    private void RecordEdit(string action, string? output, bool pinReplaced = false)
    {
        lock (_stateLock)
        {
            _editCount++;
            _lastAction = action;
            _pinReplaced |= pinReplaced;
            if (!string.IsNullOrWhiteSpace(output))
            {
                _scriptOutputs.Add(output.Trim());
            }
        }
    }

    private static string Arg(JsonObject args, string name)
    {
        var value = args[name];
        return value is JsonValue v && v.TryGetValue<string>(out var s) ? s : value?.ToString() ?? string.Empty;
    }

    private static string Limit(string? text)
    {
        text ??= string.Empty;
        return text.Length > MaxOutputChars ? text[..MaxOutputChars] + "\n… (đã cắt bớt)" : text;
    }

    private static string? ResolveWorkspaceRoot(string? mediaDirectory)
    {
        if (string.IsNullOrWhiteSpace(mediaDirectory))
        {
            return null;
        }

        try
        {
            var full = Path.GetFullPath(mediaDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            var parent = Path.GetDirectoryName(full);
            if (parent is not null && string.Equals(Path.GetFileName(parent), ".media", StringComparison.OrdinalIgnoreCase))
            {
                return Path.GetDirectoryName(parent) ?? parent;
            }

            return parent ?? full;
        }
        catch
        {
            return null;
        }
    }

    private static string? TrySaveTurnMediaFile(string? mediaDir, string? workspaceRoot, int seq, OfficeImagePayload image)
    {
        if (string.IsNullOrWhiteSpace(mediaDir))
        {
            return null;
        }

        try
        {
            var bytes = Convert.FromBase64String(image.Base64Data);
            Directory.CreateDirectory(mediaDir);
            var ext = MimeExtension(image.MimeType);
            var safeStem = SanitizeFileStem(image.Id);
            var fileName = $"inspect_{seq}_{safeStem}{ext}";
            var fullPath = Path.Combine(mediaDir, fileName);
            File.WriteAllBytes(fullPath, bytes);
            return workspaceRoot is not null
                ? Path.GetRelativePath(workspaceRoot, fullPath).Replace('\\', '/')
                : fullPath;
        }
        catch
        {
            return null;
        }
    }

    private static string MimeExtension(string? mimeType) => (mimeType ?? string.Empty).ToLowerInvariant() switch
    {
        "image/jpeg" or "image/jpg" => ".jpg",
        "image/webp" => ".webp",
        "image/gif" => ".gif",
        "image/bmp" => ".bmp",
        _ => ".png"
    };

    private static string SanitizeFileStem(string? id)
    {
        var raw = id ?? "visual";
        var chars = raw.Select(c => char.IsLetterOrDigit(c) || c == '_' || c == '-' ? c : '_').ToArray();
        var stem = new string(chars).Trim('_');
        if (stem.Length > 40)
        {
            stem = stem[..40];
        }

        return stem.Length == 0 ? "visual" : stem;
    }
}
