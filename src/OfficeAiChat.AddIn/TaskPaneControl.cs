using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using OfficeAiChat.Adapters;
using OfficeAiChat.AddIn.Com;
using OfficeAiChat.AddIn.Services;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.UI;

namespace OfficeAiChat.AddIn;

/// <summary>
/// COM-visible WinForms UserControl hosted inside Office CustomTaskPane, wrapping WebView2 UI.
/// </summary>
[ComVisible(true)]
[Guid("45F9E94E-062B-4167-9936-9D6CE8476D14")]
[ProgId("OfficeAiChat.TaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(ITaskPaneControlCom))]
public sealed class TaskPaneControl : UserControl, ITaskPaneControlCom
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter() }
    };

    public static TaskPaneControl? LatestInstance { get; private set; }

    private static readonly object SettingsGate = new();
    private static AppSettings? _sharedSettings;

    /// <summary>One settings instance per Office process, shared by every pane, so panes never overwrite each other.</summary>
    private static AppSettings SharedSettings
    {
        get
        {
            lock (SettingsGate)
            {
                return _sharedSettings ??= AppSettings.Load();
            }
        }
    }

    /// <summary>Raised when the pane is shown or hidden (incl. the pane's own × button) so the ribbon toggle can refresh.</summary>
    public event EventHandler? PaneVisibilityChanged;

    private readonly WebView2 _webView;
    private readonly AppSettings _settings;
    private readonly SessionManager _sessionManager;
    private readonly SemaphoreSlim _promptRunLock = new(1, 1);
    private AgyCliClient? _agyClient;
    private ChatController? _controller;
    private OfficeAiChat.Core.Acp.AgyAcpRunner? _agentRunner;
    private OfficeAiChat.Core.Mcp.McpHttpServer? _toolServer;
    private CancellationTokenSource? _activePromptCts;
    private long _activePromptSeq;
    private bool _webViewReady;
    private bool _webViewInitializing;
    private string _hostAppName = "Word";

    public TaskPaneControl()
    {
        LatestInstance = this;
        _settings = SharedSettings;
        _sessionManager = new SessionManager(maxMessagesPerSession: _settings.MaxStoredMessagesPerSession);
        _sessionManager.ApplyRetentionPolicy(_settings.RetentionMaxDays, _settings.RetentionMaxSessions);

        _webView = new WebView2 { Dock = DockStyle.Fill };
        Controls.Add(_webView);
        Load += OnControlLoad;
        VisibleChanged += OnControlLoad;
        VisibleChanged += (_, _) => PaneVisibilityChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <param name="hostWindow">The Office document window this pane is docked in; the chat works only on its document.</param>
    public void InitializeHost(object officeApplication, object? hostWindow = null)
    {
        var adapter = OfficeAdapterFactory.Create(officeApplication, this, hostWindow);
        _hostAppName = adapter.AppType.ToString();
        _agyClient = new AgyCliClient(() => _settings.AgyExecutablePath);
        _controller = new ChatController(_agyClient, adapter, _sessionManager, _settings);

        // One request = one agent turn: a long-lived `agy acp` for this pane, editing this pane's document
        // through Office tools served on a private loopback MCP endpoint.
        try
        {
            var tools = new OfficeAiChat.Core.Mcp.OfficeMcpTools(adapter);
            _toolServer = new OfficeAiChat.Core.Mcp.McpHttpServer(OfficeAiChat.Core.Mcp.OfficeMcpTools.ServerName, tools.Tools);
            _toolServer.Start();
            _agentRunner = new OfficeAiChat.Core.Acp.AgyAcpRunner(() => _settings.AgyExecutablePath);
            var server = _toolServer;
            _controller.UseAgent(_agentRunner, tools, () => new OfficeAiChat.Core.Acp.McpServerEndpoint(server.ServerName, server.Url, server.Token));
        }
        catch (Exception ex)
        {
            // Keep the pane usable with the tag flow if the local tool server cannot start.
            DiagnosticsLogger.LogError("Agent tools unavailable", ex);
        }

        if (_webViewReady)
        {
            SendInitState();
        }
    }

    public async Task PinSelectionFromHostAsync()
    {
        if (_controller is null)
        {
            return;
        }

        var pin = await _controller.PinCurrentSelectionAsync();
        if (pin is null)
        {
            SendToUi(new UiAlertMessage("alert", "Bạn chưa tô đen nội dung nào trong tài liệu."));
            return;
        }

        SendToUi(new UiPinUpdatedMessage("pinUpdated", pin));
        if (_webViewReady && !_webView.IsDisposed)
        {
            _webView.Focus();
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            // Only cancel: a prompt may still be in flight (awaiting agy) and will release the lock and
            // observe the token when it unwinds. Disposing them here caused ObjectDisposedException when a
            // document window was closed mid-answer. SemaphoreSlim/CTS hold no unmanaged handle here.
            CancelActivePrompt();
            var runner = _agentRunner;
            var server = _toolServer;
            _agentRunner = null;
            _toolServer = null;
            _ = Task.Run(async () =>
            {
                // Stop this pane's agy process and tool server (never leave agy running after the window closes).
                try { if (runner is not null) await runner.DisposeAsync(); } catch { }
                try { if (server is not null) await server.DisposeAsync(); } catch { }
            });
            if (ReferenceEquals(LatestInstance, this))
            {
                LatestInstance = null;
            }
        }

        base.Dispose(disposing);
    }

    private async void OnControlLoad(object? sender, EventArgs e)
    {
        if (_webViewReady || _webViewInitializing || !Visible || IsDisposed)
        {
            return;
        }

        _webViewInitializing = true;
        try
        {
            var userDataDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAiChat",
                "webview2");
            Directory.CreateDirectory(userDataDir);

            var env = await CoreWebView2Environment.CreateAsync(null, userDataDir);
            if (IsDisposed)
            {
                return;
            }

            await _webView.EnsureCoreWebView2Async(env);
            if (IsDisposed)
            {
                return;
            }

            _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
            _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
            _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
            _webView.NavigateToString(UiAssets.LoadIndexHtml());
            _webViewReady = true;
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("WebView2 init failed", ex);
            ShowWebViewErrorFallback(ex.Message);
        }
        finally
        {
            _webViewInitializing = false;
        }
    }

    private void ShowWebViewErrorFallback(string errorMessage)
    {
        if (IsDisposed)
        {
            return;
        }

        _webView.Visible = false;
        var fallback = new Label
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(16),
            ForeColor = Color.DarkRed,
            BackColor = Color.White,
            Text = "Không thể khởi tạo giao diện WebView2.\n" +
                   "Vui lòng cài đặt Microsoft Edge WebView2 Runtime và mở lại Office.\n\n" +
                   $"Chi tiết: {errorMessage}"
        };
        Controls.Add(fallback);
        fallback.BringToFront();
    }

    private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        try
        {
            using var doc = JsonDocument.Parse(e.WebMessageAsJson);
            var root = doc.RootElement;
            var msgType = root.TryGetProperty("type", out var t) ? t.GetString() : null;
            if (string.IsNullOrEmpty(msgType))
            {
                return;
            }

            await DispatchUiMessageAsync(msgType, root);
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("DispatchUiMessage error", ex);
            SendToUi(new UiAlertMessage("alert", $"Lỗi xử lý: {ex.Message}"));
        }
    }

    private async Task DispatchUiMessageAsync(string msgType, JsonElement root)
    {
        switch (msgType)
        {
            case "ready":
                SendInitState();
                break;

            case "pinSelection":
                await PinSelectionFromHostAsync();
                break;

            case "unpinSelection":
                if (_controller is not null)
                {
                    await _controller.UnpinAsync();
                    SendToUi(new UiPinUpdatedMessage("pinUpdated", null));
                }
                break;

            case "pickFolder":
                HandlePickFolder();
                break;

            case "pickFile":
                HandlePickFile();
                break;

            case "toggleFolderContext":
                if (_controller is not null && root.TryGetProperty("enabled", out var en))
                {
                    _controller.UseLinkedFolder = en.GetBoolean();
                }
                break;

            case "sendPrompt":
                await HandleSendPromptAsync(root);
                break;

            case "cancelPrompt":
                CancelActivePrompt();
                break;

            case "clearHighlight":
                if (_controller is not null)
                {
                    await _controller.ClearLastHighlightAsync();
                }
                break;

            case "undoLastEdit":
                if (_controller is not null && !await _controller.UndoLastEditAsync())
                {
                    SendToUi(new UiAlertMessage("alert", "Không thể hoàn tác thao tác vừa rồi."));
                }
                break;

            case "newSession":
                if (_controller is not null)
                {
                    CancelActivePrompt();
                    await _controller.UnpinAsync();
                    _controller.StartNewSession();
                    SendSessionLoaded();
                }
                break;

            case "deleteCurrentSession":
                if (_controller is not null)
                {
                    CancelActivePrompt();
                    await _controller.UnpinAsync();
                    _controller.DeleteCurrentSession();
                    SendSessionLoaded();
                }
                break;

            case "listSessions":
                SendSessionsList();
                break;

            case "switchSession":
                await HandleSwitchSessionAsync(root);
                break;

            case "deleteSession":
                await HandleDeleteSessionAsync(root);
                break;

            case "clearAllSessions":
                CancelActivePrompt();
                if (_controller is not null)
                {
                    await _controller.UnpinAsync();
                }
                _sessionManager.ClearAllSessions();
                _controller?.StartNewSession();
                SendSessionLoaded();
                SendSessionsList();
                break;

            case "saveSettings":
                HandleSaveSettings(root);
                break;

            case "selectionChanged":
                HandleSelectionChanged(root);
                break;
        }
    }

    private void CancelActivePrompt()
    {
        Interlocked.Increment(ref _activePromptSeq);
        try
        {
            _activePromptCts?.Cancel();
        }
        catch (ObjectDisposedException)
        {
            // Already disposed.
        }
    }

    private async Task HandleSwitchSessionAsync(JsonElement root)
    {
        if (_controller is null || !root.TryGetProperty("sessionId", out var sidProp))
        {
            return;
        }

        var sid = sidProp.GetString();
        if (string.IsNullOrEmpty(sid))
        {
            return;
        }

        CancelActivePrompt();
        await _controller.UnpinAsync();
        if (_controller.SwitchToSession(sid))
        {
            SendSessionLoaded();
        }
    }

    private async Task HandleDeleteSessionAsync(JsonElement root)
    {
        if (!root.TryGetProperty("sessionId", out var delProp))
        {
            return;
        }

        var delId = delProp.GetString();
        if (string.IsNullOrEmpty(delId))
        {
            return;
        }

        var isDeletingActive = _controller?.ActiveSession.Id == delId;
        if (isDeletingActive)
        {
            CancelActivePrompt();
            if (_controller is not null)
            {
                await _controller.UnpinAsync();
            }
        }

        _sessionManager.DeleteSession(delId);
        if (isDeletingActive && _controller is not null)
        {
            _controller.StartNewSession();
            SendSessionLoaded();
        }

        SendSessionsList();
    }

    private void HandlePickFolder()
    {
        if (_controller is null)
        {
            return;
        }

        using var dlg = new FolderBrowserDialog
        {
            Description = "Chọn thư mục chứa tài liệu tham khảo cho AI",
            UseDescriptionForTitle = true
        };

        if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(dlg.SelectedPath))
        {
            _controller.SetLinkedFolder(dlg.SelectedPath);
            SendToUi(new UiFolderUpdatedMessage(
                "folderUpdated",
                dlg.SelectedPath,
                FolderScanner.ScanSupportedFiles(dlg.SelectedPath)));
        }
    }

    private void HandlePickFile()
    {
        if (_controller is null)
        {
            return;
        }

        using var dlg = new OpenFileDialog
        {
            Title = "Chọn file tài liệu liên kết cho AI",
            Filter = "Tài liệu hỗ trợ|*.docx;*.doc;*.xlsx;*.xls;*.pptx;*.ppt;*.pdf;*.txt;*.md;*.csv|Tất cả file (*.*)|*.*",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(dlg.FileName))
        {
            _controller.SetLinkedFolder(dlg.FileName);
            SendToUi(new UiFolderUpdatedMessage(
                "folderUpdated",
                dlg.FileName,
                FolderScanner.ScanSupportedFiles(dlg.FileName)));
        }
    }

    private async Task HandleSendPromptAsync(JsonElement root)
    {
        if (_controller is null)
        {
            SendToUi(new UiStreamErrorMessage("streamError", "Add-in chưa kết nối với tài liệu Office."));
            return;
        }

        var prompt = root.TryGetProperty("prompt", out var p) ? p.GetString() : string.Empty;
        var model = root.TryGetProperty("model", out var m) ? m.GetString() : _settings.DefaultModel;

        var seq = Interlocked.Increment(ref _activePromptSeq);
        try
        {
            _activePromptCts?.Cancel();
        }
        catch (ObjectDisposedException) { }

        await _promptRunLock.WaitAsync();
        try
        {
            if (seq != Interlocked.Read(ref _activePromptSeq) || IsDisposed)
            {
                return;
            }

            _activePromptCts?.Dispose();
            var cts = new CancellationTokenSource();
            _activePromptCts = cts;

            await using var batcher = new StreamChunkBatcher(chunk =>
            {
                if (seq == Interlocked.Read(ref _activePromptSeq))
                {
                    SendToUi(new UiStreamChunkMessage("streamChunk", chunk));
                }
            });

            try
            {
                var result = await _controller.SendMessageWithAutoEditAsync(
                    prompt ?? string.Empty,
                    model,
                    batcher.Add,
                    cts.Token,
                    effort: null,
                    onStatus: status =>
                    {
                        if (seq == Interlocked.Read(ref _activePromptSeq))
                        {
                            SendToUi(new UiStreamStatusMessage("streamStatus", status));
                        }
                    });

                batcher.Flush();
                if (seq != Interlocked.Read(ref _activePromptSeq))
                {
                    return;
                }

                if (result.AutoApplied)
                {
                    SendToUi(new UiPinUpdatedMessage("pinUpdated", _controller.CurrentPin));
                }

                SendToUi(new UiStreamCompleteMessage(
                    "streamComplete",
                    result.FullResponse,
                    result.ExplanationText,
                    result.AutoApplied,
                    result.AppliedAction));
            }
            catch (OperationCanceledException) when (cts.IsCancellationRequested)
            {
                batcher.Flush();
                if (seq == Interlocked.Read(ref _activePromptSeq))
                {
                    SendToUi(new UiStreamErrorMessage("streamError", "Đã dừng xử lý theo yêu cầu người dùng."));
                }
            }
            catch (Exception ex)
            {
                batcher.Flush();
                DiagnosticsLogger.LogError("SendPrompt error", ex);
                if (seq == Interlocked.Read(ref _activePromptSeq))
                {
                    SendToUi(new UiStreamErrorMessage("streamError", AgyErrorHints.Explain(ex.Message)));
                }
            }
        }
        finally
        {
            _promptRunLock.Release();
        }
    }

    private void HandleSaveSettings(JsonElement root)
    {
        string? agyPath = root.TryGetProperty("agyExecutablePath", out var p) && !string.IsNullOrWhiteSpace(p.GetString())
            ? p.GetString()!.Trim()
            : null;
        int? timeout = root.TryGetProperty("timeoutSeconds", out var to) && to.TryGetInt32(out var secs)
            ? Math.Clamp(secs, 10, 1800)
            : null;
        int? retentionDays = root.TryGetProperty("retentionMaxDays", out var rd) && rd.TryGetInt32(out var days)
            ? Math.Clamp(days, 1, 365)
            : null;
        string? model = root.TryGetProperty("defaultModel", out var dm) && !string.IsNullOrWhiteSpace(dm.GetString())
            ? dm.GetString()!
            : null;
        bool? sandbox = root.TryGetProperty("agySandbox", out var sb) && sb.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? sb.GetBoolean()
            : null;

        lock (SettingsGate)
        {
            _settings.UpdateAndSave(s =>
            {
                if (agyPath is not null) s.AgyExecutablePath = agyPath;
                if (timeout is not null) s.TimeoutSeconds = timeout.Value;
                if (retentionDays is not null) s.RetentionMaxDays = retentionDays.Value;
                if (model is not null) s.DefaultModel = model;
                if (sandbox is not null) s.AgySandbox = sandbox.Value;
                s.DefaultEffort = string.Empty;
            });
        }

        _sessionManager.ApplyRetentionPolicy(_settings.RetentionMaxDays, _settings.RetentionMaxSessions);
    }

    private void HandleSelectionChanged(JsonElement root)
    {
        string? model = root.TryGetProperty("defaultModel", out var dm) && !string.IsNullOrWhiteSpace(dm.GetString())
            ? dm.GetString()!
            : null;

        lock (SettingsGate)
        {
            _settings.UpdateAndSave(s =>
            {
                if (model is not null) s.DefaultModel = model;
                s.DefaultEffort = string.Empty;
            });
        }
    }

    private void SendInitState()
    {
        if (_controller is null)
        {
            return;
        }

        var folder = _controller.ActiveSession.LinkedFolderPath;
        var messages = _controller.ActiveSession.Messages
            .TakeLast(_settings.MaxUiMessages)
            .ToList();

        SendToUi(new UiInitMessage(
            "init",
            _hostAppName,
            _settings,
            folder,
            FolderScanner.ScanSupportedFiles(folder),
            messages,
            _controller.CurrentPin));

        _ = RefreshModelsAsync();
    }

    private async Task RefreshModelsAsync()
    {
        if (_agyClient is null)
        {
            return;
        }

        var models = await _agyClient.ListModelsAsync();
        if (models.Count > 0)
        {
            SendToUi(new UiModelsUpdatedMessage("modelsUpdated", models));
        }
    }

    private void SendSessionLoaded()
    {
        if (_controller is null)
        {
            return;
        }

        var folder = _controller.ActiveSession.LinkedFolderPath;
        SendToUi(new UiSessionLoadedMessage(
            "sessionLoaded",
            folder,
            FolderScanner.ScanSupportedFiles(folder),
            _controller.ActiveSession.Messages.TakeLast(_settings.MaxUiMessages).ToList()));
    }

    private void SendSessionsList()
    {
        SendToUi(new UiSessionsListMessage(
            "sessionsList",
            _sessionManager.ListSessions(),
            _controller?.ActiveSession.Id,
            _sessionManager.GetTotalStorageBytes()));
    }

    private void SendToUi<T>(T message)
    {
        if (!_webViewReady || IsDisposed || _webView.IsDisposed)
        {
            return;
        }

        var json = JsonSerializer.Serialize(message, JsonOptions);
        void Post()
        {
            if (IsDisposed || _webView.IsDisposed || _webView.CoreWebView2 is null)
            {
                return;
            }

            try
            {
                _webView.CoreWebView2.PostWebMessageAsJson(json);
            }
            catch
            {
                // Ignore WebView2 teardown races.
            }
        }

        // Always queue through the UI message loop (even from the UI thread) so stream chunks posted by the
        // batcher's timer thread and the final streamComplete/streamError arrive in the order they were sent.
        if (IsHandleCreated && !IsDisposed)
        {
            try
            {
                BeginInvoke((Action)Post);
            }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }
        else if (!InvokeRequired)
        {
            Post();
        }
    }
}
