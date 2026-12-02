using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using OfficeAiChat.Adapters;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.AddIn.Com;
using OfficeAiChat.AddIn.Services;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;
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

    private static readonly JsonSerializerOptions ToolPackageJsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true,
        Converters = { new JsonStringEnumConverter() }
    };

    public static TaskPaneControl? LatestInstance { get; private set; }

    private static readonly object SettingsGate = new();
    private static AppSettings? _sharedSettings;
    private static readonly object ToolLibraryGate = new();
    private static OfficeToolLibraryStore? _sharedToolLibrary;
    private static readonly object SkillLibraryGate = new();
    private static OfficeSkillLibraryStore? _sharedSkillLibrary;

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

    private static OfficeToolLibraryStore SharedToolLibrary
    {
        get
        {
            lock (ToolLibraryGate)
            {
                if (_sharedToolLibrary is null)
                {
                    var store = new OfficeToolLibraryStore();
                    try
                    {
                        BundledOfficeToolSeeds.SeedIfNeeded(store);
                        var extraSeedDir = Path.Combine(AppContext.BaseDirectory, "seed-tools");
                        if (Directory.Exists(extraSeedDir))
                        {
                            store.SeedFromDirectory(extraSeedDir);
                        }
                    }
                    catch (Exception ex)
                    {
                        DiagnosticsLogger.LogError("Tool library seed warning", ex);
                    }

                    _sharedToolLibrary = store;
                }

                return _sharedToolLibrary;
            }
        }
    }

    private static OfficeSkillLibraryStore SharedSkillLibrary
    {
        get
        {
            lock (SkillLibraryGate)
            {
                return _sharedSkillLibrary ??= new OfficeSkillLibraryStore();
            }
        }
    }

    /// <summary>Raised when the pane is shown or hidden (incl. the pane's own × button) so the ribbon toggle can refresh.</summary>
    public event EventHandler? PaneVisibilityChanged;

    private const string UiHost = "appassets.officeaichat.local";
    private const string UiOrigin = "https://" + UiHost;
    private const string UiIndexUrl = UiOrigin + "/index.html";

    private readonly WebView2 _webView;
    private readonly System.Windows.Forms.Timer _resizeSyncTimer;
    private readonly AppSettings _settings;
    private readonly SessionManager _sessionManager;
    private readonly SemaphoreSlim _promptRunLock = new(1, 1);
    private CoreWebView2Environment? _webViewEnv;
    private AgyCliClient? _agyClient;
    private ChatController? _controller;
    private OfficeAiChat.Core.Acp.AgyAcpRunner? _agentRunner;
    private OfficeAiChat.Core.Mcp.McpHttpServer? _toolServer;
    private CancellationTokenSource? _activePromptCts;
    private long _activePromptSeq;
    private long _lastWebViewResizeTick;
    private bool _webViewReady;
    private bool _webViewInitializing;
    private OfficeAppType _hostAppType = OfficeAppType.Word;
    private string _hostAppName = "Word";

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.Style |= 0x02000000; // WS_CLIPCHILDREN: avoid repainting background behind WebView2 HWND
            return cp;
        }
    }

    public TaskPaneControl()
    {
        LatestInstance = this;
        _settings = SharedSettings;
        _sessionManager = new SessionManager(maxMessagesPerSession: _settings.MaxStoredMessagesPerSession);
        _sessionManager.ApplyRetentionPolicy(_settings.RetentionMaxDays, _settings.RetentionMaxSessions);

        BackColor = Color.FromArgb(0xF4, 0xF7, 0xFD);
        _webView = new WebView2
        {
            Dock = DockStyle.None,
            Location = Point.Empty,
            Size = ClientSize
        };
        Controls.Add(_webView);

        _resizeSyncTimer = new System.Windows.Forms.Timer { Interval = 80 };
        _resizeSyncTimer.Tick += (_, _) =>
        {
            _resizeSyncTimer.Stop();
            SyncWebViewBounds();
        };

        Load += OnControlLoad;
        VisibleChanged += OnControlLoad;
        VisibleChanged += (_, _) => PaneVisibilityChanged?.Invoke(this, EventArgs.Empty);
    }

    protected override void OnSizeChanged(EventArgs e)
    {
        base.OnSizeChanged(e);
        if (IsDisposed || _webView.IsDisposed)
        {
            return;
        }

        if (!_webViewReady)
        {
            SyncWebViewBounds();
            return;
        }

        // Throttle synchronous WinForms -> WebView2 HWND resizing during interactive pane drag,
        // then snap accurately once dragging pauses.
        var now = Environment.TickCount64;
        if (now - _lastWebViewResizeTick >= 55)
        {
            _lastWebViewResizeTick = now;
            SyncWebViewBounds();
        }

        _resizeSyncTimer.Stop();
        _resizeSyncTimer.Start();
    }

    private void SyncWebViewBounds()
    {
        if (IsDisposed || _webView.IsDisposed)
        {
            return;
        }

        // Never lay the chat out narrower than its minimum: while the pane is dragged too narrow (until the
        // min-width guard widens it again) the page is clipped on the right instead of collapsing, and the
        // WebView never gets a zero/near-zero size that can leave it blank.
        var client = ClientRectangle;
        if (client.Height <= 0)
        {
            return;
        }

        var target = new Rectangle(0, 0, Math.Max(client.Width, Connect.MinPanePixels(DeviceDpi)), client.Height);
        if (_webView.Bounds != target)
        {
            _webView.Bounds = target;
        }
    }

    /// <param name="hostWindow">The Office document window this pane is docked in; the chat works only on its document.</param>
    public void InitializeHost(object officeApplication, object? hostWindow = null)
    {
        var adapter = OfficeAdapterFactory.Create(officeApplication, this, hostWindow);
        _hostAppType = adapter.AppType;
        _hostAppName = adapter.AppType.ToString();
        _agyClient = new AgyCliClient(() => _settings.AgyExecutablePath);
        _controller = new ChatController(_agyClient, adapter, _sessionManager, _settings, SharedSkillLibrary);

        // One request = one agent turn: a long-lived `agy acp` for this pane, editing this pane's document
        // through Office tools served on a private loopback MCP endpoint.
        try
        {
            var tools = new OfficeAiChat.Core.Mcp.OfficeMcpTools(
                adapter,
                SharedToolLibrary,
                _sessionManager,
                activeSessionIdProvider: () => _controller?.ActiveSession.Id,
                imageResizer: OfficeAiChat.Adapters.Media.OfficeImageNormalizer.Downscale,
                sandbox: new OfficeAiChat.Adapters.Sandbox.AppContainerSandbox(),
                onSessionNotesUpdated: (sid, content) =>
                {
                    if (_controller is not null && string.Equals(_controller.ActiveSession.Id, sid, StringComparison.Ordinal))
                    {
                        SendToUi(new UiSessionNotesMessage("sessionNotesUpdated", sid, content, !string.IsNullOrWhiteSpace(content)));
                    }
                });
            tools.SandboxNetworkProvider = () => _settings.SandboxAllowNetwork;
            tools.ContentApprover = RequestContentApprovalAsync;
            tools.OriginalDataApprover = RequestOriginalDataApprovalAsync;
            _toolServer = new OfficeAiChat.Core.Mcp.McpHttpServer(OfficeAiChat.Core.Mcp.OfficeMcpTools.ServerName, tools.Tools);
            _toolServer.Start();
            _agentRunner = new OfficeAiChat.Core.Acp.AgyAcpRunner(() => _settings.AgyExecutablePath);
            _controller.UseAgent(_agentRunner, tools, _toolServer);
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
            SendToUi(new UiAlertMessage("alert", "Bạn chưa chọn nội dung hay hình ảnh nào trong tài liệu."));
            return;
        }

        SendToUi(new UiPinUpdatedMessage("pinUpdated", ToUiPin(pin)));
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
            if (_accountBroadcastSubscribed)
            {
                AccountChangeBroadcast.Changed -= OnAccountChangedElsewhere;
                _accountBroadcastSubscribed = false;
            }

            try
            {
                _resizeSyncTimer.Stop();
                _resizeSyncTimer.Dispose();
            }
            catch { }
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

            _webViewEnv = env;
            await _webView.EnsureCoreWebView2Async(env);
            if (IsDisposed)
            {
                return;
            }

            _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
#if !DEBUG
            // DevTools would let anyone at the keyboard send host messages (e.g. change the agy path) by hand.
            _webView.CoreWebView2.Settings.AreDevToolsEnabled = false;
#endif
            _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
            _webView.CoreWebView2.AddWebResourceRequestedFilter(UiOrigin + "/*", CoreWebView2WebResourceContext.All);
            _webView.CoreWebView2.WebResourceRequested += OnWebResourceRequested;
            _webView.CoreWebView2.NavigationStarting += OnNavigationStarting;
            _webView.CoreWebView2.NewWindowRequested += OnNewWindowRequested;
            _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
            SyncWebViewBounds();
            _webView.CoreWebView2.Navigate(UiIndexUrl);
            _webViewReady = true;
            SyncWebViewBounds();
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

    private void OnWebResourceRequested(object? sender, CoreWebView2WebResourceRequestedEventArgs e)
    {
        if (_webViewEnv is null || !Uri.TryCreate(e.Request.Uri, UriKind.Absolute, out var uri) ||
            !string.Equals(uri.Host, UiHost, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        var relativePath = uri.AbsolutePath.TrimStart('/');
        if (UiAssets.TryOpenAsset(relativePath, out var stream, out var contentType) && stream is not null)
        {
            e.Response = _webViewEnv.CreateWebResourceResponse(stream, 200, "OK", $"Content-Type: {contentType}");
        }
        else
        {
            e.Response = _webViewEnv.CreateWebResourceResponse(Stream.Null, 404, "Not Found", "Content-Type: text/plain; charset=utf-8");
        }
    }

    private static void OnNavigationStarting(object? sender, CoreWebView2NavigationStartingEventArgs e)
    {
        if (string.Equals(e.Uri, UiIndexUrl, StringComparison.OrdinalIgnoreCase) ||
            e.Uri.StartsWith(UiOrigin + "/", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        e.Cancel = true;
        TryOpenExternalUrl(e.Uri);
    }

    private static void OnNewWindowRequested(object? sender, CoreWebView2NewWindowRequestedEventArgs e)
    {
        e.Handled = true;
        TryOpenExternalUrl(e.Uri);
    }

    private static void TryOpenExternalUrl(string? rawUri)
    {
        if (!Uri.TryCreate(rawUri, UriKind.Absolute, out var uri))
        {
            return;
        }

        if ((uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps) &&
            !string.Equals(uri.Host, UiHost, StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
            }
            catch
            {
                // Ignore shell launch errors for malformed or blocked URLs.
            }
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
        // Only the add-in's own UI may drive the host (navigation is restricted too; this is defense in depth).
        if (!e.Source.StartsWith(UiOrigin + "/", StringComparison.OrdinalIgnoreCase))
        {
            DiagnosticsLogger.LogError("Ignored web message from unexpected origin", new InvalidOperationException(e.Source));
            return;
        }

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

            case "unlinkFolder":
                // Stop using one linked folder/file ("path"), or all of them (nothing on disk is touched).
                if (_controller is not null)
                {
                    var unlinkPath = root.TryGetProperty("path", out var up) ? up.GetString() : null;
                    if (string.IsNullOrWhiteSpace(unlinkPath))
                    {
                        _controller.SetLinkedFolder(null);
                    }
                    else
                    {
                        _controller.RemoveLinkedPath(unlinkPath);
                    }

                    SendFolderState();
                }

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

            case "listTools":
                SendToolsList();
                break;

            case "getToolCode":
                HandleGetToolCode(root);
                break;

            case "toggleToolEnabled":
                HandleToggleToolEnabled(root);
                break;

            case "deleteTool":
                HandleDeleteTool(root);
                break;

            case "exportTools":
                HandleExportTools();
                break;

            case "importTools":
                HandleImportTools();
                break;

            case "restoreSeedTools":
                HandleRestoreSeedTools();
                break;

            case "copyText":
                HandleCopyText(root);
                break;

            case "listSkills":
                SendSkillsList();
                break;

            case "getSkillContent":
                HandleGetSkillContent(root);
                break;

            case "toggleSkillEnabled":
                HandleToggleSkillEnabled(root);
                break;

            case "saveCustomSkill":
                HandleSaveCustomSkill(root);
                break;

            case "deleteCustomSkill":
                HandleDeleteCustomSkill(root);
                break;

            case "importSkillFile":
                HandleImportSkillFile();
                break;

            case "resetDefaultSkills":
                HandleResetDefaultSkills();
                break;

            case "getSessionNotes":
                SendSessionNotes();
                break;

            case "saveSessionNotes":
                HandleSaveSessionNotes(root);
                break;

            case "clearSessionNotes":
                HandleClearSessionNotes();
                break;

            case "setupAction":
                HandleSetupAction(root);
                break;

            case "contentApprovalDecision":
                HandleContentApprovalDecision(root);
                break;
        }
    }

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, TaskCompletionSource<OfficeAiChat.Core.Scripting.ActiveContentDecision>> _contentApprovals = new();

    /// <summary>
    /// Shows the "AI muốn ghi nội dung truy cập bên ngoài" card and waits for the user's answer. Called from the MCP
    /// thread while the script is stopped and the document already restored, so Office stays responsive meanwhile.
    /// </summary>
    private async Task<OfficeAiChat.Core.Scripting.ActiveContentDecision> RequestContentApprovalAsync(
        OfficeAiChat.Core.Scripting.ActiveContentFinding finding, CancellationToken ct)
    {
        var id = Guid.NewGuid().ToString("N");
        var tcs = new TaskCompletionSource<OfficeAiChat.Core.Scripting.ActiveContentDecision>(TaskCreationOptions.RunContinuationsAsynchronously);
        _contentApprovals[id] = tcs;
        var where = finding.Context switch
        {
            OfficeAiChat.Core.Scripting.ActiveContentContext.Cell => "Ô / công thức Excel",
            OfficeAiChat.Core.Scripting.ActiveContentContext.Formula => "Công thức được tính ngay",
            OfficeAiChat.Core.Scripting.ActiveContentContext.FieldCode => "Field Word",
            OfficeAiChat.Core.Scripting.ActiveContentContext.Xml => "Nội dung XML chèn vào Word",
            _ => "Tài liệu"
        };
        var content = finding.Content.Length > 2000 ? finding.Content[..2000] + "…" : finding.Content;
        SendToUi(new UiContentApprovalMessage("contentApproval", id, finding.Reason, content, finding.Destination, where, CanWriteAsText: true));

        try
        {
            using (ct.Register(() => tcs.TrySetCanceled(ct)))
            {
                return await tcs.Task.ConfigureAwait(false);
            }
        }
        finally
        {
            _contentApprovals.TryRemove(id, out _);
            SendToUi(new UiContentApprovalClosedMessage("contentApprovalClosed", id));
        }
    }

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, TaskCompletionSource<bool>> _originalDataApprovals = new();

    /// <summary>
    /// Shows "AI muốn sửa dữ liệu gốc" (Duyệt / Không duyệt) and waits. The script is already stopped and the
    /// document unchanged, so Office stays responsive meanwhile.
    /// </summary>
    private async Task<bool> RequestOriginalDataApprovalAsync(OfficeAiChat.Core.Scripting.OriginalDataFinding finding, CancellationToken ct)
    {
        var id = Guid.NewGuid().ToString("N");
        var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        _originalDataApprovals[id] = tcs;
        SendToUi(new UiContentApprovalMessage("contentApproval", id, finding.Action, finding.Detail ?? string.Empty, null, finding.Where,
            CanWriteAsText: false, Kind: "original"));

        try
        {
            using (ct.Register(() => tcs.TrySetCanceled(ct)))
            {
                return await tcs.Task.ConfigureAwait(false);
            }
        }
        finally
        {
            _originalDataApprovals.TryRemove(id, out _);
            SendToUi(new UiContentApprovalClosedMessage("contentApprovalClosed", id));
        }
    }

    private void HandleContentApprovalDecision(JsonElement root)
    {
        var id = root.TryGetProperty("id", out var idProp) ? idProp.GetString() : null;
        var decision = root.TryGetProperty("decision", out var dProp) ? dProp.GetString() : null;
        if (id is not null && _originalDataApprovals.TryGetValue(id, out var originalTcs))
        {
            originalTcs.TrySetResult(decision == "allow");
            return;
        }

        if (id is null || !_contentApprovals.TryGetValue(id, out var tcs))
        {
            return;
        }

        tcs.TrySetResult(decision switch
        {
            "allow" => OfficeAiChat.Core.Scripting.ActiveContentDecision.Allow,
            "asText" => OfficeAiChat.Core.Scripting.ActiveContentDecision.AsText,
            _ => OfficeAiChat.Core.Scripting.ActiveContentDecision.Deny
        });
    }

    /// <summary>Stopping the turn answers every open question with "Từ chối".</summary>
    private void DenyPendingContentApprovals()
    {
        foreach (var tcs in _contentApprovals.Values)
        {
            tcs.TrySetResult(OfficeAiChat.Core.Scripting.ActiveContentDecision.Deny);
        }

        foreach (var tcs in _originalDataApprovals.Values)
        {
            tcs.TrySetResult(false);
        }
    }

    private void CancelActivePrompt()
    {
        DenyPendingContentApprovals();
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
            // Adds to the folders/files already linked (never replaces them).
            _controller.AddLinkedPaths([dlg.SelectedPath]);
            SendFolderState();
        }
    }

    private void SendFolderState()
    {
        if (_controller is null)
        {
            return;
        }

        var linked = _controller.ActiveSession.LinkedFolderPath;
        SendToUi(new UiFolderUpdatedMessage("folderUpdated", linked, FolderScanner.ScanSupportedFiles(linked)));
    }

    private void HandlePickFile()
    {
        if (_controller is null)
        {
            return;
        }

        using var dlg = new OpenFileDialog
        {
            Title = "Chọn file liên kết cho AI (chọn được nhiều file)",
            Filter = "Tất cả file (*.*)|*.*",
            Multiselect = true,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) == DialogResult.OK && dlg.FileNames.Length > 0)
        {
            // Adds to the folders/files already linked (never replaces them).
            _controller.AddLinkedPaths(dlg.FileNames);
            SendFolderState();
        }
    }

    private async Task HandleSendPromptAsync(JsonElement root)
    {
        if (_controller is null)
        {
            SendToUi(new UiStreamErrorMessage("streamError", "Add-in chưa kết nối với tài liệu Office."));
            return;
        }

        // Not signed in / agy missing at the last check: check once more (the user may have signed in elsewhere),
        // and if still so, keep the setup card up instead of sending a turn that can only fail.
        if (_agySetupState is AgySetupState.LoginRequired or AgySetupState.AgyMissing &&
            await CheckAgySetupAsync() is AgySetupState.LoginRequired or AgySetupState.AgyMissing)
        {
            SendToUi(new UiStreamErrorMessage("streamError", _agySetupState == AgySetupState.AgyMissing
                ? "Chưa cài agy (Antigravity CLI): làm theo thẻ hướng dẫn phía trên rồi gửi lại."
                : "Chưa đăng nhập Antigravity: bấm Đăng nhập ở thẻ phía trên rồi gửi lại."));
            return;
        }

        var prompt = root.TryGetProperty("prompt", out var p) ? p.GetString() : string.Empty;
        var model = root.TryGetProperty("model", out var m) ? m.GetString() : _settings.DefaultModel;

        // Sent before agy's model list arrived (fresh start): wait for that check, then never send a model agy dropped.
        if (_liveModels is null && _modelsProbe is { IsCompleted: false } probeTask)
        {
            await Task.WhenAny(probeTask, Task.Delay(TimeSpan.FromSeconds(8)));
        }

        if (_liveModels is { Count: > 0 } live)
        {
            model = AgyModelPicker.Resolve(model, live) ?? model;
        }
        var (attachedImages, imageSummaries) = ParseUiAttachedImages(root);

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

            var sawErrorLog = false;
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
                    },
                    attachedImages: attachedImages,
                    imageSummaries: imageSummaries,
                    onLog: entry =>
                    {
                        if (string.Equals(entry.Level, ExecutionLogLevel.Error, StringComparison.Ordinal))
                        {
                            sawErrorLog = true;
                        }

                        if (seq == Interlocked.Read(ref _activePromptSeq))
                        {
                            SendToUi(new UiLogEntryMessage("logEntry", entry));
                        }
                    });

                batcher.Flush();
                if (seq != Interlocked.Read(ref _activePromptSeq))
                {
                    return;
                }

                if (result.AutoApplied)
                {
                    SendToUi(new UiPinUpdatedMessage("pinUpdated", ToUiPin(_controller.CurrentPin)));
                }

                SendToUi(new UiStreamCompleteMessage(
                    "streamComplete",
                    result.FullResponse,
                    result.ExplanationText,
                    result.AutoApplied,
                    result.AppliedAction));
                if (_agySetupState is AgySetupState.AgyMissing or AgySetupState.LoginRequired)
                {
                    var watch = _setupWatchCts;
                    _setupWatchCts = null; // so the cancelled watcher does not re-show the card
                    watch?.Cancel();
                    ReportSetupState(AgySetupState.Ready); // a turn just worked: installed and signed in
                }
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
                    if (!sawErrorLog)
                    {
                        SendToUi(new UiLogEntryMessage("logEntry", new ExecutionLogEntry(
                            ExecutionLogSanitizer.NextStepId("host"),
                            ExecutionLogSanitizer.NowUtc(),
                            ExecutionLogLevel.Error,
                            ExecutionLogCategory.System,
                            "host",
                            "Lỗi từ Add-in / agy CLI",
                            OutputDetail: ExecutionLogSanitizer.SanitizeDetail(
                                $"{ex.GetType().Name}: {ex.Message}",
                                ExecutionLogSanitizer.MaxOutputChars))));
                    }

                    SendToUi(new UiStreamErrorMessage("streamError", AgyErrorHints.Explain(ex.Message)));
                    if (AgySetup.IsMissingAgyError(ex) || AgySetup.IsMissingAgyError(ex.Message))
                    {
                        ReportSetupState(AgySetupState.AgyMissing);
                    }
                    else if (AgySetup.IsLoginError(ex.Message))
                    {
                        ReportSetupState(AgySetupState.LoginRequired);
                    }
                }
            }
        }
        finally
        {
            _promptRunLock.Release();
            _ = RefreshQuotaAsync(force: true); // the turn just used quota: always fetch the new numbers
        }
    }

    internal static bool IsPlausibleAgyPath(string path)
    {
        if (string.Equals(path, "agy", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        try
        {
            return Path.IsPathRooted(path) &&
                   string.Equals(Path.GetFileName(path), "agy.exe", StringComparison.OrdinalIgnoreCase) &&
                   !path.StartsWith(@"\\", StringComparison.Ordinal) &&
                   File.Exists(path);
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    private void HandleSaveSettings(JsonElement root)
    {
        string? agyPath = root.TryGetProperty("agyExecutablePath", out var p) && !string.IsNullOrWhiteSpace(p.GetString())
            ? p.GetString()!.Trim()
            : null;
        if (agyPath is not null && !IsPlausibleAgyPath(agyPath))
        {
            // The add-in starts this program on every request: only accept the agy CLI itself.
            SendToUi(new UiAlertMessage("alert", "Đường dẫn agy không hợp lệ: chỉ chấp nhận file agy.exe có thật (hoặc \"agy\" trong PATH)."));
            agyPath = null;
        }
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
        string? theme = root.TryGetProperty("uiTheme", out var th) && th.GetString() is "dark" or "light"
            ? th.GetString()
            : null;

        lock (SettingsGate)
        {
            _settings.UpdateAndSave(s =>
            {
                if (model is not null) s.DefaultModel = model;
                if (theme is not null) s.UiTheme = theme;
                if (model is not null) s.DefaultEffort = string.Empty;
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
            ToUiPin(_controller.CurrentPin),
            HasSessionNotes: _controller.HasActiveSessionNotes()));

        SubscribeAccountChanges();
        _modelsProbe = RefreshModelsAsync();
    }

    private Task? _modelsProbe;
    private IReadOnlyList<AgyModelOption>? _liveModels;

    private async Task RefreshModelsAsync()
    {
        try
        {
            await CheckAgySetupAsync();
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("agy setup check failed", ex);
        }
    }

    // ---- First-run setup: agy installed? signed in? ----

    private AgySetupState _agySetupState = AgySetupState.Unknown;
    private CancellationTokenSource? _setupWatchCts;

    /// <summary>
    /// One `agy models` run gives both the model list and the setup state. A configured path that no longer exists
    /// (or the bare "agy" saved before agy was installed) is replaced by the real agy.exe when one is found.
    /// </summary>
    private async Task<AgySetupState> CheckAgySetupAsync(CancellationToken ct = default)
    {
        if (_agyClient is null)
        {
            return AgySetupState.Unknown;
        }

        var resolved = AgySetup.ResolveExecutable(_settings.AgyExecutablePath);
        AgyProbeResult probe;
        if (resolved is null)
        {
            probe = new AgyProbeResult(AgySetupState.AgyMissing, []);
        }
        else
        {
            if (!string.Equals(resolved, _settings.AgyExecutablePath, StringComparison.OrdinalIgnoreCase))
            {
                lock (SettingsGate)
                {
                    _settings.UpdateAndSave(s => s.AgyExecutablePath = resolved);
                }
            }

            probe = await _agyClient.ProbeAsync(ct);
        }

        if (probe.Models.Count > 0)
        {
            _liveModels = probe.Models;
        }

        if (probe.Models.Count > 0 && !_modelsSynced)
        {
            // Once per pane session: agy's live list replaces the built-in one, and a saved model agy no longer
            // offers (a retired one) is swapped for the closest live model and saved.
            _modelsSynced = true;
            var liveModel = AgyModelPicker.Resolve(_settings.DefaultModel, probe.Models);
            if (liveModel is not null && !string.Equals(liveModel, _settings.DefaultModel, StringComparison.Ordinal))
            {
                DiagnosticsLogger.LogInfo($"model {_settings.DefaultModel} is no longer offered by agy; switched to {liveModel}");
                lock (SettingsGate)
                {
                    _settings.UpdateAndSave(s =>
                    {
                        s.DefaultModel = liveModel;
                        s.DefaultEffort = string.Empty;
                    });
                }
            }

            SendToUi(new UiModelsUpdatedMessage("modelsUpdated", probe.Models, _settings.DefaultModel));
        }

        _lastProbeUtc = DateTime.UtcNow;
        if (probe.State == AgySetupState.Ready)
        {
            if (!string.Equals(_agyAccount, probe.Account, StringComparison.OrdinalIgnoreCase) && _quota is not null)
            {
                _quota = null; // another account: its limits are not this one's
                _quotaFetchedUtc = DateTime.MinValue;
                _ = RefreshQuotaAsync(force: true);
            }

            _agyAccount = probe.Account;
        }
        else if (probe.State is AgySetupState.LoginRequired or AgySetupState.AgyMissing)
        {
            _agyAccount = null;
        }

        ReportSetupState(probe.State, probe.Detail);
        SendAccountStatus(probe.State);
        if (probe.State == AgySetupState.Offline)
        {
            StartOfflineRetry();
        }

        return probe.State;
    }

    // ---- Account: who is signed in, sign-in, sign-out, account switch ----
    // Sign-in and sign-out go through agy's ACP server (AgyAuthClient): a request whose reply says when it is done,
    // so nothing is polled and no terminal is shown. Only an agy too old for that falls back to its own window.

    private string? _agyAccount;
    private DateTime _lastProbeUtc = DateTime.MinValue;
    private bool _modelsSynced;
    private string? _accountBusy;      // "login" | "logout" | "switch" while one runs
    private string? _accountHint;      // what the user should do / what went wrong, shown in Settings and the card
    private string? _loginUrl;         // a Google sign-in link agy reported (in case no browser opened)
    private CancellationTokenSource? _accountOpCts;
    private int _offlineRetrying;
    private readonly string _paneId = Guid.NewGuid().ToString("N");
    private bool _accountBroadcastSubscribed;

    /// <summary>Re-check interval while something is expected to change (offline, an old agy's own window).</summary>
    private static readonly TimeSpan AccountPollInterval = TimeSpan.FromSeconds(5);

    /// <summary>A pane is "stale" after this long without a check; focusing it then re-checks the sign-in.</summary>
    private static readonly TimeSpan AccountRecheckAfter = TimeSpan.FromMinutes(1);

    // ---- Usage limits (agy -p "/quota", "/credits") ----
    // Fetched after every finished turn (it used quota), when the model list or Settings opens (if older than a
    // minute) and when the account changes — never polled.

    private AgyQuotaReport? _quota;
    private DateTime _quotaFetchedUtc = DateTime.MinValue;
    private string? _quotaError;
    private int _quotaFetching;
    private static readonly TimeSpan QuotaRefreshAfter = TimeSpan.FromMinutes(1);

    private async Task RefreshQuotaAsync(bool force)
    {
        try
        {
            if (_agyClient is null || IsDisposed)
            {
                return;
            }

            if (_agySetupState is AgySetupState.AgyMissing or AgySetupState.LoginRequired)
            {
                _quota = null;
                _quotaError = _agySetupState == AgySetupState.AgyMissing ? "Chưa cài agy." : "Chưa đăng nhập.";
                SendQuotaStatus(loading: false);
                return;
            }

            if (!force && DateTime.UtcNow - _quotaFetchedUtc < QuotaRefreshAfter)
            {
                SendQuotaStatus(loading: false);
                return;
            }

            if (Interlocked.Exchange(ref _quotaFetching, 1) == 1)
            {
                return; // one fetch at a time; its result is sent to the UI when it ends
            }

            try
            {
                SendQuotaStatus(loading: true);
                var report = await _agyClient.GetQuotaAsync().ConfigureAwait(false);
                _quotaFetchedUtc = DateTime.UtcNow;
                if (report is not null)
                {
                    _quota = report;
                    _quotaError = null;
                }
                else
                {
                    _quotaError = _agySetupState == AgySetupState.Offline
                        ? "Mất kết nối — chưa lấy được hạn mức."
                        : "Không lấy được hạn mức từ agy (phiên bản agy cũ hoặc máy chủ không trả lời).";
                }
            }
            finally
            {
                Interlocked.Exchange(ref _quotaFetching, 0);
                SendQuotaStatus(loading: false);
            }
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("quota refresh failed", ex);
        }
    }

    private void SendQuotaStatus(bool loading)
    {
        var limits = _quota?.Limits.Select(l => new UiQuotaLimitDto(l.Group, l.Window, l.PercentRemaining, l.ResetsAt?.ToString("o")))
            .ToList() ?? [];
        SendToUi(new UiQuotaStatusMessage("quotaStatus", limits, _quota?.Credits, _quota?.UpgradeUrl,
            _quota?.FetchedAt.ToString("o"), loading, _quotaError));
    }

    private void SendAccountStatus(AgySetupState state, bool checking = false)
    {
        var name = state switch
        {
            AgySetupState.Ready => "ready",
            AgySetupState.LoginRequired => "loginRequired",
            AgySetupState.AgyMissing => "agyMissing",
            AgySetupState.Offline => "offline",
            _ => "unknown"
        };
        SendToUi(new UiAccountStatusMessage("accountStatus", name, _agyAccount, checking, _accountBusy, _accountHint, _loginUrl));
    }

    private void SubscribeAccountChanges()
    {
        if (_accountBroadcastSubscribed)
        {
            return;
        }

        _accountBroadcastSubscribed = true;
        AccountChangeBroadcast.Changed += OnAccountChangedElsewhere;
    }

    /// <summary>Another pane (any Office app) signed out / in: drop this pane's agy process and check again.</summary>
    private void OnAccountChangedElsewhere(string senderPaneId)
    {
        if (string.Equals(senderPaneId, _paneId, StringComparison.Ordinal) || IsDisposed)
        {
            return;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                await RestartAgentProcessAsync();
                await CheckAgySetupAsync();
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogError("account change re-check failed", ex);
            }
        });
    }

    /// <summary>The running agy keeps the old account in memory: the next turn starts a fresh process.</summary>
    private async Task RestartAgentProcessAsync()
    {
        var runner = _agentRunner;
        if (runner is not null)
        {
            try { await runner.ResetProcessAsync(); } catch (Exception ex) { DiagnosticsLogger.LogError("agy restart failed", ex); }
        }
    }

    /// <summary>While agy cannot reach its servers, check again every few seconds until it can (no button to press).</summary>
    private void StartOfflineRetry()
    {
        if (Interlocked.Exchange(ref _offlineRetrying, 1) == 1)
        {
            return;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                while (!IsDisposed)
                {
                    await Task.Delay(AccountPollInterval);
                    if (_accountBusy is not null)
                    {
                        continue;
                    }

                    if (await CheckAgySetupAsync() != AgySetupState.Offline)
                    {
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogError("offline re-check failed", ex);
            }
            finally
            {
                Interlocked.Exchange(ref _offlineRetrying, 0);
            }
        });
    }

    private bool BeginAccountOperation(string kind, string hint)
    {
        if (_accountBusy is not null || _agyClient is null)
        {
            return false;
        }

        _accountOpCts?.Dispose();
        _accountOpCts = new CancellationTokenSource();
        _accountBusy = kind;
        _accountHint = hint;
        _loginUrl = null;
        SendAccountStatus(_agySetupState, checking: true);
        return true;
    }

    private void EndAccountOperation(AgySetupState state, string? hint)
    {
        _accountBusy = null;
        _accountHint = hint;
        if (hint is null)
        {
            _loginUrl = null;
        }

        SendAccountStatus(state);
    }

    /// <summary>The "Hủy" button: stop waiting for the browser / agy.</summary>
    private void CancelAccountOperation()
    {
        try { _accountOpCts?.Cancel(); } catch (ObjectDisposedException) { }
        try { _setupWatchCts?.Cancel(); } catch (ObjectDisposedException) { }
    }

    /// <summary>
    /// "Log in with Google" through agy's ACP server: the browser opens Google's sign-in page, agy stores the result.
    /// Completes when the user is done (or cancels, or 5 minutes pass).
    /// </summary>
    private async Task SignInAsync(bool continuingSwitch = false)
    {
        if (continuingSwitch)
        {
            _accountBusy = null; // the switch's sign-out part is done; the sign-in part takes over
        }

        if (!BeginAccountOperation(continuingSwitch ? "switch" : "login",
                "Trình duyệt đang mở trang đăng nhập Google — đăng nhập (hoặc chọn \"Dùng tài khoản khác\") rồi quay lại đây."))
        {
            return;
        }

        var ct = _accountOpCts!.Token;
        string? hint = null;
        var state = _agySetupState;
        try
        {
            var client = new OfficeAiChat.Core.Acp.AgyAuthClient(() => _settings.AgyExecutablePath);
            client.LoginUrlFound += url =>
            {
                _loginUrl = url;
                SendAccountStatus(_agySetupState, checking: true);
            };

            var result = await client.SignInAsync(ct);
            DiagnosticsLogger.LogInfo($"agy ACP sign-in: success={result.Success} unsupported={result.Unsupported} error={result.Error}");
            if (result.Unsupported)
            {
                _accountBusy = null;
                await RunInAgyWindowAsync(AgySetupState.Ready,
                    "Một cửa sổ agy vừa mở: dùng phím mũi tên chọn \"Log in with Google\", nhấn Enter rồi đăng nhập trên trình duyệt. Xong thì đóng cửa sổ agy.");
                return;
            }

            state = await CheckAgySetupAsync();
            if (state == AgySetupState.Ready)
            {
                await RestartAgentProcessAsync();
                AccountChangeBroadcast.Notify(_paneId);
            }
            else
            {
                hint = ct.IsCancellationRequested
                    ? "Đã hủy đăng nhập."
                    : "Chưa đăng nhập xong" + (result.Error is null ? "." : $" ({result.Error}).") + " Bấm Đăng nhập để thử lại.";
            }
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("sign-in failed", ex);
            hint = $"Không đăng nhập được: {ex.Message}";
        }
        finally
        {
            if (_accountBusy is "login" or "switch")
            {
                EndAccountOperation(state, hint);
            }
        }
    }

    /// <summary>
    /// agy's own sign-out through its ACP server (shared by every agy / Antigravity on this Windows account), then this
    /// pane's agy restarts and the other panes are told. For an account switch the sign-in follows right away.
    /// </summary>
    private async Task SignOutAsync(bool switchAccount)
    {
        if (!BeginAccountOperation(switchAccount ? "switch" : "logout", "Đang đăng xuất…"))
        {
            return;
        }

        var ct = _accountOpCts!.Token;
        string? hint = null;
        var state = _agySetupState;
        var continueWithSignIn = false;
        try
        {
            CancelActivePrompt();
            await RestartAgentProcessAsync();

            var client = new OfficeAiChat.Core.Acp.AgyAuthClient(() => _settings.AgyExecutablePath);
            var result = await client.SignOutAsync(ct);
            DiagnosticsLogger.LogInfo($"agy ACP sign-out: success={result.Success} unsupported={result.Unsupported} error={result.Error}");
            if (result.Unsupported)
            {
                _accountBusy = null;
                await RunInAgyWindowAsync(AgySetupState.LoginRequired,
                    "Một cửa sổ agy vừa mở: gõ /logout rồi nhấn Enter để đăng xuất, sau đó đóng cửa sổ agy.");
                return;
            }

            state = await CheckAgySetupAsync();
            if (state == AgySetupState.LoginRequired)
            {
                AccountChangeBroadcast.Notify(_paneId);
                continueWithSignIn = switchAccount && !ct.IsCancellationRequested;
            }
            else
            {
                hint = ct.IsCancellationRequested
                    ? "Đã hủy."
                    : "Chưa đăng xuất được" + (result.Error is null ? "." : $" ({result.Error}).");
            }
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("sign-out failed", ex);
            hint = $"Không đăng xuất được: {ex.Message}";
        }
        finally
        {
            if (!continueWithSignIn && _accountBusy is "logout" or "switch")
            {
                EndAccountOperation(state, hint);
            }
        }

        if (continueWithSignIn)
        {
            await SignInAsync(continuingSwitch: true);
        }
    }

    /// <summary>
    /// Fallback for an agy without ACP sign-in/out: its own window opens with <paramref name="hint"/> shown in the
    /// pane, and the state is checked every few seconds until it becomes <paramref name="target"/> or the window closes.
    /// </summary>
    private async Task RunInAgyWindowAsync(AgySetupState target, string hint)
    {
        var agy = AgySetup.ResolveExecutable(_settings.AgyExecutablePath);
        if (agy is null)
        {
            ReportSetupState(AgySetupState.AgyMissing);
            SendAccountStatus(AgySetupState.AgyMissing);
            return;
        }

        if (!BeginAccountOperation(target == AgySetupState.Ready ? "login" : "logout", hint))
        {
            return;
        }

        var ct = _accountOpCts!.Token;
        var state = _agySetupState;
        string? endHint = null;
        try
        {
            using var window = Process.Start(new ProcessStartInfo(agy)
            {
                UseShellExecute = true,
                WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
            });
            while (!ct.IsCancellationRequested)
            {
                await Task.Delay(AccountPollInterval, ct);
                state = await CheckAgySetupAsync(ct);
                if (state == target)
                {
                    if (target == AgySetupState.Ready) await RestartAgentProcessAsync();
                    AccountChangeBroadcast.Notify(_paneId);
                    return;
                }

                if (window is null || window.HasExited)
                {
                    endHint = target == AgySetupState.Ready ? "Cửa sổ agy đã đóng mà chưa đăng nhập." : "Cửa sổ agy đã đóng mà chưa đăng xuất.";
                    return;
                }
            }
        }
        catch (OperationCanceledException)
        {
            endHint = "Đã hủy.";
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("agy window fallback failed", ex);
            endHint = ex.Message;
        }
        finally
        {
            EndAccountOperation(state, endHint);
        }
    }

    private void ReportSetupState(AgySetupState state, string? detail = null, bool checking = false)
    {
        // Unknown (timeout) and Offline never show the setup card, and never hide one already shown (offline says
        // nothing about the sign-in): the pane shows a "no connection" notice from the account status instead.
        if (state is AgySetupState.Unknown or AgySetupState.Offline && !checking)
        {
            return;
        }

        if (state is AgySetupState.Offline)
        {
            state = AgySetupState.Unknown;
        }

        _agySetupState = state == AgySetupState.Unknown ? _agySetupState : state;
        var name = _agySetupState switch
        {
            AgySetupState.AgyMissing => "agyMissing",
            AgySetupState.LoginRequired => "loginRequired",
            _ => "ready"
        };
        SendToUi(new UiSetupStatusMessage("setupStatus", name, detail, AgySetup.InstallDocsUrl, checking));
    }

    private void HandleSetupAction(JsonElement root)
    {
        var action = root.TryGetProperty("action", out var a) ? a.GetString() ?? string.Empty : string.Empty;
        try
        {
            switch (action)
            {
                case "openInstallDocs":
                    Process.Start(new ProcessStartInfo(AgySetup.InstallDocsUrl) { UseShellExecute = true });
                    break;

                case "installAgy":
                    // The official installer, in a window the user can watch (it downloads agy into %LOCALAPPDATA%\agy\bin).
                    var install = new ProcessStartInfo("powershell.exe") { UseShellExecute = true };
                    foreach (var arg in new[]
                             {
                                 "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                                 "Write-Host 'Office AI: dang cai agy (Antigravity CLI) theo huong dan chinh thuc cua Google...'; " +
                                 AgySetup.InstallCommand + "; " +
                                 "Write-Host ''; Write-Host 'Xong. Cua so nay tu dong sau 5 giay.'; Start-Sleep -Seconds 5"
                             })
                    {
                        install.ArgumentList.Add(arg);
                    }

                    WatchInstall(Process.Start(install));
                    break;

                case "login":
                    _ = SignInAsync();
                    break;

                case "logout":
                    _ = SignOutAsync(switchAccount: false);
                    break;

                case "switchAccount":
                    _ = SignOutAsync(switchAccount: true);
                    break;

                case "cancelAccount":
                    CancelAccountOperation();
                    break;

                case "openLoginUrl":
                    if (_loginUrl is { } url && url.StartsWith("https://accounts.google.com/", StringComparison.Ordinal))
                    {
                        Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
                    }

                    break;

                case "focusCheck":
                    // The pane got focus: re-check a sign-in older than a minute (signed out in Antigravity IDE...).
                    if (_accountBusy is null && _setupWatchCts is null && DateTime.UtcNow - _lastProbeUtc > AccountRecheckAfter)
                    {
                        _ = RefreshModelsAsync();
                    }

                    break;

                case "recheck":
                    _ = RefreshModelsAsync();
                    break;

                case "quota":
                    // Settings opened: show the limits, fetched again when older than a minute.
                    _ = RefreshQuotaAsync(force: false);
                    break;
            }
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("setup action failed: " + action, ex);
            SendToUi(new UiAlertMessage("alert", $"Không mở được bước cài đặt/đăng nhập: {ex.Message}"));
        }
    }

    /// <summary>
    /// While the agy installer window is open, checks every few seconds whether agy is installed; stops as soon as it
    /// is, or when the window closes (one last check).
    /// </summary>
    private void WatchInstall(Process? installer)
    {
        _setupWatchCts?.Cancel();
        var cts = new CancellationTokenSource();
        _setupWatchCts = cts;
        ReportSetupState(AgySetupState.AgyMissing, checking: true);
        _ = Task.Run(async () =>
        {
            try
            {
                while (!cts.IsCancellationRequested)
                {
                    await Task.Delay(AccountPollInterval, cts.Token);
                    var exited = installer is null || installer.HasExited;
                    var state = await CheckAgySetupAsync(cts.Token);
                    if (state is not AgySetupState.AgyMissing and not AgySetupState.Unknown || exited)
                    {
                        return;
                    }
                }
            }
            catch (OperationCanceledException)
            {
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogError("install watch failed", ex);
            }
            finally
            {
                installer?.Dispose();
                if (ReferenceEquals(_setupWatchCts, cts))
                {
                    _setupWatchCts = null;
                    ReportSetupState(_agySetupState); // stop the spinner, keep whatever the last check found
                }
            }
        });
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
            _controller.ActiveSession.Messages.TakeLast(_settings.MaxUiMessages).ToList(),
            HasSessionNotes: _controller.HasActiveSessionNotes()));
    }

    private void SendSessionsList()
    {
        SendToUi(new UiSessionsListMessage(
            "sessionsList",
            _sessionManager.ListSessions(),
            _controller?.ActiveSession.Id,
            _sessionManager.GetTotalStorageBytes()));
    }

    private void SendToolsList()
    {
        var tools = SharedToolLibrary.ListTools(_hostAppType, includeDisabled: true);
        SendToUi(new UiToolsListMessage(
            "toolsList",
            _hostAppName,
            tools,
            SharedToolLibrary.GetAppDirectory(_hostAppType)));
    }

    private void HandleGetToolCode(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId))
        {
            return;
        }

        var result = SharedToolLibrary.TryReadToolCode(_hostAppType, toolId.Trim());
        SendToUi(new UiToolCodeMessage(
            "toolCode",
            toolId.Trim(),
            result.Found,
            result.Code,
            result.IntegrityValid));
    }

    private void HandleToggleToolEnabled(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId) ||
            !root.TryGetProperty("enabled", out var enProp) ||
            enProp.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            return;
        }

        var updated = SharedToolLibrary.SetEnabled(_hostAppType, toolId.Trim(), enProp.GetBoolean());
        SendToolsList();
        if (updated is not null)
        {
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                true,
                updated.Status == ToolLifecycleStatus.Disabled
                    ? $"Đã tắt công cụ '{updated.Name}'."
                    : $"Đã bật lại công cụ '{updated.Name}'."));
        }
    }

    private void HandleDeleteTool(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId))
        {
            return;
        }

        var trimmedId = toolId.Trim();
        bool deleted = SharedToolLibrary.DeleteTool(_hostAppType, trimmedId);
        SendToolsList();
        SendToUi(new UiToolsActionResultMessage(
            "toolsActionResult",
            deleted,
            deleted
                ? $"Đã xóa công cụ '{trimmedId}'."
                : $"Không tìm thấy công cụ '{trimmedId}'."));
    }

    private void HandleExportTools()
    {
        var pkg = SharedToolLibrary.ExportPackage(_hostAppType, verifiedAndPinnedOnly: false);
        if (pkg.Tools.Count == 0)
        {
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                false,
                $"Chưa có công cụ {_hostAppName} hợp lệ nào để xuất."));
            return;
        }

        using var dlg = new SaveFileDialog
        {
            Title = $"Xuất kho công cụ {_hostAppName}",
            Filter = "Gói công cụ Office AI (*.json)|*.json",
            FileName = $"office-ai-tools-{OfficeToolLibraryStore.AppFolder(_hostAppType)}-{DateTime.Now:yyyyMMdd}.json",
            AddExtension = true,
            DefaultExt = "json"
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            var json = JsonSerializer.Serialize(pkg, ToolPackageJsonOptions);
            File.WriteAllText(dlg.FileName, json, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                true,
                $"Đã xuất {pkg.Tools.Count} công cụ {_hostAppName} ra file '{Path.GetFileName(dlg.FileName)}'."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ExportTools error", ex);
            SendToUi(new UiToolsActionResultMessage("toolsActionResult", false, $"Lỗi khi xuất file: {ex.Message}"));
        }
    }

    private void HandleImportTools()
    {
        using var dlg = new OpenFileDialog
        {
            Title = $"Nhập gói công cụ {_hostAppName}",
            Filter = "Gói công cụ Office AI (*.json)|*.json",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            const long maxPackageBytes = 5 * 1024 * 1024;
            var info = new FileInfo(dlg.FileName);
            if (info.Length > maxPackageBytes)
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    "File gói công cụ vượt quá giới hạn 5 MB."));
                return;
            }

            var rawJson = File.ReadAllText(dlg.FileName, Encoding.UTF8);
            var pkg = JsonSerializer.Deserialize<ExportedToolPackage>(rawJson, ToolPackageJsonOptions);
            if (pkg is null || pkg.Tools is not { Count: > 0 })
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    "File .json không chứa công cụ hợp lệ nào."));
                return;
            }

            if (pkg.AppType != _hostAppType)
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    $"File này dành cho {pkg.AppType}, không thể nhập vào kho {_hostAppName}."));
                return;
            }

            var report = SharedToolLibrary.ImportPackageDetailed(pkg, overwriteExisting: false);
            SendToolsList();
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                report.Imported > 0,
                $"Đã nhập {report.Imported} công cụ (bỏ qua {report.SkippedExisting} đã có, từ chối {report.RejectedInvalid} không đạt an toàn/SHA-256)."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ImportTools error", ex);
            SendToUi(new UiToolsActionResultMessage("toolsActionResult", false, $"Không đọc được file gói công cụ: {ex.Message}"));
        }
    }

    private void HandleRestoreSeedTools()
    {
        int restored = BundledOfficeToolSeeds.RestoreMissing(SharedToolLibrary, _hostAppType);
        SendToolsList();
        SendToUi(new UiToolsActionResultMessage(
            "toolsActionResult",
            true,
            restored > 0
                ? $"Đã khôi phục {restored} công cụ mẫu cho {_hostAppName}."
                : $"Tất cả công cụ mẫu của {_hostAppName} đã có sẵn trong kho."));
    }

    private void HandleCopyText(JsonElement root)
    {
        var text = root.TryGetProperty("text", out var tProp) ? tProp.GetString() : null;
        if (string.IsNullOrEmpty(text))
        {
            SendToUi(new UiCopyResultMessage("copyResult", false, "Không có nội dung log để sao chép."));
            return;
        }

        try
        {
            Clipboard.SetText(text);
            SendToUi(new UiCopyResultMessage("copyResult", true, "Đã sao chép nhật ký vào Clipboard."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("CopyText error", ex);
            SendToUi(new UiCopyResultMessage("copyResult", false, $"Không sao chép được: {ex.Message}"));
        }
    }

    private void SendSkillsList()
    {
        var skills = SharedSkillLibrary.ListSkills(_hostAppType);
        var enabled = skills.Where(s => s.Enabled).ToList();
        SendToUi(new UiSkillsListMessage(
            "skillsList",
            _hostAppName,
            skills,
            SharedSkillLibrary.RootDirectory,
            enabled.Count,
            enabled.Sum(s => s.ContentBytes)));
    }

    private void HandleGetSkillContent(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return;
        }

        var res = SharedSkillLibrary.ReadSkillContent(skillId.Trim());
        SendToUi(new UiSkillContentMessage(
            "skillContent",
            res.SkillId,
            res.Found,
            res.DisplayName,
            res.Summary,
            res.Scope,
            res.IsBuiltIn,
            res.Content));
    }

    private void HandleToggleSkillEnabled(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId) ||
            !root.TryGetProperty("enabled", out var enProp) ||
            enProp.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            return;
        }

        var res = SharedSkillLibrary.SetSkillEnabled(skillId.Trim(), enProp.GetBoolean());
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleSaveCustomSkill(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        var scope = root.TryGetProperty("scope", out var scProp) ? scProp.GetString() : SkillScope.FromAppType(_hostAppType);
        var displayName = root.TryGetProperty("displayName", out var dnProp) ? dnProp.GetString() : string.Empty;
        var summary = root.TryGetProperty("summary", out var smProp) ? smProp.GetString() : string.Empty;
        var content = root.TryGetProperty("content", out var ctProp) ? ctProp.GetString() : string.Empty;
        var enableNow = !root.TryGetProperty("enabled", out var enProp) || enProp.ValueKind != JsonValueKind.False;

        var res = SharedSkillLibrary.SaveCustomSkill(new SaveCustomSkillRequest
        {
            SkillId = string.IsNullOrWhiteSpace(skillId) ? null : skillId.Trim(),
            Scope = string.IsNullOrWhiteSpace(scope) ? SkillScope.FromAppType(_hostAppType) : scope.Trim(),
            DisplayName = displayName ?? string.Empty,
            Summary = summary ?? string.Empty,
            Content = content ?? string.Empty,
            EnableImmediately = enableNow
        });

        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleDeleteCustomSkill(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return;
        }

        var res = SharedSkillLibrary.DeleteCustomSkill(skillId.Trim());
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleImportSkillFile()
    {
        using var dlg = new OpenFileDialog
        {
            Title = $"Nhập Skill Markdown cho {_hostAppName}",
            Filter = "Markdown Skill (*.md)|*.md|Tất cả file (*.*)|*.*",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            const long maxImportBytes = 512 * 1024;
            var fi = new FileInfo(dlg.FileName);
            if (!fi.Exists || fi.Length > maxImportBytes)
            {
                SendToUi(new UiSkillsActionResultMessage("skillsActionResult", false, "File skill vượt quá kích thước cho phép (512 KB)."));
                return;
            }

            var raw = File.ReadAllText(dlg.FileName, new UTF8Encoding(false));
            var (fmName, fmDesc) = OfficeSkillLibraryStore.TryParseFrontmatter(raw);
            var fallbackFileName = Path.GetFileNameWithoutExtension(dlg.FileName);
            if (string.Equals(fallbackFileName, "SKILL", StringComparison.OrdinalIgnoreCase))
            {
                fallbackFileName = Path.GetFileName(Path.GetDirectoryName(dlg.FileName)) ?? "skill-nhap";
            }

            var res = SharedSkillLibrary.SaveCustomSkill(new SaveCustomSkillRequest
            {
                Scope = SkillScope.FromAppType(_hostAppType),
                DisplayName = fmName ?? fallbackFileName,
                Summary = fmDesc ?? $"Đã nhập từ {Path.GetFileName(dlg.FileName)}.",
                Content = raw,
                EnableImmediately = true
            });

            SendSkillsList();
            SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ImportSkillFile error", ex);
            SendToUi(new UiSkillsActionResultMessage("skillsActionResult", false, $"Không đọc được file skill: {ex.Message}"));
        }
    }

    private void HandleResetDefaultSkills()
    {
        var count = SharedSkillLibrary.ResetDefaultsForApp(_hostAppType);
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage(
            "skillsActionResult",
            true,
            count > 0
                ? $"Đã khôi phục {count} công tắc skill mặc định cho {_hostAppName}."
                : $"Toàn bộ skill của {_hostAppName} đã đang ở trạng thái mặc định."));
    }

    private void SendSessionNotes()
    {
        if (_controller is null)
        {
            return;
        }

        var content = _controller.GetActiveSessionNotes();
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            content,
            !string.IsNullOrWhiteSpace(content)));
    }

    private void HandleSaveSessionNotes(JsonElement root)
    {
        if (_controller is null)
        {
            return;
        }

        var content = root.TryGetProperty("content", out var cProp) ? cProp.GetString() ?? string.Empty : string.Empty;
        var saved = _controller.SaveActiveSessionNotes(content, "full");
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            saved,
            !string.IsNullOrWhiteSpace(saved)));
    }

    private void HandleClearSessionNotes()
    {
        if (_controller is null)
        {
            return;
        }

        _controller.SaveActiveSessionNotes(string.Empty, "full");
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            string.Empty,
            false));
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

    private static UiPinnedSelectionDto? ToUiPin(PinnedSelection? pin)
    {
        if (pin is null)
        {
            return null;
        }

        List<ChatImageAttachmentSummary>? summaries = null;
        if (pin.Images is { Count: > 0 })
        {
            summaries = pin.Images
                .Select(img => new ChatImageAttachmentSummary(
                    img.Label,
                    img.MimeType,
                    OfficeImageNormalizer.CreateThumbnailDataUrl(img),
                    img.Width,
                    img.Height))
                .ToList();
        }

        return new UiPinnedSelectionDto(
            pin.PinId,
            pin.AppType.ToString(),
            pin.Text,
            pin.LocationLabel,
            pin.WordCount,
            pin.FormatSummary,
            summaries);
    }

    private static (List<OfficeImagePayload>? Images, List<ChatImageAttachmentSummary>? Summaries) ParseUiAttachedImages(JsonElement root)
    {
        if (!root.TryGetProperty("images", out var imagesEl) || imagesEl.ValueKind != JsonValueKind.Array)
        {
            return (null, null);
        }

        var images = new List<OfficeImagePayload>();
        var summaries = new List<ChatImageAttachmentSummary>();
        var idx = 0;
        foreach (var item in imagesEl.EnumerateArray())
        {
            if (images.Count >= 4)
            {
                break;
            }

            var dataUrl = item.TryGetProperty("dataUrl", out var dProp) ? dProp.GetString() : null;
            var rawLabel = item.TryGetProperty("label", out var lProp) ? lProp.GetString() : null;
            idx++;
            var label = string.IsNullOrWhiteSpace(rawLabel) ? $"Ảnh đính kèm #{idx}" : rawLabel.Trim();
            var normalized = OfficeImageNormalizer.NormalizeDataUrl(dataUrl, $"user_img_{idx}", label, "UserAttachment");
            if (normalized is null)
            {
                continue;
            }

            images.Add(normalized);
            summaries.Add(new ChatImageAttachmentSummary(
                normalized.Label,
                normalized.MimeType,
                OfficeImageNormalizer.CreateThumbnailDataUrl(normalized),
                normalized.Width,
                normalized.Height));
        }

        return images.Count > 0 ? (images, summaries) : (null, null);
    }
}
