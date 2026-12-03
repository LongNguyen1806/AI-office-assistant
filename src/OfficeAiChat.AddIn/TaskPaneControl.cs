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
public sealed partial class TaskPaneControl : UserControl, ITaskPaneControlCom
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

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, TaskCompletionSource<bool>> _originalDataApprovals = new();
    private string? _loginUrl;         // a Google sign-in link agy reported (in case no browser opened)
    private readonly string _paneId = Guid.NewGuid().ToString("N");

    /// <summary>Re-check interval while something is expected to change (offline, an old agy's own window).</summary>
    private static readonly TimeSpan AccountPollInterval = TimeSpan.FromSeconds(5);

    /// <summary>A pane is "stale" after this long without a check; focusing it then re-checks the sign-in.</summary>
    private static readonly TimeSpan AccountRecheckAfter = TimeSpan.FromMinutes(1);
    private static readonly TimeSpan QuotaRefreshAfter = TimeSpan.FromMinutes(1);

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
