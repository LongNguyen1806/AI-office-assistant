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

public sealed partial class TaskPaneControl
{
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
}
