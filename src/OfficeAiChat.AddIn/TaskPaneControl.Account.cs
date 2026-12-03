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
    // ---- Account: who is signed in, sign-in, sign-out, account switch ----
    // Sign-in and sign-out go through agy's ACP server (AgyAuthClient): a request whose reply says when it is done,
    // so nothing is polled and no terminal is shown. Only an agy too old for that falls back to its own window.

    private string? _agyAccount;
    private DateTime _lastProbeUtc = DateTime.MinValue;
    private bool _modelsSynced;
    private string? _accountBusy;      // "login" | "logout" | "switch" while one runs
    private string? _accountHint;      // what the user should do / what went wrong, shown in Settings and the card
    private CancellationTokenSource? _accountOpCts;
    private int _offlineRetrying;
    private bool _accountBroadcastSubscribed;

    // ---- Usage limits (agy -p "/quota", "/credits") ----
    // Fetched after every finished turn (it used quota), when the model list or Settings opens (if older than a
    // minute) and when the account changes — never polled.

    private AgyQuotaReport? _quota;
    private DateTime _quotaFetchedUtc = DateTime.MinValue;
    private string? _quotaError;
    private int _quotaFetching;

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
}
