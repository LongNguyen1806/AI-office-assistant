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
}
