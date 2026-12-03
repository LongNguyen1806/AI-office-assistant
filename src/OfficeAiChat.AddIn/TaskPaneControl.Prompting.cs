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
}
