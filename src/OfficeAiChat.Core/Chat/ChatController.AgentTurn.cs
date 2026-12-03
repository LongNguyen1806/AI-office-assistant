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

public sealed partial class ChatController
{
    private async Task<SendMessageResult> RunAgentTurnAsync(
        ChatSession session,
        string userInstruction,
        PinnedSelection? pinSnapshot,
        string docContext,
        IReadOnlyList<OfficeImagePayload>? attachedImages,
        IReadOnlyList<OfficeImagePayload> turnImages,
        IReadOnlyList<ChatImageAttachmentSummary>? messageImages,
        string model,
        Action<string>? onTextDelta,
        Action<string>? onStatus,
        Action<ExecutionLogEntry>? onLog,
        CancellationToken cancellationToken)
    {
        var turnSw = Stopwatch.StartNew();
        var appType = _officeAdapter.AppType;
        var activeSkillFiles = _skillLibrary?.BuildEnabledSkillWorkspaceFiles(appType);
        var workspaceFiles = PromptBuilder.BuildWorkspaceFiles(appType, toolMode: true, activeSkillFiles);
        var workspaceFingerprint = OfficeSkillLibraryStore.ComputeWorkspaceFingerprint(workspaceFiles);
        var workspace = AgyCliClient.EnsureWorkspace(
            AgyCliClient.GetIsolatedWorkspaceDirectory(),
            PromptBuilder.RulesProfile(appType),
            workspaceFiles);
        var linkedDirs = AgyCliClient.ResolveLinkedDirectories(UseLinkedFolder ? session.LinkedFolderPath : null);
        var linkedDir = OfficeAiChat.Core.Scripting.LinkedPaths.Join(linkedDirs);
        var (turnMediaDir, fallbackPaths) = StageTurnMedia(workspace, turnImages);
        var sessionNotes = _sessionStore.ReadSessionNotes(session.Id);

        // Everything the agy conversation has already seen is not sent again. A chat without an agy conversation
        // (new chat, or history just compacted) gets the catalog, the notes and a recap of the latest messages.
        var conversationId = session.AgyConversationId;
        var freshConversation = string.IsNullOrWhiteSpace(conversationId);
        var notesKey = string.IsNullOrWhiteSpace(sessionNotes) ? null : $"{conversationId}|{sessionNotes.GetHashCode()}";
        var notesToSend = notesKey is not null && (freshConversation || !string.Equals(notesKey, _lastInjectedNotesKey, StringComparison.Ordinal))
            ? sessionNotes
            : null;
        var recap = freshConversation ? PromptBuilder.BuildConversationRecap(session.Messages) : null;
        var notesReminder = string.Equals(_pendingNotesReminderSessionId, session.Id, StringComparison.Ordinal)
            ? _pendingNotesReminder
            : null;
        var enabledSkillCount = workspaceFiles.Keys.Count(k => k.StartsWith(".agents/skills/", StringComparison.OrdinalIgnoreCase));
        string? catalogToSend = null;
        string? nextCatalogHash = null;
        if (_agentTools?.ToolLibrary is { } library)
        {
            var (catalogBlock, catalogHash) = library.BuildPromptCatalog(appType);
            nextCatalogHash = catalogHash;
            if (freshConversation ||
                !string.Equals(conversationId, _lastInjectedCatalogSessionId, StringComparison.Ordinal) ||
                !string.Equals(catalogHash, _lastInjectedToolCatalogHash, StringComparison.Ordinal))
            {
                catalogToSend = catalogBlock;
            }
        }

        SafeLog(onLog, new ExecutionLogEntry(
            ExecutionLogSanitizer.NextStepId("turn"),
            ExecutionLogSanitizer.NowUtc(),
            ExecutionLogLevel.Info,
            ExecutionLogCategory.Turn,
            "turn",
            $"Bắt đầu lượt · {appType} · {model}",
            InputDetail:
                $"App: {appType}\n" +
                $"Model: {model}\n" +
                $"Skills đang bật: {enabledSkillCount}\n" +
                $"Ghi chú phiên: {(string.IsNullOrWhiteSpace(sessionNotes) ? "trống" : notesToSend is null ? "dùng cache hội thoại" : $"{sessionNotes.Length:N0} ký tự")}\n" +
                $"Hội thoại agy: {(freshConversation ? (recap is null ? "mới" : "mới (kèm tóm tắt các lượt trước)") : "tiếp tục")}\n" +
                $"Catalog: {(catalogToSend is not null ? "đã nạp vào prompt" : "dùng cache phiên")}\n" +
                $"Pin: {(pinSnapshot is not null ? pinSnapshot.LocationLabel : "không")}\n" +
                $"Thư mục liên kết: {(linkedDirs.Count == 0 ? "không" : linkedDirs.Count == 1 ? "có" : $"{linkedDirs.Count} thư mục")}\n" +
                $"Độ dài ngữ cảnh tài liệu: {docContext.Length:N0} ký tự"));

        var prompt = PromptBuilder.Build(
            userInstruction,
            pinSnapshot,
            session.LinkedFolderPath,
            UseLinkedFolder,
            docContext,
            appType,
            attachedImages,
            fallbackPaths,
            catalogToSend,
            notesToSend,
            recap,
            notesReminder);

        var request = new AgentTurnRequest(
            prompt,
            model,
            session.AgyConversationId,
            workspace,
            linkedDir,
            _settings.AgySandbox,
            _agentEndpoint!(),
            _settings.TimeoutSeconds)
        {
            Images = turnImages.Count > 0 ? turnImages : null,
            WorkspaceFingerprint = workspaceFingerprint
        };

        var agentToolSteps = 0;
        var toolTitles = new System.Collections.Concurrent.ConcurrentQueue<string>();

        void OnEvent(AgentEvent ev)
        {
            switch (ev.Kind)
            {
                case AgentEventKind.TextDelta:
                    onTextDelta?.Invoke(ev.Text);
                    break;
                case AgentEventKind.ToolStarted:
                    Interlocked.Increment(ref agentToolSteps);
                    toolTitles.Enqueue(ev.Text);
                    onStatus?.Invoke(DescribeTool(ev.Text));
                    if (!IsOfficeMcpToolTitle(ev.Text))
                    {
                        var shortTitle = ev.Text.Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (shortTitle.Length > 120)
                        {
                            shortTitle = shortTitle[..120] + "…";
                        }

                        SafeLog(onLog, new ExecutionLogEntry(
                            ExecutionLogSanitizer.NextStepId("agent"),
                            ExecutionLogSanitizer.NowUtc(),
                            ExecutionLogLevel.Info,
                            ExecutionLogCategory.Agent,
                            "agent_tool",
                            $"Agent gọi công cụ ngoài: {shortTitle}",
                            InputDetail: ExecutionLogSanitizer.SanitizeDetail(ev.Text, ExecutionLogSanitizer.MaxInputChars)));
                    }

                    break;
                case AgentEventKind.Status:
                    onStatus?.Invoke(ev.Text);
                    if (!string.IsNullOrWhiteSpace(ev.Text))
                    {
                        var isWarning = ev.Text.StartsWith('⚠') || ev.Text.StartsWith('⏳');
                        SafeLog(onLog, new ExecutionLogEntry(
                            ExecutionLogSanitizer.NextStepId("agent"),
                            ExecutionLogSanitizer.NowUtc(),
                            isWarning ? ExecutionLogLevel.Warn : ExecutionLogLevel.Info,
                            ExecutionLogCategory.Agent,
                            "agent_status",
                            ev.Text));
                    }

                    break;
                case AgentEventKind.SessionReady:
                    if (!string.Equals(session.AgyConversationId, ev.Text, StringComparison.OrdinalIgnoreCase))
                    {
                        // Persist right away so deleting this session also deletes the agy conversation,
                        // even when the turn fails afterwards.
                        _sessionStore.RecordCreatedAgyConversation(ev.Text);
                        session.AgyConversationId = ev.Text;
                        try { _sessionStore.SaveSession(session); } catch { }
                    }

                    break;
            }
        }

        var turnLinkedPath = UseLinkedFolder ? session.LinkedFolderPath : null;
        _agentTools!.SetTurnLinkedPath(turnLinkedPath);
        _agentTools.BeginTurn(pinSnapshot, turnMediaDir, onLog);
        AgentTurnResult result;
        OfficeTurnSummary summary;
        Exception? turnFailure = null;
        try
        {
            result = await _agent!.RunTurnAsync(request, OnEvent, cancellationToken);
            LastAgentTurn = result;
            if (catalogToSend is not null && nextCatalogHash is not null)
            {
                _lastInjectedCatalogSessionId = session.AgyConversationId;
                _lastInjectedToolCatalogHash = nextCatalogHash;
            }

            if (notesToSend is not null && !string.IsNullOrWhiteSpace(sessionNotes))
            {
                _lastInjectedNotesKey = $"{session.AgyConversationId}|{sessionNotes.GetHashCode()}";
            }
        }
        catch (Exception ex)
        {
            turnFailure = ex;
            throw;
        }
        finally
        {
            summary = _agentTools.EndTurn();
            LastAgentToolCalls = summary.ToolCalls;
            _lastTurnUndoSteps = Math.Max(1, summary.EditCount);
            _lastTurnOfficeEdits = summary.EditCount;
            _lastTurnFiles = summary.Files is { Count: > 0 } ? summary.Files : null;
            _lastTurnLinkedPath = turnLinkedPath;
            onStatus?.Invoke(string.Empty);

            if (turnFailure is not null && turnFailure is not AgentUnavailableException)
            {
                turnSw.Stop();
                SafeLog(onLog, new ExecutionLogEntry(
                    ExecutionLogSanitizer.NextStepId("turn"),
                    ExecutionLogSanitizer.NowUtc(),
                    turnFailure is OperationCanceledException ? ExecutionLogLevel.Warn : ExecutionLogLevel.Error,
                    ExecutionLogCategory.Turn,
                    "turn",
                    turnFailure is OperationCanceledException ? "Đã dừng lượt theo yêu cầu." : "Lượt xử lý gặp lỗi",
                    DurationMs: turnSw.ElapsedMilliseconds,
                    OutputDetail: ExecutionLogSanitizer.SanitizeDetail(
                        $"{turnFailure.GetType().Name}: {turnFailure.Message}",
                        ExecutionLogSanitizer.MaxOutputChars)));
            }
        }

        turnSw.Stop();
        var usageLine = result.Usage is { } u
            ? $"Tokens: in={u.InputTokens:N0}, out={u.OutputTokens:N0}, cached={u.CachedReadTokens:N0}, thought={u.ThoughtTokens:N0}, total={u.TotalTokens:N0}"
            : string.Empty;
        var completeOutput = string.IsNullOrEmpty(usageLine)
            ? $"StopReason: {result.StopReason}\nSessionId: {result.SessionId}"
            : $"StopReason: {result.StopReason}\nSessionId: {result.SessionId}\n{usageLine}";

        SafeLog(onLog, new ExecutionLogEntry(
            ExecutionLogSanitizer.NextStepId("turn"),
            ExecutionLogSanitizer.NowUtc(),
            ExecutionLogLevel.Success,
            ExecutionLogCategory.Turn,
            "turn",
            $"Hoàn tất lượt · {summary.ToolCalls.Count} bước công cụ · {summary.EditCount} lần sửa",
            DurationMs: turnSw.ElapsedMilliseconds,
            OutputDetail: completeOutput));

        var answer = result.Text.Trim();
        var explanation = answer.Length > 0
            ? answer
            : summary.EditCount > 0 ? "Đã sửa tài liệu." : "AI không trả lời gì.";
        var autoApplied = summary.EditCount > 0 || summary.Files is { Count: > 0 };
        var appliedAction = !autoApplied
            ? null
            : summary.LastAction is "replace" or "insert" && summary.EditCount == 1 ? summary.LastAction : "script";

        session.Messages.Add(new ChatMessage("user", userInstruction, DateTimeOffset.UtcNow, pinSnapshot?.Text, messageImages));
        session.Messages.Add(new ChatMessage("assistant", answer, DateTimeOffset.UtcNow));

        // Working memory: the app logs every turn into the notes' changelog itself (no agent tokens spent), and checks
        // that a turn which read outside sources recorded what it found.
        var notesAfterTurn = AppendTurnLog(session.Id, userInstruction, answer, summary);
        var titles = toolTitles.ToArray();
        var readOutsideSources = titles.Any(IsOutsideSourceTool);
        var wroteNotes = titles.Any(t => t.Contains("office_update_session_notes", StringComparison.OrdinalIgnoreCase));
        if (readOutsideSources && !wroteNotes)
        {
            _pendingNotesReminderSessionId = session.Id;
            _pendingNotesReminder =
                "Lượt trước đã đọc/phân tích nguồn ngoài (file, web, Python, ảnh...) nhưng CHƯA ghi điểm chính vào ghi chú. " +
                "Trong lượt này hãy gọi office_update_session_notes(section=\"sources\") ghi lại những gì đã chắt lọc (cùng rules nếu có góp ý), rồi mới làm tiếp.";
        }
        else if (notesReminder is not null || wroteNotes)
        {
            _pendingNotesReminderSessionId = null;
            _pendingNotesReminder = null;
        }

        // The agent saw the notes it wrote itself, and the turn log repeats what this conversation already holds:
        // neither is a reason to re-send the notes on the next turn of the same conversation.
        if (!string.IsNullOrWhiteSpace(notesAfterTurn) && !string.IsNullOrWhiteSpace(session.AgyConversationId) &&
            (string.IsNullOrWhiteSpace(sessionNotes) || notesToSend is not null ||
             string.Equals(_lastInjectedNotesKey, $"{session.AgyConversationId}|{sessionNotes.GetHashCode()}", StringComparison.Ordinal)))
        {
            _lastInjectedNotesKey = $"{session.AgyConversationId}|{notesAfterTurn.GetHashCode()}";
        }

        var perCallContext = EstimateContextPerModelCall(result.Usage, agentToolSteps);
        var pendingNotes = string.Equals(_pendingNotesReminderSessionId, session.Id, StringComparison.Ordinal);
        if (_settings.AgentContextCompactTokens > 0 && perCallContext > _settings.AgentContextCompactTokens && pendingNotes && !_compactionDeferred)
        {
            _compactionDeferred = true;
            SafeLog(onLog, new ExecutionLogEntry(
                ExecutionLogSanitizer.NextStepId("turn"),
                ExecutionLogSanitizer.NowUtc(),
                ExecutionLogLevel.Info,
                ExecutionLogCategory.Turn,
                "turn",
                $"Hoãn thu gọn lịch sử một lượt (~{perCallContext:N0} token/bước): AI cần ghi kết quả phân tích vào ghi chú trước"));
        }
        else if (_settings.AgentContextCompactTokens > 0 && perCallContext > _settings.AgentContextCompactTokens)
        {
            _compactionDeferred = false;
            // The next request starts a fresh agy conversation with a recap (see freshConversation above).
            session.AgyConversationId = null;
            SafeLog(onLog, new ExecutionLogEntry(
                ExecutionLogSanitizer.NextStepId("turn"),
                ExecutionLogSanitizer.NowUtc(),
                ExecutionLogLevel.Info,
                ExecutionLogCategory.Turn,
                "turn",
                $"Thu gọn lịch sử: ngữ cảnh ~{perCallContext:N0} token/bước > {_settings.AgentContextCompactTokens:N0} → lượt sau mở hội thoại agy mới kèm tóm tắt"));
        }

        _sessionStore.SaveSession(session);

        if (autoApplied && CurrentPin is not null && CurrentPin.PinId == pinSnapshot?.PinId)
        {
            await UnpinAsync();
        }

        return new SendMessageResult(answer, explanation, autoApplied, appliedAction);
    }

    /// <summary>
    /// One changelog line per turn, written by the app so the notes always hold the session's progress
    /// (what was asked, what was done) even after history compaction drops the conversation.
    /// </summary>
    private string AppendTurnLog(string sessionId, string userInstruction, string answer, OfficeTurnSummary summary)
    {
        static string Clip(string text, int max)
        {
            var flat = string.Join(' ', (text ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            return flat.Length <= max ? flat : flat[..max].TrimEnd() + "…";
        }

        try
        {
            var done = new List<string>();
            if (summary.EditCount > 0) done.Add($"{summary.EditCount} lần sửa");
            if (summary.Files is { Count: > 0 } files) done.Add($"{files.Count} thay đổi file");
            var entry = $"YC: {Clip(userInstruction, 160)} → {(answer.Length > 0 ? Clip(answer, 220) : "(không trả lời)")}" +
                        (done.Count > 0 ? $" ({string.Join(", ", done)})" : string.Empty);
            var updated = _sessionStore.WriteSessionNotes(sessionId, entry, "changelog");
            _agentTools?.NotifySessionNotesUpdated(sessionId, updated);
            return updated;
        }
        catch
        {
            return _sessionStore.ReadSessionNotes(sessionId);
        }
    }

    /// <summary>Tools that bring information from outside the open document (their findings belong in the notes).</summary>
    internal static bool IsOutsideSourceTool(string? title)
    {
        if (string.IsNullOrWhiteSpace(title))
        {
            return false;
        }

        if (title.Contains("office_fs_read", StringComparison.OrdinalIgnoreCase) ||
            title.Contains("office_run_python", StringComparison.OrdinalIgnoreCase) ||
            title.Contains("office_run_shell", StringComparison.OrdinalIgnoreCase) ||
            title.Contains("office_inspect_visual", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        // agy's own tools: web search / page fetch / reading files.
        if (IsOfficeMcpToolTitle(title) || title.Contains("office_", StringComparison.OrdinalIgnoreCase) ||
            title.Contains("SKILL.md", StringComparison.OrdinalIgnoreCase) ||
            title.Contains("GEMINI.md", StringComparison.OrdinalIgnoreCase) ||
            title.Contains(".agents", StringComparison.OrdinalIgnoreCase))
        {
            return false; // the add-in's own skills/rules are not outside sources
        }

        return title.Contains("search", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("fetch", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("url", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("http", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("view_file", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("read", StringComparison.OrdinalIgnoreCase);
    }

    internal static bool IsOfficeMcpToolTitle(string? title)
    {
        if (string.IsNullOrWhiteSpace(title))
        {
            return false;
        }

        return title.Contains("office_read_document", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_query", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_run_script", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_edit_text", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_inspect_visual", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_search_saved_tools", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_run_saved_tool", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_save_reusable_tool", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_read_session_notes", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_update_session_notes", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_fs_", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_run_python", StringComparison.OrdinalIgnoreCase) ||
               title.Contains("office_run_shell", StringComparison.OrdinalIgnoreCase);
    }

    private static void SafeLog(Action<ExecutionLogEntry>? onLog, ExecutionLogEntry entry)
    {
        try
        {
            onLog?.Invoke(entry);
        }
        catch
        {
            // Logging errors must never break the chat turn.
        }
    }

    /// <summary>Plain-language status for a tool the agent started.</summary>
    internal static string DescribeTool(string title)
    {
        if (title.Contains("office_run_saved_tool", StringComparison.OrdinalIgnoreCase)) return "Đang chạy công cụ đã lưu…";
        if (title.Contains("office_search_saved_tools", StringComparison.OrdinalIgnoreCase)) return "Đang tìm trong kho công cụ…";
        if (title.Contains("office_save_reusable_tool", StringComparison.OrdinalIgnoreCase)) return "Đang lưu công cụ tái sử dụng…";
        if (title.Contains("office_read_session_notes", StringComparison.OrdinalIgnoreCase)) return "Đang đọc ghi chú phiên…";
        if (title.Contains("office_update_session_notes", StringComparison.OrdinalIgnoreCase)) return "Đang cập nhật ghi chú phiên…";
        if (title.Contains("office_read_document", StringComparison.OrdinalIgnoreCase)) return "Đang đọc tài liệu…";
        if (title.Contains("office_query", StringComparison.OrdinalIgnoreCase)) return "Đang tra cứu dữ liệu trong tài liệu…";
        if (title.Contains("office_inspect_visual", StringComparison.OrdinalIgnoreCase)) return "Đang xem hình ảnh trong tài liệu…";
        if (title.Contains("office_run_script", StringComparison.OrdinalIgnoreCase)) return "Đang sửa tài liệu…";
        if (title.Contains("office_edit_text", StringComparison.OrdinalIgnoreCase)) return "Đang ghi nội dung vào tài liệu…";
        if (title.Contains("office_run_python", StringComparison.OrdinalIgnoreCase)) return "Đang chạy Python…";
        if (title.Contains("office_run_shell", StringComparison.OrdinalIgnoreCase)) return "Đang chạy lệnh…";
        if (title.Contains("office_fs_read", StringComparison.OrdinalIgnoreCase)) return "Đang đọc file trong thư mục liên kết…";
        if (title.Contains("office_fs_", StringComparison.OrdinalIgnoreCase)) return "Đang thao tác file trong thư mục liên kết…";
        var shortTitle = title.Replace('\n', ' ').Trim();
        return $"Đang dùng công cụ: {(shortTitle.Length > 70 ? shortTitle[..70] + "…" : shortTitle)}";
    }

    private static IReadOnlyList<OfficeImagePayload> CollectTurnImages(
        PinnedSelection? pin,
        IReadOnlyList<OfficeImagePayload>? attachedImages)
    {
        var images = new List<OfficeImagePayload>();
        if (pin?.Images is { Count: > 0 })
        {
            foreach (var img in pin.Images)
            {
                if (images.Count >= MaxTurnImages) break;
                if (!string.IsNullOrWhiteSpace(img.Base64Data))
                {
                    images.Add(img);
                }
            }
        }

        if (attachedImages is { Count: > 0 })
        {
            foreach (var img in attachedImages)
            {
                if (images.Count >= MaxTurnImages) break;
                if (!string.IsNullOrWhiteSpace(img.Base64Data))
                {
                    images.Add(img);
                }
            }
        }

        return images;
    }

    private static IReadOnlyList<ChatImageAttachmentSummary>? BuildPersistedImageSummaries(
        IReadOnlyList<OfficeImagePayload> turnImages,
        IReadOnlyList<ChatImageAttachmentSummary>? providedSummaries)
    {
        if (providedSummaries is { Count: > 0 })
        {
            return providedSummaries.ToList();
        }

        if (turnImages.Count == 0)
        {
            return null;
        }

        return turnImages
            .Select(i => new ChatImageAttachmentSummary(i.Label, i.MimeType, null, i.Width, i.Height))
            .ToList();
    }

    internal static (string TurnMediaDirectory, IReadOnlyDictionary<string, string>? FallbackRelativePaths) StageTurnMedia(
        string workspaceDirectory,
        IReadOnlyList<OfficeImagePayload> images)
    {
        var mediaRoot = Path.Combine(workspaceDirectory, ".media");
        CleanupExpiredTurnMedia(mediaRoot);
        var turnDir = Path.Combine(mediaRoot, Guid.NewGuid().ToString("N")[..12]);
        if (images.Count == 0)
        {
            return (turnDir, null);
        }

        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        try
        {
            Directory.CreateDirectory(turnDir);
            for (var i = 0; i < images.Count; i++)
            {
                var img = images[i];
                byte[] bytes;
                try
                {
                    bytes = Convert.FromBase64String(img.Base64Data);
                }
                catch
                {
                    continue;
                }

                var ext = (img.MimeType ?? string.Empty).ToLowerInvariant() switch
                {
                    "image/jpeg" or "image/jpg" => ".jpg",
                    "image/webp" => ".webp",
                    "image/gif" => ".gif",
                    "image/bmp" => ".bmp",
                    _ => ".png"
                };
                var safeStem = new string((img.Id ?? "img").Select(c => char.IsLetterOrDigit(c) || c == '_' || c == '-' ? c : '_').ToArray()).Trim('_');
                if (safeStem.Length == 0) safeStem = "img";
                if (safeStem.Length > 36) safeStem = safeStem[..36];

                var fileName = $"img_{i + 1}_{safeStem}{ext}";
                var fullPath = Path.Combine(turnDir, fileName);
                File.WriteAllBytes(fullPath, bytes);
                var idKey = string.IsNullOrEmpty(img.Id) ? safeStem : img.Id;
                map[idKey] = Path.GetRelativePath(workspaceDirectory, fullPath).Replace('\\', '/');
            }
        }
        catch
        {
            // Best effort staging; ACP inline images still work even if workspace media staging fails.
        }

        return (turnDir, map.Count > 0 ? map : null);
    }

    private static void CleanupExpiredTurnMedia(string mediaRoot)
    {
        try
        {
            if (!Directory.Exists(mediaRoot))
            {
                return;
            }

            var cutoff = DateTime.UtcNow - MediaRetentionAge;
            foreach (var dir in Directory.EnumerateDirectories(mediaRoot))
            {
                try
                {
                    if (Directory.GetLastWriteTimeUtc(dir) < cutoff)
                    {
                        Directory.Delete(dir, recursive: true);
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    /// <summary>
    /// Average context sent per model call in the last turn: every tool step is one more model call that re-sends
    /// the whole conversation, so (input + cached) / (steps + 1) approximates the conversation size.
    /// </summary>
    internal static long EstimateContextPerModelCall(AgentUsage? usage, int toolSteps)
    {
        if (usage is null)
        {
            return 0;
        }

        var sent = Math.Max(0, usage.InputTokens) + Math.Max(0, usage.CachedReadTokens);
        return sent / Math.Max(1, toolSteps + 1);
    }
}
