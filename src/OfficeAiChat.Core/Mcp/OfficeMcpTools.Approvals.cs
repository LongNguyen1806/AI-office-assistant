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

public sealed partial class OfficeMcpTools
{
    /// <summary>
    /// Asks the user about content that would make Office reach outside the document (a WEBSERVICE formula, an
    /// INCLUDETEXT field...). Null (no chat UI) means such content is refused.
    /// </summary>
    public Func<ActiveContentFinding, CancellationToken, Task<ActiveContentDecision>>? ContentApprover { get; set; }

    private const int MaxApprovalsPerCall = 5;

    /// <summary>
    /// The user clicked or typed into Office while a script was writing (Office was busy, so nothing happened then);
    /// those actions were dropped rather than replayed into the changed document. Tell the user in the pane.
    /// </summary>
    private void ReportDiscardedUserInput(int count)
    {
        if (count <= 0)
        {
            return;
        }

        EmitLog(new ExecutionLogEntry(
            ExecutionLogSanitizer.NextStepId("input"),
            ExecutionLogSanitizer.NowUtc(),
            ExecutionLogLevel.Warn,
            ExecutionLogCategory.Mcp,
            InputDiscardedLogName,
            $"Đã bỏ qua {count} lần bấm/gõ của bạn trong lúc AI đang ghi vào tài liệu (để không áp nhầm vào nội dung vừa thay đổi).",
            DurationMs: null));
    }

    private async Task<ScriptExecutionResult> ExecuteWithContentApprovalAsync(Func<Task<ScriptExecutionResult>> run, CancellationToken ct)
    {
        var grants = new List<IDisposable>();
        var decisions = new List<string>();
        try
        {
            for (var attempt = 0; ; attempt++)
            {
                ActiveContentGate.ClearPending();
                OriginalDataGate.ClearPending();
                var result = await run().ConfigureAwait(false);
                ReportDiscardedUserInput(result.DiscardedUserInput);

                // The script stopped before changing original data (the document is unchanged): ask, then run again.
                var original = result.Success ? null : OriginalDataGate.TakePending();
                if (original is not null)
                {
                    if (attempt >= MaxApprovalsPerCall || !await AskOriginalDataApprovalAsync(original, ct).ConfigureAwait(false))
                    {
                        return new ScriptExecutionResult(false, OriginalDataDeniedMessage(original));
                    }

                    grants.Add(OriginalDataGate.Grant());
                    decisions.Add($"[Người dùng đã DUYỆT {original.Action} ({original.Where})]");
                    continue;
                }

                var pending = result.Success ? null : ActiveContentGate.TakePending();
                if (pending is null)
                {
                    return decisions.Count == 0 || !result.Success
                        ? result
                        : result with { Output = string.Join("\n", decisions) + (string.IsNullOrWhiteSpace(result.Output) ? string.Empty : "\n" + result.Output) };
                }

                if (attempt >= MaxApprovalsPerCall)
                {
                    return result;
                }

                var decision = await AskContentApprovalAsync(pending, ct).ConfigureAwait(false);
                if (decision == ActiveContentDecision.Deny)
                {
                    return new ScriptExecutionResult(false, DeniedMessage(pending));
                }

                grants.Add(ActiveContentGate.Grant(pending, decision));
                decisions.Add(decision == ActiveContentDecision.Allow
                    ? $"[Người dùng đã CHO PHÉP ghi: {ActiveContentGate.Shorten(pending.Content)}]"
                    : $"[Người dùng chọn GHI DẠNG CHỮ (không chạy): {ActiveContentGate.Shorten(pending.Content)}]");
            }
        }
        finally
        {
            foreach (var grant in grants)
            {
                grant.Dispose();
            }
        }
    }

    /// <summary>Tab/line separated cell text with every cell equal to <paramref name="content"/> made literal ('...).</summary>
    private static string PrefixMatchingCells(string text, string content)
    {
        var target = content.Trim();
        var lines = text.Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            var cells = lines[i].Split('\t');
            for (var c = 0; c < cells.Length; c++)
            {
                if (cells[c].Trim('\r').Trim() == target)
                {
                    cells[c] = "'" + cells[c].TrimStart();
                }
            }

            lines[i] = string.Join('\t', cells);
        }

        return string.Join('\n', lines);
    }

    /// <summary>
    /// Asks the user before the AI changes the document's original data (values, formulas, formatting, sheets...).
    /// Null (no chat UI) or no answer in time means no.
    /// </summary>
    public Func<OriginalDataFinding, CancellationToken, Task<bool>>? OriginalDataApprover { get; set; }

    private static string OriginalDataDeniedMessage(OriginalDataFinding finding) =>
        $"Người dùng KHÔNG duyệt {finding.Action} ({finding.Where}). Tài liệu chưa bị thay đổi. Không sửa dữ liệu gốc đó bằng cách khác; " +
        "nếu cần, ghi kết quả vào vùng trống hoặc sheet/slide mới, hoặc hỏi người dùng.";

    private async Task<bool> AskOriginalDataApprovalAsync(OriginalDataFinding finding, CancellationToken ct)
    {
        var approver = OriginalDataApprover;
        var stepId = ExecutionLogSanitizer.NextStepId("approval");
        var detail = ExecutionLogSanitizer.SanitizeDetail($"{finding.Action} — {finding.Where}\n{finding.Detail}", ExecutionLogSanitizer.MaxInputChars);
        EmitLog(new ExecutionLogEntry(
            stepId, ExecutionLogSanitizer.NowUtc(), ExecutionLogLevel.Running, ExecutionLogCategory.Mcp,
            "original_data_approval", "Chờ người dùng duyệt sửa dữ liệu gốc", DurationMs: null, InputDetail: detail));

        var sw = Stopwatch.StartNew();
        var approved = false;
        var outcome = "Không duyệt";
        if (approver is null)
        {
            outcome = "Không có khung chat để hỏi — không duyệt";
        }
        else
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(ContentApprovalTimeout);
            try
            {
                approved = await approver(finding, timeout.Token).ConfigureAwait(false);
                outcome = approved ? "Duyệt" : "Không duyệt";
            }
            catch (OperationCanceledException)
            {
                outcome = ct.IsCancellationRequested ? "Lượt bị dừng — không duyệt" : "Hết thời gian chờ — không duyệt";
            }
        }

        EmitLog(new ExecutionLogEntry(
            stepId, ExecutionLogSanitizer.NowUtc(), ExecutionLogLevel.Info, ExecutionLogCategory.Mcp,
            "original_data_approval", "Người dùng: " + outcome, DurationMs: sw.ElapsedMilliseconds, InputDetail: detail));
        return approved;
    }

    private static string DeniedMessage(ActiveContentFinding finding) =>
        $"Người dùng KHÔNG cho phép ghi nội dung này ({finding.Reason}): {ActiveContentGate.Shorten(finding.Content)}. " +
        "Tài liệu đã được khôi phục. Không tìm cách khác để ghi nội dung đó; hãy báo người dùng và làm phần việc còn lại nếu có.";

    private async Task<ActiveContentDecision> AskContentApprovalAsync(ActiveContentFinding finding, CancellationToken ct)
    {
        var approver = ContentApprover;
        var stepId = ExecutionLogSanitizer.NextStepId("approval");
        var detail = ExecutionLogSanitizer.SanitizeDetail(
            $"{finding.Reason}\n{finding.Content}" + (finding.Destination is null ? string.Empty : $"\nĐích: {finding.Destination}"),
            ExecutionLogSanitizer.MaxInputChars);
        EmitLog(new ExecutionLogEntry(
            stepId, ExecutionLogSanitizer.NowUtc(), ExecutionLogLevel.Running, ExecutionLogCategory.Mcp,
            "content_approval", "Chờ người dùng xác nhận nội dung truy cập bên ngoài", DurationMs: null, InputDetail: detail));

        var sw = Stopwatch.StartNew();
        var decision = ActiveContentDecision.Deny;
        var outcome = "Từ chối";
        if (approver is null)
        {
            outcome = "Không có khung chat để hỏi — từ chối";
        }
        else
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(ContentApprovalTimeout);
            try
            {
                decision = await approver(finding, timeout.Token).ConfigureAwait(false);
                outcome = decision switch
                {
                    ActiveContentDecision.Allow => "Cho phép lần này",
                    ActiveContentDecision.AsText => "Ghi dạng chữ",
                    _ => "Từ chối"
                };
            }
            catch (OperationCanceledException)
            {
                outcome = ct.IsCancellationRequested ? "Lượt bị dừng — từ chối" : "Hết thời gian chờ — từ chối";
            }
        }

        EmitLog(new ExecutionLogEntry(
            stepId, ExecutionLogSanitizer.NowUtc(), ExecutionLogLevel.Info, ExecutionLogCategory.Mcp,
            "content_approval", "Người dùng: " + outcome, DurationMs: sw.ElapsedMilliseconds, InputDetail: detail));
        return decision;
    }
}
