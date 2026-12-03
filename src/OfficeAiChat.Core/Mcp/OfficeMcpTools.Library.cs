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
    private McpToolResult HandleSearchSavedTools(JsonObject args)
    {
        var query = Arg(args, "query");
        var kind = Arg(args, "kind");
        int maxResults = 10;
        if (TryParseOptionalInt(args["max_results"], out var parsedMax))
        {
            maxResults = Math.Clamp(parsedMax, 1, 25);
        }

        var matches = _toolLibrary!.SearchTools(
            _adapter.AppType,
            query,
            string.IsNullOrWhiteSpace(kind) ? null : kind,
            includeDisabled: false,
            maxResults: maxResults);

        if (matches.Count == 0)
        {
            return new McpToolResult("Không tìm thấy công cụ đã lưu nào khớp với từ khóa trên.");
        }

        var dto = matches.Select(m => new
        {
            tool_id = m.ToolId,
            name = m.Name,
            kind = m.Kind,
            status = m.Status,
            version = m.Version,
            success_count = m.SuccessCount,
            description = m.Description,
            reuse_rationale = m.ReuseRationale,
            parameters_schema = m.ParametersSchema,
            sample_args = m.SampleArgs,
            based_on = m.BasedOnToolId,
            related_tools = m.RelatedToolIds
        });

        var json = JsonSerializer.Serialize(dto, CompactJsonOptions);
        return new McpToolResult(PromptBuilder.WrapUntrusted("ket_qua_tim_cong_cu", Limit(json)));
    }

    private async Task<McpToolResult> HandleRunSavedToolAsync(JsonObject args, CancellationToken ct = default)
    {
        var toolId = Arg(args, "tool_id").Trim();
        if (string.IsNullOrWhiteSpace(toolId))
        {
            return new McpToolResult("Thiếu tool_id.", IsError: true);
        }

        var loaded = _toolLibrary!.LoadForExecution(_adapter.AppType, toolId);
        if (!loaded.Ok || loaded.Metadata is null)
        {
            return new McpToolResult(loaded.ErrorMessage ?? "Không nạp được công cụ đã lưu.", IsError: true);
        }

        if (!TryParseSafeArgsObject(args["args"], out var parsedArgs, out var argsError))
        {
            return new McpToolResult(argsError ?? "Tham số args không hợp lệ.", IsError: true);
        }

        var meta = loaded.Metadata;
        if (string.Equals(meta.Kind, ToolExecutionKind.PythonScript, StringComparison.Ordinal))
        {
            var (pyResult, pyOk) = await ExecuteSandboxAsync(SandboxKind.Python, loaded.Code, parsedArgs, 300, ct).ConfigureAwait(false);
            var pyUpdated = _toolLibrary.RecordRunOutcome(_adapter.AppType, meta.ToolId, pyOk);
            var head = pyOk
                ? $"Đã chạy công cụ Python '{meta.Name}' ({meta.ToolId} | {pyUpdated?.Status ?? meta.Status} | success={pyUpdated?.SuccessCount ?? meta.SuccessCount})."
                : $"Công cụ Python '{meta.ToolId}' lỗi (sửa: office_get_saved_tool → sửa → office_run_python → lưu phiên bản mới):";
            var next = pyOk && meta.RelatedToolIds is { Count: > 0 } ? $"\nDùng kèm: {string.Join(", ", meta.RelatedToolIds)}." : string.Empty;
            return pyResult with { Text = head + "\n" + pyResult.Text + next };
        }

        var pinId = CurrentPinId();
        ScriptExecutionResult result;
        if (string.Equals(meta.Kind, ToolExecutionKind.ReadQuery, StringComparison.Ordinal))
        {
            result = await ExecuteWithContentApprovalAsync(
                () => parsedArgs is { Count: > 0 }
                    ? _adapter.ExecuteOfficeQueryAsync(loaded.Code, pinId, parsedArgs)
                    : _adapter.ExecuteOfficeQueryAsync(loaded.Code, pinId),
                ct).ConfigureAwait(false);
        }
        else
        {
            result = await ExecuteWithContentApprovalAsync(
                () => parsedArgs is { Count: > 0 }
                    ? _adapter.ExecuteOfficeScriptAsync(loaded.Code, pinId, parsedArgs)
                    : _adapter.ExecuteOfficeScriptAsync(loaded.Code, pinId),
                ct).ConfigureAwait(false);
        }

        var updated = _toolLibrary.RecordRunOutcome(_adapter.AppType, meta.ToolId, result.Success);
        var status = updated?.Status ?? meta.Status;
        var successCount = updated?.SuccessCount ?? meta.SuccessCount;

        if (!result.Success)
        {
            var errPrefix = string.Equals(meta.Kind, ToolExecutionKind.WriteScript, StringComparison.Ordinal)
                ? $"Công cụ '{meta.ToolId}' lỗi, tài liệu đã được khôi phục: "
                : $"Công cụ '{meta.ToolId}' lỗi khi truy vấn: ";
            return new McpToolResult(errPrefix + result.ErrorMessage, IsError: true);
        }

        if (string.Equals(meta.Kind, ToolExecutionKind.WriteScript, StringComparison.Ordinal))
        {
            RecordEdit("saved_tool", result.Output);
        }

        var wrapped = string.IsNullOrWhiteSpace(result.Output)
            ? "(không có kết quả in ra)"
            : PromptBuilder.WrapUntrusted("ket_qua_cong_cu", Limit(result.Output));
        return new McpToolResult($"Đã chạy công cụ '{meta.Name}' ({meta.ToolId} | {status} | success={successCount}).\n{wrapped}");
    }

    private McpToolResult HandleSaveReusableTool(JsonObject args)
    {
        var name = Arg(args, "name").Trim();
        var description = Arg(args, "description").Trim();
        var kind = ToolExecutionKind.Normalize(Arg(args, "kind"));
        var code = Arg(args, "code");
        var rationale = Arg(args, "reuse_rationale").Trim();
        var sourceExecutionId = Arg(args, "source_execution_id").Trim();
        var rawToolId = Arg(args, "tool_id").Trim();

        if (string.IsNullOrWhiteSpace(sourceExecutionId) || TryGetRecordedExecution(sourceExecutionId) is not { } execution)
        {
            return new McpToolResult(
                $"source_execution_id '{sourceExecutionId}' không hợp lệ hoặc không thuộc lượt chạy thành công trong phiên hiện tại.",
                IsError: true);
        }

        // The kind follows what actually ran: Python code is never stored as a C# tool or the other way round.
        var ranPython = execution.Kind == ToolExecutionKind.PythonScript;
        if (ranPython != (kind == ToolExecutionKind.PythonScript))
        {
            return new McpToolResult(
                $"kind '{kind}' không khớp với lần chạy {sourceExecutionId} ({execution.Kind}).",
                IsError: true);
        }

        // Only code that has run successfully is saved, so a saved tool is known to work.
        if (!string.Equals(NormalizeCode(code), NormalizeCode(execution.Code), StringComparison.Ordinal))
        {
            return new McpToolResult(
                $"Code lưu khác code đã chạy ở {sourceExecutionId}. Chạy đúng bản code này (đã tham số hóa) cho thành công trước, rồi lưu với execution_id mới.",
                IsError: true);
        }

        if (ranPython && PythonCodeHeuristics.LooksLikeTypedData(code))
        {
            return new McpToolResult(
                "Không lưu: code chứa số liệu gõ tay (không đọc file nguồn nào), lần sau dùng lại sẽ ghi lại đúng số liệu cũ. " +
                "Viết lại để trích từ file nguồn (tên file qua ARGS), chạy thành công rồi lưu.",
                IsError: true);
        }

        if (!ranPython)
        {
            var security = OfficeScriptSecurityValidator.Validate(code);
            if (!security.IsValid)
            {
                return new McpToolResult("Code công cụ không đạt kiểm tra an toàn: " + security.ErrorMessage, IsError: true);
            }
        }

        var basedOn = Arg(args, "based_on").Trim();
        if (basedOn.Length > 0 && _toolLibrary!.GetToolDetails(_adapter.AppType, basedOn) is null)
        {
            return new McpToolResult($"based_on '{basedOn}' không có trong kho.", IsError: true);
        }

        var related = ParseStringList(args["related_tools"]);
        var unknown = related.Where(id => _toolLibrary!.GetToolDetails(_adapter.AppType, id) is null).ToList();
        if (unknown.Count > 0)
        {
            return new McpToolResult($"related_tools có tool_id không tồn tại: {string.Join(", ", unknown)}. Lưu công cụ đó trước.", IsError: true);
        }

        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(rationale))
        {
            return new McpToolResult("Cần nhập đầy đủ name và reuse_rationale trước khi lưu công cụ.", IsError: true);
        }

        if (!TryParseSafeArgsObject(args["sample_args"], out var sampleArgs, out var sampleError))
        {
            return new McpToolResult(sampleError ?? "sample_args không hợp lệ.", IsError: true);
        }

        var tags = ParseStringList(args["tags"]);
        var paramSchema = ParseParameterSchema(args["parameters_schema"]);

        var saved = _toolLibrary!.SaveTool(_adapter.AppType, new SaveToolRequest
        {
            ToolId = string.IsNullOrWhiteSpace(rawToolId) ? null : rawToolId,
            Name = name,
            Description = description,
            Kind = kind,
            Code = code,
            ReuseRationale = rationale,
            SourceExecutionId = sourceExecutionId,
            Tags = tags,
            ParametersSchema = paramSchema,
            SampleArgs = sampleArgs ?? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase),
            SavedByUser = false,
            BasedOnToolId = basedOn.Length > 0 ? basedOn : null,
            RelatedToolIds = related
        });

        // A link goes both ways: the related tool also points back at the one just saved.
        foreach (var id in related)
        {
            _toolLibrary.AddRelatedTool(_adapter.AppType, id, saved.ToolId);
        }

        return new McpToolResult(
            $"Đã lưu công cụ tái sử dụng '{saved.Name}' (tool_id: {saved.ToolId}, {saved.Kind}, status: {saved.Status}, v{saved.Version})." +
            (related.Count > 0 ? $" Dùng kèm: {string.Join(", ", related)}." : string.Empty));
    }

    private McpToolResult HandleGetSavedTool(JsonObject args)
    {
        var toolId = Arg(args, "tool_id").Trim();
        int? version = TryParseOptionalInt(args["version"], out var v) ? v : null;
        var details = _toolLibrary!.GetToolDetails(_adapter.AppType, toolId, version);
        if (details is null)
        {
            return new McpToolResult(
                version is null ? $"Không có công cụ '{toolId}' trong kho." : $"Không có phiên bản v{version} của '{toolId}'.",
                IsError: true);
        }

        var m = details.Metadata;
        var header = JsonSerializer.Serialize(new
        {
            tool_id = m.ToolId,
            name = m.Name,
            kind = m.Kind,
            version = m.Version,
            status = m.Status,
            description = m.Description,
            parameters_schema = m.ParametersSchema,
            sample_args = m.SampleArgs,
            based_on = m.BasedOnToolId,
            related_tools = m.RelatedToolIds,
            older_versions = details.Versions,
            integrity_ok = details.IntegrityValid
        }, CompactJsonOptions);

        var language = m.Kind == ToolExecutionKind.PythonScript ? "python" : "csharp";
        return new McpToolResult(PromptBuilder.WrapUntrusted("cong_cu_da_luu", Limit($"{header}\n```{language}\n{details.Code}\n```")));
    }

    private static string NormalizeCode(string? code) => (code ?? string.Empty).Replace("\r\n", "\n").Trim();

    private McpToolResult HandleReadSessionNotes()
    {
        var sid = _activeSessionIdProvider?.Invoke();
        if (string.IsNullOrWhiteSpace(sid))
        {
            return new McpToolResult("Không xác định được phiên chat hiện tại.", IsError: true);
        }

        var notes = _sessionStore!.ReadSessionNotes(sid);
        if (string.IsNullOrWhiteSpace(notes))
        {
            return new McpToolResult("(Phiên hiện tại chưa có ghi chú nào. Dùng office_update_session_notes khi cần lưu quy tắc/ràng buộc của tài liệu.)");
        }

        return new McpToolResult(PromptBuilder.WrapUntrusted("ghi_chu_phien", Limit(notes)));
    }

    private McpToolResult HandleUpdateSessionNotes(string content, string section, bool replace = false)
    {
        var sid = _activeSessionIdProvider?.Invoke();
        if (string.IsNullOrWhiteSpace(sid))
        {
            return new McpToolResult("Không xác định được phiên chat hiện tại.", IsError: true);
        }

        try
        {
            var isFull = string.Equals(section, "full", StringComparison.OrdinalIgnoreCase);
            var updated = _sessionStore!.WriteSessionNotes(sid, content, section, replaceSection: replace || isFull);
            NotifySessionNotesUpdated(sid, updated);

            return new McpToolResult(string.IsNullOrWhiteSpace(updated)
                ? "Đã xóa ghi chú phiên hiện tại."
                : $"Đã cập nhật ghi chú phiên (mục '{section}', {(replace || isFull ? "viết lại" : "thêm")}, {updated.Length:N0}/{Sessions.SessionManager.MaxSessionNotesChars:N0} ký tự).");
        }
        catch (ArgumentException ex)
        {
            return new McpToolResult(ex.Message, IsError: true);
        }
    }

    /// <summary>One window of a text file, with where it sits in the file and the offset to read next.</summary>
    internal static string SliceFileText(string text, int offset, int maxChars)
    {
        if (offset >= text.Length)
        {
            return $"(offset {offset:N0} đã vượt cuối file — file có {text.Length:N0} ký tự.)";
        }

        var end = Math.Min(text.Length, offset + maxChars);
        var part = text[offset..end];
        if (offset == 0 && end == text.Length)
        {
            return part;
        }

        var header = $"(ký tự {offset:N0}–{end:N0} / {text.Length:N0})\n";
        var footer = end < text.Length
            ? $"\n… (còn {text.Length - end:N0} ký tự — đọc tiếp với offset={end})"
            : "\n(hết file)";
        return header + part + footer;
    }

    /// <summary>Tells the pane the notes changed (also used when the app itself logs a turn into them).</summary>
    public void NotifySessionNotesUpdated(string sessionId, string content)
    {
        try
        {
            _onSessionNotesUpdated?.Invoke(sessionId, content);
        }
        catch
        {
            // Keep MCP tool result resilient even if UI listener fails.
        }
    }

    private string RecordSuccessfulExecution(string kind, string code)
    {
        var id = "exec_" + Guid.NewGuid().ToString("N")[..10];
        lock (_stateLock)
        {
            while (_executionOrder.Count >= MaxTrackedExecutions && _executionOrder.TryDequeue(out var oldest))
            {
                _successfulExecutions.Remove(oldest);
            }

            _executionOrder.Enqueue(id);
            _successfulExecutions[id] = (kind, code);
        }

        return id;
    }

    private (string Kind, string Code)? TryGetRecordedExecution(string executionId)
    {
        lock (_stateLock)
        {
            return _successfulExecutions.TryGetValue(executionId, out var execution) ? execution : null;
        }
    }

    private static bool TryParseSafeArgsObject(
        JsonNode? node,
        out Dictionary<string, object?>? parsed,
        out string? errorMessage)
    {
        parsed = null;
        errorMessage = null;
        if (node is null)
        {
            return true;
        }

        if (node is not JsonObject obj)
        {
            errorMessage = "Tham số args phải là một JSON object.";
            return false;
        }

        var map = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in obj)
        {
            if (string.IsNullOrWhiteSpace(kv.Key)) continue;
            if (!TryConvertJsonValue(kv.Value, out var clrValue, out errorMessage))
            {
                return false;
            }

            map[kv.Key] = clrValue;
        }

        parsed = map;
        return true;
    }

    private static bool TryConvertJsonValue(JsonNode? node, out object? value, out string? errorMessage)
    {
        value = null;
        errorMessage = null;
        if (node is null) return true;

        if (node is JsonArray arr)
        {
            var items = new List<string>(arr.Count);
            foreach (var elem in arr)
            {
                if (!TryConvertJsonValue(elem, out var elemVal, out errorMessage))
                {
                    return false;
                }

                if (elemVal is not null)
                {
                    items.Add(Convert.ToString(elemVal, CultureInfo.InvariantCulture) ?? string.Empty);
                }
            }

            value = items.ToArray();
            return true;
        }

        if (node is JsonObject nested)
        {
            if (!TryParseSafeArgsObject(nested, out var nestedMap, out errorMessage))
            {
                return false;
            }

            value = nestedMap;
            return true;
        }

        if (node is JsonValue jv)
        {
            if (jv.TryGetValue<JsonElement>(out var je))
            {
                switch (je.ValueKind)
                {
                    case JsonValueKind.Null or JsonValueKind.Undefined:
                        value = null;
                        return true;
                    case JsonValueKind.True:
                        value = true;
                        return true;
                    case JsonValueKind.False:
                        value = false;
                        return true;
                    case JsonValueKind.Number:
                        value = je.TryGetInt64(out var l)
                            ? (l is >= int.MinValue and <= int.MaxValue ? (object)(int)l : l)
                            : je.GetDouble();
                        return true;
                    case JsonValueKind.String:
                    {
                        // No keyword scan: args reach Office only through the guarded script, which checks
                        // each value where it is written (ActiveContentGate) and asks the user when needed.
                        value = je.GetString() ?? string.Empty;
                        return true;
                    }
                    default:
                        value = je.ToString();
                        return true;
                }
            }

            if (jv.TryGetValue<bool>(out var bVal)) { value = bVal; return true; }
            if (jv.TryGetValue<int>(out var iVal)) { value = iVal; return true; }
            if (jv.TryGetValue<long>(out var lVal)) { value = lVal; return true; }
            if (jv.TryGetValue<double>(out var dVal)) { value = dVal; return true; }
            value = jv.ToString();
            return true;
        }

        return true;
    }

    private static bool TryParseOptionalInt(JsonNode? node, out int value)
    {
        value = 0;
        if (node is not JsonValue jv) return false;
        if (jv.TryGetValue<int>(out value)) return true;
        if (jv.TryGetValue<JsonElement>(out var je) && je.ValueKind == JsonValueKind.Number && je.TryGetInt32(out value))
        {
            return true;
        }

        return int.TryParse(jv.ToString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
    }

    private static List<string> ParseStringList(JsonNode? node)
    {
        if (node is not JsonArray arr) return [];
        var list = new List<string>(arr.Count);
        foreach (var item in arr)
        {
            var s = item is JsonValue v && v.TryGetValue<string>(out var sv) ? sv : item?.ToString();
            if (!string.IsNullOrWhiteSpace(s))
            {
                list.Add(s.Trim());
            }
        }

        return list;
    }

    private static List<ToolParameterSpec> ParseParameterSchema(JsonNode? node)
    {
        if (node is not JsonArray arr) return [];
        var specs = new List<ToolParameterSpec>(arr.Count);
        foreach (var item in arr)
        {
            if (item is not JsonObject obj) continue;
            var pName = Arg(obj, "name").Trim();
            if (string.IsNullOrWhiteSpace(pName)) continue;

            bool req = false;
            if (obj["required"] is JsonValue rv)
            {
                if (!rv.TryGetValue(out req) && rv.TryGetValue<JsonElement>(out var rJe) && rJe.ValueKind is JsonValueKind.True or JsonValueKind.False)
                {
                    req = rJe.GetBoolean();
                }
            }

            specs.Add(new ToolParameterSpec
            {
                Name = pName,
                Type = string.IsNullOrWhiteSpace(Arg(obj, "type")) ? "string" : Arg(obj, "type").Trim(),
                Description = Arg(obj, "description").Trim(),
                Required = req
            });
        }

        return specs;
    }
}
