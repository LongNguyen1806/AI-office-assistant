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
    private ScopedFileSystem TurnFileSystem()
    {
        lock (_stateLock)
        {
            return new ScopedFileSystem(_turnLinkedPath, _turnFiles);
        }
    }

    /// <summary>File tools limited to the linked folder; every overwrite/delete keeps the old version in the trash (Undo).</summary>
    private IEnumerable<McpTool> BuildFileTools()
    {
        yield return new McpTool(
            "office_fs_list",
            "Liệt kê file trong thư mục liên kết của khung chat (đường dẫn tương đối, tối đa 500 file).",
            FlexibleSchemaStatic(
                ("path", "string", "Thư mục con (tương đối). Bỏ trống = cả thư mục liên kết.", false, null),
                ("recursive", "boolean", "Liệt kê cả thư mục con (mặc định true).", false, null)),
            (args, ct) => RunFileAsync(
                () =>
                {
                    var recursive = args["recursive"] is not JsonValue r || !r.TryGetValue<bool>(out var b) || b;
                    var files = TurnFileSystem().List(Arg(args, "path"), recursive);
                    return new McpToolResult(files.Length == 0 ? "(trống)" : string.Join("\n", files));
                },
                callLabel: "office_fs_list",
                toolName: "office_fs_list",
                runningSummary: "Liệt kê file trong thư mục liên kết",
                inputDetail: Arg(args, "path")));

        yield return new McpTool(
            "office_fs_read",
            "Đọc nội dung chữ của một file trong thư mục liên kết (txt, csv, json, md, xml...). File dài: đọc tiếp từng đoạn bằng offset " +
            "(kết quả báo offset tiếp theo) và ghi điểm chính mỗi đoạn vào ghi chú. File nhị phân (pdf, docx, xlsx) hãy đọc bằng office_run_python.",
            FlexibleSchemaStatic(
                ("path", "string", "Đường dẫn tương đối trong thư mục liên kết.", true, null),
                ("offset", "integer", "Vị trí ký tự bắt đầu đọc (mặc định 0).", false, null),
                ("max_chars", "integer", "Số ký tự trả về (mặc định 20000, tối đa 24000).", false, null)),
            (args, ct) => RunFileAsync(
                () =>
                {
                    var text = TurnFileSystem().ReadText(Arg(args, "path"));
                    var max = args["max_chars"] is JsonValue m && m.TryGetValue<int>(out var n) && n > 0 ? Math.Min(n, MaxOutputChars) : 20000;
                    var offset = args["offset"] is JsonValue o && o.TryGetValue<int>(out var off) && off > 0 ? off : 0;
                    return new McpToolResult(PromptBuilder.WrapUntrusted("noi_dung_file", SliceFileText(text, offset, max)));
                },
                callLabel: "office_fs_read: " + Arg(args, "path"),
                toolName: "office_fs_read",
                runningSummary: $"Đọc file {Arg(args, "path")}",
                inputDetail: Arg(args, "path")));

        yield return new McpTool(
            "office_fs_write",
            "Ghi file chữ vào thư mục liên kết (tạo mới hoặc ghi đè; bản cũ tự vào thùng rác .office-ai-trash, Hoàn tác được). " +
            "Hoặc chép một file kết quả từ sandbox Python/shell vào thư mục liên kết bằng from_sandbox_file, " +
            "hoặc chép một ẢNH ở bất kỳ đâu trên máy (ảnh agent tự tạo, ảnh đã tải về...) bằng from_path. " +
            "Không ghi được file chạy được (.exe, .ps1...) hay file có macro.",
            FlexibleSchemaStatic(
                ("path", "string", "Đường dẫn đích tương đối trong thư mục liên kết.", true, null),
                ("content", "string", "Nội dung chữ cần ghi (bỏ qua khi dùng from_sandbox_file / from_path).", false, null),
                ("append", "boolean", "Ghi nối vào cuối file (mặc định false).", false, null),
                ("from_sandbox_file", "string", "Tên file (tương đối) trong thư mục output của sandbox cần chép sang.", false, null),
                ("from_path", "string", "Đường dẫn đầy đủ của một file ảnh (png/jpg/gif/bmp/webp/tif) ở bất kỳ thư mục nào trên máy cần chép sang.", false, null)),
            (args, ct) => RunFileAsync(
                () =>
                {
                    var fs = TurnFileSystem();
                    var target = Arg(args, "path");
                    var fromSandbox = Arg(args, "from_sandbox_file").Trim();
                    var fromPath = Arg(args, "from_path").Trim();
                    string written;
                    if (fromPath.Length > 0)
                    {
                        // Pictures may come from anywhere on the machine; anything else stays limited to the linked folder.
                        if (PathPolicy.LocalImagePath(fromPath) is not { } picture)
                        {
                            return new McpToolResult(
                                $"from_path chỉ nhận file ảnh thật (png/jpg/gif/bmp/webp/tif, tối đa {PathPolicy.MaxImageBytes / (1024 * 1024)} MB) trên ổ đĩa máy này, không nhận đường dẫn mạng: '{fromPath}'.",
                                IsError: true);
                        }

                        written = fs.Import(picture, target);
                    }
                    else if (fromSandbox.Length > 0)
                    {
                        var outDir = SandboxOutputDirectoryProvider?.Invoke();
                        if (string.IsNullOrWhiteSpace(outDir))
                        {
                            return new McpToolResult("Chưa có thư mục output của sandbox trong lượt này.", IsError: true);
                        }

                        var source = Path.GetFullPath(Path.Combine(outDir, fromSandbox));
                        if (!source.StartsWith(Path.GetFullPath(outDir).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                        {
                            return new McpToolResult("from_sandbox_file phải nằm trong thư mục output của sandbox.", IsError: true);
                        }

                        written = fs.Import(source, target);
                    }
                    else
                    {
                        var append = args["append"] is JsonValue a && a.TryGetValue<bool>(out var ab) && ab;
                        written = fs.WriteText(target, Arg(args, "content"), append);
                    }

                    RecordFileChange();
                    return new McpToolResult($"Đã ghi {written}");
                },
                callLabel: "office_fs_write: " + Arg(args, "path"),
                toolName: "office_fs_write",
                runningSummary: $"Ghi file {Arg(args, "path")}",
                inputDetail: $"path={Arg(args, "path")} from_sandbox_file={Arg(args, "from_sandbox_file")} from_path={Arg(args, "from_path")}"));

        yield return new McpTool(
            "office_fs_move",
            "Đổi tên / di chuyển file trong thư mục liên kết (file bị đè ở đích tự vào thùng rác, Hoàn tác được).",
            FlexibleSchemaStatic(
                ("from", "string", "Đường dẫn nguồn tương đối.", true, null),
                ("to", "string", "Đường dẫn đích tương đối.", true, null)),
            (args, ct) => RunFileAsync(
                () =>
                {
                    var moved = TurnFileSystem().Move(Arg(args, "from"), Arg(args, "to"));
                    RecordFileChange();
                    return new McpToolResult($"Đã chuyển thành {moved}");
                },
                callLabel: "office_fs_move",
                toolName: "office_fs_move",
                runningSummary: $"Di chuyển {Arg(args, "from")} → {Arg(args, "to")}",
                inputDetail: $"{Arg(args, "from")} -> {Arg(args, "to")}"));

        yield return new McpTool(
            "office_fs_delete",
            "Xóa file trong thư mục liên kết: file được chuyển vào thùng rác .office-ai-trash (không xóa vĩnh viễn, Hoàn tác được).",
            FlexibleSchemaStatic(("path", "string", "Đường dẫn tương đối của file cần xóa.", true, null)),
            (args, ct) => RunFileAsync(
                () =>
                {
                    var trash = TurnFileSystem().Delete(Arg(args, "path"));
                    RecordFileChange();
                    return new McpToolResult($"Đã chuyển vào thùng rác: {trash}");
                },
                callLabel: "office_fs_delete: " + Arg(args, "path"),
                toolName: "office_fs_delete",
                runningSummary: $"Xóa file {Arg(args, "path")} (vào thùng rác)",
                inputDetail: Arg(args, "path")));
    }

    /// <summary>File tools: refusals by PathPolicy and I/O problems are normal answers for the agent, not crashes.</summary>
    private Task<McpToolResult> RunFileAsync(Func<McpToolResult> body, string callLabel, string toolName, string runningSummary, string inputDetail) =>
        RunAsync(
            () =>
            {
                try
                {
                    return Task.FromResult(body());
                }
                catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or InvalidOperationException or ArgumentException)
                {
                    return Task.FromResult(new McpToolResult(ex.Message, IsError: true));
                }
            },
            callLabel, toolName, runningSummary, inputDetail);

    private IEnumerable<McpTool> BuildSandboxTools()
    {
            const string environment =
            "Chạy trong sandbox của Windows (AppContainer): đọc được các thư mục/file liên kết (chỉ đọc). " +
            "Có sẵn biến Python (cũng là biến môi trường): LINKED_DIR = thư mục liên kết đầu tiên (liên kết 1 file thì là thư mục chứa file đó), " +
            "LINKED_PATHS = mọi mục liên kết nối bằng '|', OUTPUT_DIR = thư mục làm việc, ARGS = dict tham số truyền vào. " +
            "Ghi được OUTPUT_DIR (cũng là thư mục hiện tại); KHÔNG đọc/ghi được file khác của người dùng, " +
            "KHÔNG điều khiển được Office (sửa tài liệu bằng office_run_script), mạng bị tắt trừ khi người dùng bật. " +
            "Muốn đưa file kết quả vào thư mục liên kết: office_fs_write(path, from_sandbox_file=\"tên_file\"). " +
            "Thư mục làm việc được dọn ở đầu mỗi lượt.";

        yield return new McpTool(
            "office_run_python",
            "Chạy code Python 3 để tính toán, thống kê, kiểm thử, đọc/xử lý file (csv, json, pdf, docx, xlsx, zip...). " +
            environment + " Trả về stdout, stderr, mã thoát và danh sách file mới trong OUTPUT_DIR." +
            " ĐƯA SỐ LIỆU VÀO TÀI LIỆU: ghi bảng ra OUTPUT_DIR dạng CSV hoặc JSON (mảng các mảng / mảng các object; nhiều bảng thì một object {\"tên\": bảng}) " +
            "rồi trong CÙNG LƯỢT gọi office_run_script đọc bằng ReadSandboxTable(\"file\", key) → object[,] và ghi bằng xl.WriteValues. " +
            "Số liệu phải do code TRÍCH từ file nguồn (extract_tables/extract_text/read_excel...), KHÔNG gõ lại số liệu trong bất kỳ code nào (C# hay Python); " +
            "cột suy luận thêm phải tính bằng code. Khám phá file một lần (cấu trúc + vài dòng mẫu), không in toàn bộ nội dung nhiều lần; " +
            "chỉ print phần tóm tắt (số dòng, tổng) để kiểm tra. Tham số đầu vào đọc từ biến ARGS (dict, truyền qua args) thay vì viết cứng tên file/ngày, " +
            "để lưu được thành công cụ dùng lại (kết quả thành công trả về execution_id)." +
            PythonPackageCatalog.Describe(_sandbox?.PythonImports),
            FlexibleSchemaStatic(
                ("code", "string", "Mã Python đầy đủ (in kết quả bằng print).", true, null),
                ("args", "object", "Tham số đầu vào, đọc trong code bằng ARGS[\"tên\"] / ARGS.get(\"tên\", mặc_định) (tùy chọn).", false, null),
                ("timeout_seconds", "integer", "Giới hạn thời gian (mặc định 120, tối đa 300).", false, null)),
            (args, ct) => RunSandboxAsync(SandboxKind.Python, Arg(args, "code"), args, ct));

        yield return new McpTool(
            "office_run_shell",
            "Chạy một dòng lệnh cmd.exe (dir, type, findstr, tar, certutil -hashfile, gọi python...). " + environment,
            FlexibleSchemaStatic(
                ("command", "string", "Dòng lệnh cmd.exe.", true, null),
                ("timeout_seconds", "integer", "Giới hạn thời gian (mặc định 120, tối đa 300).", false, null)),
            (args, ct) => RunSandboxAsync(SandboxKind.Shell, Arg(args, "command"), args, ct));
    }

    private Task<McpToolResult> RunSandboxAsync(SandboxKind kind, string code, JsonObject args, CancellationToken ct)
    {
        var name = kind == SandboxKind.Python ? "office_run_python" : "office_run_shell";
        var seconds = args["timeout_seconds"] is JsonValue t && t.TryGetValue<int>(out var n) && n > 0 ? Math.Min(n, 300) : 120;
        return RunAsync(
            async () =>
            {
                Dictionary<string, object?>? scriptArgs = null;
                if (kind == SandboxKind.Python && !TryParseSafeArgsObject(args["args"], out scriptArgs, out var argsError))
                {
                    return new McpToolResult(argsError ?? "Tham số args không hợp lệ.", IsError: true);
                }

                var (result, ok) = await ExecuteSandboxAsync(kind, code, scriptArgs, seconds, ct).ConfigureAwait(false);

                // A successful Python run can be saved as a reusable tool (the code, without the ARGS line).
                if (ok && kind == SandboxKind.Python && _toolLibrary is not null)
                {
                    var execId = RecordSuccessfulExecution(ToolExecutionKind.PythonScript, code);
                    return result with { Text = $"{result.Text}\n[execution_id: {execId}]" };
                }

                return result;
            },
            callLabel: name,
            toolName: name,
            runningSummary: kind == SandboxKind.Python ? "Chạy Python trong sandbox" : "Chạy lệnh trong sandbox",
            inputDetail: code);
    }

    /// <summary>Runs code in the sandbox and formats the result; <c>Ok</c> = exit code 0 within the time limit.</summary>
    private async Task<(McpToolResult Result, bool Ok)> ExecuteSandboxAsync(
        SandboxKind kind, string code, IReadOnlyDictionary<string, object?>? scriptArgs, int seconds, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            return (new McpToolResult("Thiếu code/lệnh cần chạy.", IsError: true), false);
        }

        if (_sandbox is null)
        {
            return (new McpToolResult("Sandbox chưa bật trên máy này.", IsError: true), false);
        }

        if (!_sandbox.IsAvailable(kind, out var reason))
        {
            return (new McpToolResult(reason ?? "Sandbox không dùng được trên máy này.", IsError: true), false);
        }

        string? linked;
        lock (_stateLock)
        {
            linked = _turnLinkedPath;
        }

        var source = kind == SandboxKind.Python ? WithPythonArgs(code, scriptArgs) : code;
        var result = await _sandbox.RunAsync(
            new SandboxRunRequest(kind, source, linked, _sandboxRoot, TimeSpan.FromSeconds(seconds), SandboxNetworkProvider?.Invoke() == true),
            ct).ConfigureAwait(false);

        var sb = new StringBuilder();
        sb.AppendLine(result.TimedOut ? $"⏱ Dừng vì quá {seconds} giây (đã kill cả cây tiến trình)." : $"Mã thoát: {result.ExitCode}");
        if (!string.IsNullOrWhiteSpace(result.Error)) sb.AppendLine("Lưu ý: " + result.Error);
        if (!string.IsNullOrWhiteSpace(result.StdOut)) sb.AppendLine("[stdout]").AppendLine(result.StdOut.TrimEnd());
        if (!string.IsNullOrWhiteSpace(result.StdErr)) sb.AppendLine("[stderr]").AppendLine(result.StdErr.TrimEnd());
        if (result.OutputFiles.Count > 0) sb.AppendLine("[file mới trong OUTPUT_DIR] " + string.Join(", ", result.OutputFiles));
        var text = PromptBuilder.WrapUntrusted("ket_qua_sandbox", sb.ToString().TrimEnd());

        // The hint is ours, not sandbox output: it goes outside the untrusted wrapper.
        if (kind == SandboxKind.Python && PythonPackageCatalog.HintForError(result.StdErr, _sandbox.PythonImports) is { } hint)
        {
            text += "\n" + hint;
        }

        var ok = !result.TimedOut && result.ExitCode == 0;
        if (ok && kind == SandboxKind.Python && PythonCodeHeuristics.LooksLikeTypedData(code))
        {
            text += "\n" + PythonCodeHeuristics.TypedDataHint;
        }

        return (new McpToolResult(text, IsError: !ok), ok);
    }

    private void RecordFileChange()
    {
        lock (_stateLock)
        {
            _lastAction = "file";
        }
    }

    private static JsonObject FlexibleSchemaStatic(params (string Name, string Type, string Description, bool Required, string[]? Enum)[] props)
    {
        var properties = new JsonObject();
        var required = new JsonArray();
        foreach (var (name, type, description, isRequired, values) in props)
        {
            var p = new JsonObject { ["type"] = type, ["description"] = description };
            if (values is not null)
            {
                p["enum"] = new JsonArray(values.Select(v => (JsonNode)v).ToArray());
            }

            properties[name] = p;
            if (isRequired) required.Add(name);
        }

        return new JsonObject { ["type"] = "object", ["properties"] = properties, ["required"] = required };
    }
}
