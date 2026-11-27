using System.Text.Json.Nodes;

namespace OfficeAiChat.Core.Acp;

/// <summary>Folders the agent's own tools may touch during one turn.</summary>
public sealed record AgentPermissionScope(string? LinkedDirectory, string? WorkspaceDirectory, string? AgentDataDirectory);

public sealed record AgentPermissionDecision(bool Allow, string Reason);

/// <summary>
/// Answers agy's <c>session/request_permission</c> for its built-in tools (the add-in runs agy with
/// toolPermission=request-review, so every edit and command comes here):
/// <list type="bullet">
/// <item>read / search / think / fetch (web): allowed when every path is inside the linked folder, the add-in workspace or
///       agy's own data folder (where it offloads images and scratch files);</item>
/// <item>edit: only inside the linked folder or agy's scratch data;</item>
/// <item>delete / move / execute (shell): refused — files are changed through the office_* tools (trash + Undo) and
///       computation runs in the add-in's sandbox;</item>
/// <item>the add-in's own office_* MCP tools are always allowed (they enforce their own rules).</item>
/// </list>
/// </summary>
public static class AgentPermissionPolicy
{
    private static readonly string[] PathKeyHints = ["path", "file", "dir", "folder", "uri", "cwd", "target", "location"];

    public static AgentPermissionDecision Decide(JsonNode? toolCall, AgentPermissionScope scope)
    {
        var kind = toolCall?["kind"]?.GetValue<string>()?.Trim().ToLowerInvariant() ?? "other";
        var name = toolCall?["name"]?.GetValue<string>() ?? string.Empty;
        var title = toolCall?["title"]?.GetValue<string>() ?? string.Empty;

        if (IsOfficeTool(name) || IsOfficeTool(title))
        {
            return new(true, "công cụ office_* của add-in");
        }

        var paths = CollectPaths(toolCall).ToList();
        switch (kind)
        {
            case "read" or "search" or "think" or "fetch" or "switch_mode":
                var outside = paths.FirstOrDefault(p => !IsInside(p, scope.WorkspaceDirectory, scope.LinkedDirectory, scope.WorkspaceDirectory, scope.AgentDataDirectory));
                return outside is null
                    ? new(true, kind)
                    : new(false, $"đọc ngoài phạm vi: {outside}");

            case "edit":
                if (paths.Count == 0)
                {
                    return new(false, "sửa file không rõ đường dẫn");
                }

                var notAllowed = paths.FirstOrDefault(p => !IsInside(p, scope.WorkspaceDirectory, scope.LinkedDirectory, scope.AgentDataDirectory));
                return notAllowed is null
                    ? new(true, "sửa file trong thư mục liên kết")
                    : new(false, $"sửa file ngoài thư mục liên kết: {notAllowed}");

            case "delete" or "move":
                return new(false, "xóa/di chuyển file chỉ được làm qua công cụ office_* (có thùng rác và Hoàn tác)");

            case "execute":
                return new(false, "lệnh shell trực tiếp bị tắt; dùng office_run_python / office_run_shell (chạy trong sandbox)");

            default:
                return new(false, $"loại công cụ '{kind}' ({(name.Length > 0 ? name : title)}) không được phép");
        }
    }

    /// <summary>Picks the option agy offered for the decision ("allow_once" / "reject_once").</summary>
    public static JsonObject Answer(JsonNode? parameters, AgentPermissionDecision decision)
    {
        var options = parameters?["options"] as JsonArray ?? [];
        JsonObject? chosen = decision.Allow
            ? options.OfType<JsonObject>().FirstOrDefault(o => o["kind"]?.GetValue<string>() == "allow_once")
            : options.OfType<JsonObject>().FirstOrDefault(o => o["kind"]?.GetValue<string>() == "reject_once")
              ?? options.OfType<JsonObject>().FirstOrDefault(o => o["kind"]?.GetValue<string>()?.StartsWith("reject", StringComparison.Ordinal) == true);

        JsonNode outcome = chosen is null
            ? new JsonObject { ["outcome"] = "cancelled" }
            : new JsonObject { ["outcome"] = "selected", ["optionId"] = chosen["optionId"]?.DeepClone() };
        return new JsonObject { ["outcome"] = outcome };
    }

    private static bool IsOfficeTool(string text) =>
        text.Contains("office_", StringComparison.OrdinalIgnoreCase);

    /// <summary>Paths from toolCall.locations and from path-like arguments (AbsolutePath, TargetFile, DirectoryPath, Cwd...).</summary>
    internal static IEnumerable<string> CollectPaths(JsonNode? toolCall)
    {
        if (toolCall?["locations"] is JsonArray locations)
        {
            foreach (var loc in locations)
            {
                if (loc?["path"]?.GetValue<string>() is { Length: > 0 } p) yield return p;
            }
        }

        foreach (var source in new[] { toolCall?["rawInput"], toolCall?["args"] })
        {
            if (source is not JsonObject obj) continue;
            foreach (var (key, value) in obj)
            {
                if (value is not JsonValue v || !v.TryGetValue<string>(out var text) || string.IsNullOrWhiteSpace(text)) continue;
                var lowered = key.ToLowerInvariant();
                if (PathKeyHints.Any(h => lowered.Contains(h, StringComparison.Ordinal)) && LooksLikePath(text))
                {
                    yield return text;
                }
            }
        }
    }

    private static bool LooksLikePath(string text) =>
        Path.IsPathRooted(text) || text.StartsWith("file:", StringComparison.OrdinalIgnoreCase) ||
        text.Contains('\\') || text.Contains('/');

    /// <param name="baseDirectory">agy's cwd (the add-in workspace): relative paths are resolved against it.</param>
    private static bool IsInside(string path, string? baseDirectory, params string?[] roots)
    {
        string full;
        try
        {
            var raw = path.StartsWith("file:", StringComparison.OrdinalIgnoreCase) && Uri.TryCreate(path, UriKind.Absolute, out var uri)
                ? uri.LocalPath
                : path;
            if (raw.StartsWith(@"\\", StringComparison.Ordinal) || raw.StartsWith("//", StringComparison.Ordinal))
            {
                return false;
            }

            if (!Path.IsPathRooted(raw))
            {
                if (string.IsNullOrWhiteSpace(baseDirectory))
                {
                    return false;
                }

                raw = Path.Combine(baseDirectory, raw);
            }

            full = Path.GetFullPath(raw);
        }
        catch
        {
            return false;
        }

        // The linked directory entry may hold several folders joined with '|' (see LinkedPaths).
        foreach (var root in roots.SelectMany(r => OfficeAiChat.Core.Scripting.LinkedPaths.Split(r)))
        {
            if (string.IsNullOrWhiteSpace(root)) continue;
            var r = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            if (full.StartsWith(r, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(full + Path.DirectorySeparatorChar, r, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }
}
