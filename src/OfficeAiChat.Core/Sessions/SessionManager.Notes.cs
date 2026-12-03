using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Sessions;

public sealed partial class SessionManager
{
    private void TryDeleteNotesFile(string sessionId)
    {
        try
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (File.Exists(notesPath))
            {
                File.Delete(notesPath);
            }
        }
        catch
        {
            // Ignore locked note file.
        }
    }

    public bool HasSessionNotes(string sessionId) => !string.IsNullOrWhiteSpace(ReadSessionNotes(sessionId));

    public string ReadSessionNotes(string sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return string.Empty;
        }

        using (EnterIndexLock())
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (!File.Exists(notesPath))
            {
                return string.Empty;
            }

            try
            {
                return File.ReadAllText(notesPath, Encoding.UTF8);
            }
            catch
            {
                return string.Empty;
            }
        }
    }

    public string WriteSessionNotes(string sessionId, string content, string? section = null) =>
        WriteSessionNotes(sessionId, content, section, replaceSection: true);

    /// <summary>
    /// Writes one section of the notes. <paramref name="replaceSection"/> = false appends the content as new lines
    /// (the safe default for the agent: it cannot wipe what an earlier turn recorded). The changelog always appends.
    /// </summary>
    public string WriteSessionNotes(string sessionId, string content, string? section, bool replaceSection)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return string.Empty;
        }

        var normalizedSection = (section ?? "full").Trim().ToLowerInvariant();
        using (EnterIndexLock())
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (string.IsNullOrEmpty(normalizedSection) || normalizedSection == "full")
            {
                var trimmed = (content ?? string.Empty).Replace("\r\n", "\n").Trim();
                if (trimmed.Length == 0)
                {
                    TryDeleteNotesFile(sessionId);
                    return string.Empty;
                }

                trimmed = FitNotes(trimmed);
                Directory.CreateDirectory(_sessionsDirectory);
                OfficeAiChat.Core.IO.AtomicFile.WriteAllText(notesPath, trimmed);
                return trimmed;
            }

            var current = File.Exists(notesPath) ? File.ReadAllText(notesPath, Encoding.UTF8) : string.Empty;
            if (string.IsNullOrWhiteSpace(current))
            {
                current = BuildDefaultNotesTemplate();
            }

            var updated = ApplySectionUpdate(current, normalizedSection, content ?? string.Empty, append: !replaceSection);
            updated = FitNotes(updated);

            Directory.CreateDirectory(_sessionsDirectory);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(notesPath, updated);
            return updated;
        }
    }

    public static string BuildDefaultNotesTemplate() =>
        "## 1. Nguồn tài liệu & Mục tiêu\n" +
        "- (Chưa ghi)\n\n" +
        "## 2. Quy tắc & Chuẩn định dạng áp dụng\n" +
        "- (Chưa ghi)\n\n" +
        "## 3. Ràng buộc / Vùng không được sửa\n" +
        "- (Chưa ghi)\n\n" +
        "## 4. Tiến độ & Nhật ký điều chỉnh\n" +
        "- (Chưa ghi)";

    private static string ResolveNotesSectionHeader(string normalizedSection) => normalizedSection switch
    {
        "sources" => "## 1. Nguồn tài liệu & Mục tiêu",
        "rules" => "## 2. Quy tắc & Chuẩn định dạng áp dụng",
        "constraints" => "## 3. Ràng buộc / Vùng không được sửa",
        "changelog" or "append_changelog" => "## 4. Tiến độ & Nhật ký điều chỉnh",
        _ => throw new ArgumentException($"Mục ghi chú không hợp lệ: '{normalizedSection}'. Chọn full, sources, rules, constraints hoặc changelog.")
    };

    private const string ChangelogHeader = "## 4. Tiến độ & Nhật ký điều chỉnh";

    /// <summary>
    /// Keeps the notes within <see cref="MaxSessionNotesChars"/> without losing the newest facts: the turn log is
    /// capped to its latest entries and, when still too long, its oldest entries go first. Only then is the end cut.
    /// </summary>
    internal static string FitNotes(string markdown)
    {
        var lines = markdown.Replace("\r\n", "\n").Split('\n').ToList();
        var start = lines.FindIndex(l => l.Trim().Equals(ChangelogHeader, StringComparison.OrdinalIgnoreCase));
        if (start >= 0)
        {
            var end = lines.FindIndex(start + 1, l => l.TrimStart().StartsWith("## ", StringComparison.Ordinal));
            if (end < 0) end = lines.Count;
            var entries = Enumerable.Range(start + 1, end - start - 1)
                .Where(i => lines[i].TrimStart().StartsWith("- ", StringComparison.Ordinal) &&
                            !lines[i].Trim().Equals("- (Chưa ghi)", StringComparison.Ordinal))
                .ToList();
            var drop = new HashSet<int>(entries.Take(Math.Max(0, entries.Count - MaxChangelogEntries)));
            var length = lines.Where((_, i) => !drop.Contains(i)).Sum(l => l.Length + 1);
            foreach (var i in entries.Skip(drop.Count))
            {
                if (length <= MaxSessionNotesChars || i == entries[^1]) break;
                drop.Add(i);
                length -= lines[i].Length + 1;
            }

            if (drop.Count > 0)
            {
                lines = lines.Where((_, i) => !drop.Contains(i)).ToList();
            }
        }

        var result = string.Join('\n', lines).Trim();
        return result.Length > MaxSessionNotesChars ? result[..MaxSessionNotesChars].TrimEnd() : result;
    }

    private static string ApplySectionUpdate(string existingMarkdown, string normalizedSection, string bodyContent, bool append = false)
    {
        var header = ResolveNotesSectionHeader(normalizedSection);
        var cleanBody = bodyContent.Replace("\r\n", "\n").Trim();
        var isAppendLog = normalizedSection is "changelog" or "append_changelog";
        var isAppend = isAppendLog || append;
        if (isAppendLog && !string.IsNullOrEmpty(cleanBody))
        {
            var stamp = DateTimeOffset.Now.ToString("HH:mm dd/MM");
            cleanBody = cleanBody.StartsWith("- ", StringComparison.Ordinal)
                ? cleanBody
                : $"- [{stamp}] {cleanBody}";
        }

        var lines = existingMarkdown.Replace("\r\n", "\n").Split('\n').ToList();
        var startIdx = lines.FindIndex(l => l.Trim().Equals(header, StringComparison.OrdinalIgnoreCase));
        if (startIdx < 0)
        {
            var sb = new StringBuilder(existingMarkdown.TrimEnd());
            if (sb.Length > 0)
            {
                sb.AppendLine();
                sb.AppendLine();
            }

            sb.AppendLine(header);
            sb.Append(string.IsNullOrEmpty(cleanBody) ? "- (Chưa ghi)" : cleanBody);
            return sb.ToString();
        }

        var endIdx = lines.Count;
        for (var i = startIdx + 1; i < lines.Count; i++)
        {
            if (lines[i].TrimStart().StartsWith("## ", StringComparison.Ordinal))
            {
                endIdx = i;
                break;
            }
        }

        var existingBodyLines = lines
            .Skip(startIdx + 1)
            .Take(endIdx - startIdx - 1)
            .Where(l => !string.IsNullOrWhiteSpace(l) && !l.Trim().Equals("- (Chưa ghi)", StringComparison.Ordinal))
            .ToList();

        var newSectionLines = new List<string>();
        if (isAppend)
        {
            newSectionLines.AddRange(existingBodyLines);
            if (!string.IsNullOrEmpty(cleanBody))
            {
                newSectionLines.Add(cleanBody);
            }

            if (newSectionLines.Count == 0)
            {
                newSectionLines.Add("- (Chưa ghi)");
            }
        }
        else
        {
            newSectionLines.Add(string.IsNullOrEmpty(cleanBody) ? "- (Chưa ghi)" : cleanBody);
        }

        if (endIdx < lines.Count)
        {
            newSectionLines.Add(string.Empty);
        }

        lines.RemoveRange(startIdx + 1, endIdx - startIdx - 1);
        lines.InsertRange(startIdx + 1, newSectionLines);
        return string.Join('\n', lines).Trim();
    }
}
