using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Scripting;

/// <summary>Where a piece of text is about to go, which decides whether Office could ever run it.</summary>
public enum ActiveContentContext
{
    /// <summary>Text Office never evaluates (Word/PowerPoint text, Find/Replace, comments): always allowed.</summary>
    PlainText,

    /// <summary>A cell value / formula or any other COM value: active only when it is shaped like a formula.</summary>
    Cell,

    /// <summary>Always evaluated as a formula (Evaluate, ExecuteExcel4Macro), with or without a leading "=".</summary>
    Formula,

    /// <summary>A Word field code (Fields.Add text, Field.Code.Text).</summary>
    FieldCode,

    /// <summary>WordprocessingML / Flat OPC inserted with Range.InsertXML: may carry field codes or external links.</summary>
    Xml
}

public enum ActiveContentRisk
{
    None,

    /// <summary>Reaches outside the document (network, other files): the user decides.</summary>
    NeedsApproval,

    /// <summary>Runs a program or a DLL (DDE command, CALL/REGISTER, macro button): never allowed.</summary>
    Blocked
}

public enum ActiveContentDecision
{
    Deny,
    Allow,

    /// <summary>Write the same content as inert text (Excel: leading apostrophe; Word: plain text, no field).</summary>
    AsText
}

public sealed record ActiveContentFinding(
    ActiveContentRisk Risk,
    ActiveContentContext Context,
    string Content,
    string Reason,
    string? Destination)
{
    public string Fingerprint => ActiveContentPolicy.Fingerprint(Content);
}

/// <summary>
/// Decides whether text written into a document could make Office act on its own (fetch from the network, read
/// another file, run a program). The same words in ordinary text — a code sample, a security write-up, an SRS that
/// lists blocked functions — are never active and are never touched: Word and PowerPoint text cannot become a field
/// or formula, and an Excel value is a formula only when it starts with = + - @.
/// </summary>
public static partial class ActiveContentPolicy
{
    /// <summary>Excel parses a typed/assigned value as a formula when it starts with one of these.</summary>
    [GeneratedRegex(@"^\s*[=+\-@]")]
    private static partial Regex FormulaShapeRegex();

    [GeneratedRegex(@"\b(CALL|REGISTER(\.ID)?|EXEC)\s*\(", RegexOptions.IgnoreCase)]
    private static partial Regex ExecuteFunctionRegex();

    /// <summary>DDE command link (=cmd|' /C calc'!A0). With a leading "-" the "!" is required so "- item | value" stays text.</summary>
    [GeneratedRegex(@"^\s*(?:[=+@]\s*'?[A-Za-z0-9_.]+'?\s*\||-\s*'?[A-Za-z0-9_.]+'?\s*\|[^\r\n]*!)", RegexOptions.Multiline)]
    private static partial Regex DdeLinkRegex();

    /// <summary>A DDE link inside a formula (app|'topic'!item), e.g. @SUM(cmd|' /C calc'!A0).</summary>
    [GeneratedRegex(@"\b[A-Za-z0-9_.]+\s*\|\s*'[^'\r\n]*'\s*!")]
    private static partial Regex DdeLinkAnywhereRegex();

    [GeneratedRegex(@"\b(WEBSERVICE|FILTERXML|RTD|IMAGE)\s*\(", RegexOptions.IgnoreCase)]
    private static partial Regex ExternalFunctionRegex();

    /// <summary>Another workbook or a path inside a formula ('C:\dir\[book.xlsx]S'!A1, '\\server\x\[y.xls]S'!A1, [b.xlsx]S!A1).</summary>
    [GeneratedRegex(@"\[[^\]]+\.(xl[a-z]{1,2}|csv|ods)\]|'\s*([a-z]:\\|\\\\|https?:|file:)|""\s*\\\\", RegexOptions.IgnoreCase)]
    private static partial Regex ExternalWorkbookReferenceRegex();

    // External-data connections (QueryTables/ListObjects/Connections/Power Query) that fetch and refresh from outside.
    // A local "TEXT;C:\..." import (loading a CSV the user linked) is not one of them.
    [GeneratedRegex(@"^\s*(URL|OLEDB|ODBC|FINDER)\s*;|^\s*TEXT\s*;\s*(\\\\|[a-z][a-z0-9+.\-]*://)|\bWeb\.(Contents|Page|BrowserContents)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Multiline)]
    private static partial Regex ExternalConnectionRegex();

    [GeneratedRegex(@"\b(DDE|DDEAUTO|MACROBUTTON)\b", RegexOptions.IgnoreCase)]
    private static partial Regex ExecuteFieldRegex();

    [GeneratedRegex(@"\b(INCLUDETEXT|INCLUDEPICTURE|LINK|DATABASE|IMPORT)\b", RegexOptions.IgnoreCase)]
    private static partial Regex ExternalFieldRegex();

    [GeneratedRegex(@"\binstr\s*=\s*""([^""]*)""|<w:instrText\b[^>]*>([^<]*)<", RegexOptions.IgnoreCase)]
    private static partial Regex XmlFieldInstructionRegex();

    [GeneratedRegex(@"TargetMode\s*=\s*""External""", RegexOptions.IgnoreCase)]
    private static partial Regex XmlExternalTargetRegex();

    [GeneratedRegex(@"(?:https?|ftp|file)://[^\s""'<>)]+|\\\\[^\s""'<>)]+|\b[A-Za-z]:\\[^\s""'<>]+", RegexOptions.IgnoreCase)]
    private static partial Regex DestinationRegex();

    /// <summary>The finding for <paramref name="text"/> written into <paramref name="context"/>, or null when it is inert.</summary>
    public static ActiveContentFinding? Classify(string? text, ActiveContentContext context)
    {
        if (string.IsNullOrWhiteSpace(text) || context == ActiveContentContext.PlainText)
        {
            return null;
        }

        return context switch
        {
            ActiveContentContext.Cell => ClassifyFormula(text, context, requireFormulaShape: true),
            ActiveContentContext.Formula => ClassifyFormula(text, context, requireFormulaShape: false),
            ActiveContentContext.FieldCode => ClassifyField(text, text, context),
            ActiveContentContext.Xml => ClassifyXml(text),
            _ => null
        };
    }

    /// <summary>Short, stable identity of a piece of content, used to approve exactly that content once.</summary>
    public static string Fingerprint(string content)
    {
        var normalized = (content ?? string.Empty).Replace("\r\n", "\n", StringComparison.Ordinal).Trim();
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(normalized)))[..24].ToLowerInvariant();
    }

    private static ActiveContentFinding? ClassifyFormula(string text, ActiveContentContext context, bool requireFormulaShape)
    {
        var isFormula = !requireFormulaShape || FormulaShapeRegex().IsMatch(text);
        if (isFormula)
        {
            if (DdeLinkRegex().IsMatch(text) || DdeLinkAnywhereRegex().IsMatch(text))
            {
                return Make(ActiveContentRisk.Blocked, context, text, "liên kết DDE chạy chương trình trên máy");
            }

            if (ExecuteFunctionRegex().IsMatch(text))
            {
                return Make(ActiveContentRisk.Blocked, context, text, "công thức gọi DLL/hàm hệ thống (CALL/REGISTER/EXEC)");
            }

            if (ExternalFunctionRegex().IsMatch(text))
            {
                return Make(ActiveContentRisk.NeedsApproval, context, text, "công thức lấy dữ liệu từ Internet/nguồn ngoài (WEBSERVICE, FILTERXML, IMAGE, RTD)");
            }

            if (ExternalWorkbookReferenceRegex().IsMatch(text))
            {
                return Make(ActiveContentRisk.NeedsApproval, context, text, "công thức đọc workbook/file khác trên máy hoặc mạng");
            }
        }

        // Connection strings are not formulas but still make Excel fetch data (QueryTables.Add, Connections.Add, Power Query).
        return ExternalConnectionRegex().IsMatch(text)
            ? Make(ActiveContentRisk.NeedsApproval, context, text, "kết nối dữ liệu ngoài (URL/ODBC/OLEDB/Web.Contents)")
            : null;
    }

    private static ActiveContentFinding? ClassifyField(string fieldCode, string content, ActiveContentContext context)
    {
        if (ExecuteFieldRegex().IsMatch(fieldCode))
        {
            return Make(ActiveContentRisk.Blocked, context, content, "field Word chạy chương trình/macro (DDE, DDEAUTO, MACROBUTTON)");
        }

        return ExternalFieldRegex().IsMatch(fieldCode)
            ? Make(ActiveContentRisk.NeedsApproval, context, content, "field Word chèn nội dung từ file/nguồn ngoài (INCLUDETEXT, INCLUDEPICTURE, LINK, DATABASE)")
            : null;
    }

    private static ActiveContentFinding? ClassifyXml(string xml)
    {
        var instructions = new StringBuilder();
        foreach (Match m in XmlFieldInstructionRegex().Matches(xml))
        {
            instructions.Append(m.Groups[1].Success && m.Groups[1].Length > 0 ? m.Groups[1].Value : m.Groups[2].Value).Append(' ');
        }

        if (instructions.Length > 0 && ClassifyField(instructions.ToString(), xml, ActiveContentContext.Xml) is { } field)
        {
            return field with { Destination = FindDestination(instructions.ToString()) ?? field.Destination };
        }

        return XmlExternalTargetRegex().IsMatch(xml)
            ? Make(ActiveContentRisk.NeedsApproval, ActiveContentContext.Xml, xml, "nội dung XML tham chiếu tài nguyên bên ngoài tài liệu")
            : null;
    }

    private static ActiveContentFinding Make(ActiveContentRisk risk, ActiveContentContext context, string content, string reason) =>
        new(risk, context, content, reason, FindDestination(content));

    private static string? FindDestination(string content)
    {
        var m = DestinationRegex().Match(content);
        return m.Success ? m.Value.TrimEnd('.', ',', ';') : null;
    }
}

/// <summary>Thrown when content needs the user's decision; the script stops and the document is restored.</summary>
public sealed class ActiveContentApprovalRequiredException(ActiveContentFinding finding)
    : InvalidOperationException(
        $"Nội dung này bị chặn cho tới khi người dùng xác nhận ({finding.Reason}): {ActiveContentGate.Shorten(finding.Content)}")
{
    public ActiveContentFinding Finding { get; } = finding;
}

/// <summary>
/// Applies <see cref="ActiveContentPolicy"/> at every write: inert content passes, program-running content is refused,
/// and content that reaches outside the document stops the run with a pending finding the chat asks the user about.
/// After the user's answer the same script runs again with a grant for exactly that content (by fingerprint).
/// Process-wide because Office runs every script on its single UI thread.
/// </summary>
public static class ActiveContentGate
{
    private static readonly object Lock = new();
    private static readonly Dictionary<string, (ActiveContentDecision Decision, int Count)> Granted = new(StringComparer.Ordinal);
    private static ActiveContentFinding? _pending;

    /// <summary>Returns the text to write (possibly turned into inert text) or throws when it must not be written.</summary>
    public static string Inspect(string text, ActiveContentContext context)
    {
        var finding = ActiveContentPolicy.Classify(text, context);
        if (finding is null)
        {
            return text;
        }

        if (finding.Risk == ActiveContentRisk.Blocked)
        {
            throw new InvalidOperationException(
                $"Nội dung bị chặn vì {finding.Reason}: {Shorten(finding.Content)}. Loại này luôn bị cấm, không cần hỏi người dùng; " +
                "nếu chỉ cần hiển thị nó như chữ, hãy ghi dạng chữ (Excel: thêm dấu ' ở đầu; Word: chữ thường, không tạo field).");
        }

        ActiveContentDecision? decision = null;
        lock (Lock)
        {
            if (Granted.TryGetValue(finding.Fingerprint, out var grant))
            {
                decision = grant.Decision;
            }
            else
            {
                _pending = finding;
            }
        }

        return decision switch
        {
            ActiveContentDecision.Allow => text,
            ActiveContentDecision.AsText when context == ActiveContentContext.Cell => "'" + text,
            ActiveContentDecision.AsText => throw new InvalidOperationException(
                "Người dùng chọn GHI DẠNG CHỮ cho nội dung này: không tạo field/kết nối. Hãy chèn đúng nội dung đó như chữ thường " +
                $"(ví dụ Range.InsertAfter hoặc Range.Text) rồi chạy lại: {Shorten(finding.Content)}"),
            _ => throw new ActiveContentApprovalRequiredException(finding)
        };
    }

    /// <summary>Inspects every string of an array in place (cell blocks written in one COM call).</summary>
    public static void InspectArray(Array array, ActiveContentContext context)
    {
        if (array.Length == 0)
        {
            return;
        }

        var rank = array.Rank;
        var indices = new int[rank];
        for (var d = 0; d < rank; d++)
        {
            indices[d] = array.GetLowerBound(d);
        }

        for (var n = 0; n < array.Length; n++)
        {
            if (array.GetValue(indices) is string s)
            {
                var checkedText = Inspect(s, context);
                if (!ReferenceEquals(checkedText, s))
                {
                    array.SetValue(checkedText, indices);
                }
            }

            for (var d = rank - 1; d >= 0; d--)
            {
                if (++indices[d] <= array.GetUpperBound(d))
                {
                    break;
                }

                indices[d] = array.GetLowerBound(d);
            }
        }
    }

    public static void ClearPending()
    {
        lock (Lock)
        {
            _pending = null;
        }
    }

    public static ActiveContentFinding? TakePending()
    {
        lock (Lock)
        {
            var pending = _pending;
            _pending = null;
            return pending;
        }
    }

    /// <summary>Grants <paramref name="decision"/> for exactly this content until the returned scope is disposed.</summary>
    public static IDisposable Grant(ActiveContentFinding finding, ActiveContentDecision decision)
    {
        var key = finding.Fingerprint;
        lock (Lock)
        {
            Granted[key] = Granted.TryGetValue(key, out var existing)
                ? (decision, existing.Count + 1)
                : (decision, 1);
        }

        return new GrantScope(key);
    }

    internal static string Shorten(string text)
    {
        var oneLine = text.Replace('\r', ' ').Replace('\n', ' ').Trim();
        return oneLine.Length > 200 ? oneLine[..200] + "…" : oneLine;
    }

    private sealed class GrantScope(string key) : IDisposable
    {
        private bool _disposed;

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            lock (Lock)
            {
                if (Granted.TryGetValue(key, out var grant))
                {
                    if (grant.Count <= 1)
                    {
                        Granted.Remove(key);
                    }
                    else
                    {
                        Granted[key] = (grant.Decision, grant.Count - 1);
                    }
                }
            }
        }
    }
}
