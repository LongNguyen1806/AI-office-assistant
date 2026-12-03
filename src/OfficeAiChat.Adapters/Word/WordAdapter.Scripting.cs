using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Documents;
using OfficeAiChat.Core.Performance;

namespace OfficeAiChat.Adapters;

public sealed partial class WordAdapter
{
    [GeneratedRegex(@"^#{1,6}\s+", RegexOptions.Multiline)]
    private static partial Regex MarkdownHeadingRegex();

    [GeneratedRegex(@"\*\*(.+?)\*\*", RegexOptions.Singleline)]
    private static partial Regex MarkdownBoldRegex();

    [GeneratedRegex(@"<(/?)(b|strong|i|em|u)>", RegexOptions.IgnoreCase)]
    private static partial Regex InlineFormatTagRegex();

    [GeneratedRegex(@"<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlBreakRegex();

    [GeneratedRegex(@"<center\b[^>]*>([\s\S]*?)</center>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlCenterRegex();

    [GeneratedRegex(@"<(p|div)\b([^>]*)>([\s\S]*?)</\1>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlBlockRegex();

    [GeneratedRegex(@"(?:align\s*=\s*[""']?|text-align\s*:\s*)(left|center|right|justify)\b", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlAlignRegex();

    [GeneratedRegex(@"<(?!(?:/?(?:b|strong|i|em|u)\b))/?[a-zA-Z][a-zA-Z0-9-]*(?:\s[^>]*)?>", RegexOptions.IgnoreCase)]
    private static partial Regex StripNonInlineTagsRegex();

    [GeneratedRegex(@"<tr\b[^>]*>([\s\S]*?)</tr>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlRowRegex();

    [GeneratedRegex(@"<t[dh]\b[^>]*>([\s\S]*?)</t[dh]>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlCellRegex();

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeScriptAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnBoundDocument(ScriptKeepAlive.GuardUserInput(WithoutScreenUpdating(() =>
        {
            if (TryGetDocument() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có tài liệu Word nào đang mở.");
            }

            dynamic doc = ActiveDoc();
            var runClock = Stopwatch.StartNew();
            long msMarking = 0, msScript = 0, msHighlight = 0;
            dynamic undoRecord = _wordApp.UndoRecord;
            undoRecord.StartCustomRecord("Office AI Công cụ");
            var recordEnded = false;

            try
            {
                // Anchor ensures the custom undo record is non-empty so Catch -> doc.Undo(1)
                // never rolls back the user's prior manual edit if the script fails before mutating doc.
                const string undoAnchor = "_OfficeAiUndoAnchor";
                doc.Bookmarks.Add(undoAnchor, doc.Range(0, 0));
                if ((bool)doc.Bookmarks.Exists(undoAnchor))
                {
                    doc.Bookmarks.Item(undoAnchor).Delete();
                }

                BeginEditMarking(doc);
                msMarking = runClock.ElapsedMilliseconds;
                dynamic sel = GetSelection();
                dynamic targetRange = !string.IsNullOrEmpty(pinId) && (bool)doc.Bookmarks.Exists(pinId)
                    ? doc.Bookmarks.Item(pinId).Range
                    : sel.Range;

                var highlighted = false;
                void HighlightFn(object target)
                {
                    MarkSoftYellowHighlight(doc, target);
                    highlighted = true;
                }

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _wordApp,
                    doc = doc,
                    selection = sel,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    wd = new WordScriptToolkit((object)_wordApp, (object)doc, HighlightFn, isReadOnly: false),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var before = runClock.ElapsedMilliseconds;
                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
                msScript = runClock.ElapsedMilliseconds - before;

                if (!highlighted)
                {
                    MarkSoftYellowHighlight(doc, targetRange);
                }

                msHighlight = runClock.ElapsedMilliseconds - before - msScript;

                if (!string.IsNullOrEmpty(pinId) && (bool)doc.Bookmarks.Exists(pinId))
                {
                    doc.Bookmarks.Item(pinId).Delete();
                }

                undoRecord.EndCustomRecord();
                recordEnded = true;
                PerfLog.Record("ScriptRun", "Word", runClock.ElapsedMilliseconds, 700, counts: new Dictionary<string, long>
                {
                    ["msMarking"] = msMarking,
                    ["msScript"] = msScript,
                    ["msHighlight"] = msHighlight,
                });
                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                if (!recordEnded)
                {
                    try { undoRecord.EndCustomRecord(); } catch { }
                }

                try { doc.Undo(1); } catch { }
                _lastHighlightBookmarkId = null;
                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
        }))));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeQueryAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode, readOnlyQuery: true);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnBoundDocument(ScriptKeepAlive.GuardUserInput(() =>
        {
            if (TryGetDocument() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có tài liệu Word nào đang mở.");
            }

            dynamic doc = ActiveDoc();
            dynamic undoRecord = _wordApp.UndoRecord;
            undoRecord.StartCustomRecord("Office AI Truy vấn");
            var recordEnded = false;
            try
            {
                const string undoAnchor = "_OfficeAiQueryAnchor";
                doc.Bookmarks.Add(undoAnchor, doc.Range(0, 0));
                if ((bool)doc.Bookmarks.Exists(undoAnchor))
                {
                    doc.Bookmarks.Item(undoAnchor).Delete();
                }

                dynamic sel = GetSelection();
                dynamic targetRange = !string.IsNullOrEmpty(pinId) && (bool)doc.Bookmarks.Exists(pinId)
                    ? doc.Bookmarks.Item(pinId).Range
                    : sel.Range;

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _wordApp,
                    doc = doc,
                    selection = sel,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    wd = new WordScriptToolkit((object)_wordApp, (object)doc, onAfterWrite: null, isReadOnly: true),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals, OfficeScriptRunner.QueryTimeBudget);
                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(
                    true,
                    null,
                    string.IsNullOrEmpty(output) ? "(Script truy vấn hoàn tất nhưng không trả về nội dung nào.)" : output);
            }
            catch (Exception ex)
            {
                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
            finally
            {
                if (!recordEnded)
                {
                    try { undoRecord.EndCustomRecord(); } catch { }
                }

                // Roll back any accidental document mutations made during a read-only <office_query>.
                try { doc.Undo(1); } catch { }
            }
        })));
    }

    private dynamic ApplyFormattedContent(
        dynamic doc,
        dynamic range,
        string rawContent,
        string? fallbackFontName = null,
        float fallbackFontSize = WdUndefinedFloat,
        int fallbackAlignment = -1)
    {
        var fontName = SafeGetFontName(range) ?? fallbackFontName;
        var fontSize = SafeGetFontSize(range);
        if (Math.Abs(fontSize - WdUndefinedFloat) < 1f)
        {
            fontSize = fallbackFontSize;
        }
        var alignment = SafeGetAlignment(range);
        if (alignment < 0)
        {
            alignment = fallbackAlignment;
        }

        var normalizedInput = CleanStrayMarkdown(rawContent);

        if ((bool)range.Information(12 /* wdWithInTable */)
            && (int)range.Tables.Count >= 1
            && (normalizedInput.Contains("<tr>", StringComparison.OrdinalIgnoreCase)
                || normalizedInput.Contains('\t')))
        {
            if (TryApplyToWordTable(range.Tables.Item(1), normalizedInput))
            {
                return range;
            }
        }

        var (inlineText, paragraphAlignments) = ParseBlockHtml(normalizedInput);
        var (plainText, spans) = ParseInlineTags(inlineText);
        var wordText = plainText.Replace("\r\n", "\r").Replace('\n', '\r');

        int exactStart = (int)range.Start;
        range.Text = wordText;
        range = doc.Range(exactStart, exactStart + wordText.Length);

        if (!string.IsNullOrEmpty(fontName))
        {
            try { range.Font.Name = fontName; } catch { }
        }
        if (fontSize > 0 && fontSize < 1000f)
        {
            try { range.Font.Size = fontSize; } catch { }
        }
        if (alignment >= 0 && alignment <= 3)
        {
            try { range.ParagraphFormat.Alignment = alignment; } catch { }
        }

        if (paragraphAlignments.Any(a => a.HasValue))
        {
            try
            {
                int pCount = (int)range.Paragraphs.Count;
                for (var idx = 0; idx < Math.Min(pCount, paragraphAlignments.Count); idx++)
                {
                    ScriptKeepAlive.Pulse();
                    if (paragraphAlignments[idx] is int alignVal)
                    {
                        range.Paragraphs.Item(idx + 1).Alignment = alignVal;
                    }
                }
            }
            catch { }
        }

        if (spans.Count > 0)
        {
            try
            {
                range.Font.Bold = 0;
                range.Font.Italic = 0;
                range.Font.Underline = 0;
            }
            catch { }

            int baseStart = (int)range.Start;
            int rangeEnd = (int)range.End;
            foreach (var span in spans)
            {
                ScriptKeepAlive.Pulse();
                var start = baseStart + span.Start;
                var end = Math.Min(rangeEnd, start + span.Length);
                if (end <= start)
                {
                    continue;
                }

                dynamic sub = doc.Range(start, end);
                if (span.Bold) sub.Font.Bold = -1;
                if (span.Italic) sub.Font.Italic = -1;
                if (span.Underline) sub.Font.Underline = 1;
            }
        }

        return range;
    }

    private static bool TryApplyToWordTable(dynamic table, string htmlOrTabbed)
    {
        var rowData = ExtractTableRows(htmlOrTabbed);
        if (rowData.Count == 0)
        {
            return false;
        }

        int maxRows = Math.Min(rowData.Count, (int)table.Rows.Count);
        int maxCols = (int)table.Columns.Count;
        for (var r = 0; r < maxRows; r++)
        {
            ScriptKeepAlive.Pulse();
            var cols = rowData[r];
            for (var c = 0; c < Math.Min(cols.Count, maxCols); c++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    var (plain, _) = ParseInlineTags(cols[c]);
                    table.Cell(r + 1, c + 1).Range.Text = NormalizeForWordWrite(plain);
                }
                catch { }
            }
        }

        return true;
    }

    private static List<List<string>> ExtractTableRows(string input)
    {
        var rows = new List<List<string>>();
        var rowMatches = HtmlRowRegex().Matches(input);
        if (rowMatches.Count > 0)
        {
            foreach (Match rm in rowMatches)
            {
                ScriptKeepAlive.Pulse();
                var cols = new List<string>();
                foreach (Match cm in HtmlCellRegex().Matches(rm.Groups[1].Value))
                {
                    ScriptKeepAlive.Pulse();
                    cols.Add(cm.Groups[1].Value.Trim());
                }
                if (cols.Count > 0)
                {
                    rows.Add(cols);
                }
            }
            return rows;
        }

        foreach (var line in input.Replace("\r\n", "\n").Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            ScriptKeepAlive.Pulse();
            if (line.Contains('\t'))
            {
                rows.Add(line.Split('\t').Select(x => x.Trim()).ToList());
            }
        }

        return rows;
    }

    private static string CleanStrayMarkdown(string raw)
    {
        var cleaned = MarkdownHeadingRegex().Replace(raw.Trim(), string.Empty);
        cleaned = MarkdownBoldRegex().Replace(cleaned, "<b>$1</b>");
        return cleaned.Replace("`", string.Empty);
    }

    private static (string CombinedInlineText, List<int?> ParagraphAlignments) ParseBlockHtml(string input)
    {
        var normalized = HtmlBreakRegex().Replace(input.Replace("\r\n", "\n"), "\n");
        normalized = HtmlCenterRegex().Replace(normalized, "<p align=\"center\">$1</p>");

        var lines = new List<string>();
        var alignments = new List<int?>();

        void AddLines(string segment, int? align)
        {
            var stripped = StripNonInlineTagsRegex().Replace(segment, string.Empty);
            stripped = DecodeBasicEntities(stripped);
            foreach (var rawLine in stripped.Split('\n'))
            {
                ScriptKeepAlive.Pulse();
                var trimmed = rawLine.Trim();
                if (trimmed.Length == 0)
                {
                    continue;
                }

                lines.Add(trimmed);
                alignments.Add(align);
            }
        }

        var lastIndex = 0;
        foreach (Match m in HtmlBlockRegex().Matches(normalized))
        {
            ScriptKeepAlive.Pulse();
            if (m.Index > lastIndex)
            {
                AddLines(normalized[lastIndex..m.Index], null);
            }

            var align = ParseAlignmentAttribute(m.Groups[2].Value);
            AddLines(m.Groups[3].Value, align);
            lastIndex = m.Index + m.Length;
        }

        if (lastIndex < normalized.Length)
        {
            AddLines(normalized[lastIndex..], null);
        }

        return (string.Join("\n", lines), alignments);
    }

    private static int? ParseAlignmentAttribute(string attrs)
    {
        if (string.IsNullOrWhiteSpace(attrs))
        {
            return null;
        }

        var match = HtmlAlignRegex().Match(attrs);
        if (!match.Success)
        {
            return null;
        }

        return match.Groups[1].Value.ToLowerInvariant() switch
        {
            "left" => 0,
            "center" => 1,
            "right" => 2,
            "justify" => 3,
            _ => null
        };
    }

    private static string DecodeBasicEntities(string s)
    {
        return s
            .Replace("&nbsp;", " ", StringComparison.OrdinalIgnoreCase)
            .Replace("&amp;", "&", StringComparison.OrdinalIgnoreCase)
            .Replace("&lt;", "<", StringComparison.OrdinalIgnoreCase)
            .Replace("&gt;", ">", StringComparison.OrdinalIgnoreCase)
            .Replace("&quot;", "\"", StringComparison.OrdinalIgnoreCase)
            .Replace("&#39;", "'", StringComparison.OrdinalIgnoreCase);
    }

    private static (string PlainText, List<(int Start, int Length, bool Bold, bool Italic, bool Underline)> Spans) ParseInlineTags(string input)
    {
        var sb = new StringBuilder();
        var spans = new List<(int Start, int Length, bool Bold, bool Italic, bool Underline)>();
        var boldDepth = 0;
        var italicDepth = 0;
        var underlineDepth = 0;
        var lastIndex = 0;

        foreach (Match m in InlineFormatTagRegex().Matches(input))
        {
            ScriptKeepAlive.Pulse();
            if (m.Index > lastIndex)
            {
                var segment = input[lastIndex..m.Index];
                if (segment.Length > 0)
                {
                    var start = sb.Length;
                    sb.Append(segment);
                    if (boldDepth > 0 || italicDepth > 0 || underlineDepth > 0)
                    {
                        spans.Add((start, segment.Length, boldDepth > 0, italicDepth > 0, underlineDepth > 0));
                    }
                }
            }

            var isClosing = m.Groups[1].Value == "/";
            var tag = m.Groups[2].Value.ToLowerInvariant();
            switch (tag)
            {
                case "b":
                case "strong":
                    boldDepth = isClosing ? Math.Max(0, boldDepth - 1) : boldDepth + 1;
                    break;
                case "i":
                case "em":
                    italicDepth = isClosing ? Math.Max(0, italicDepth - 1) : italicDepth + 1;
                    break;
                case "u":
                    underlineDepth = isClosing ? Math.Max(0, underlineDepth - 1) : underlineDepth + 1;
                    break;
            }

            lastIndex = m.Index + m.Length;
        }

        if (lastIndex < input.Length)
        {
            var tail = input[lastIndex..];
            var start = sb.Length;
            sb.Append(tail);
            if (boldDepth > 0 || italicDepth > 0 || underlineDepth > 0)
            {
                spans.Add((start, tail.Length, boldDepth > 0, italicDepth > 0, underlineDepth > 0));
            }
        }

        return (sb.ToString(), spans);
    }
}
