using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Word COM adapter running all Office Interop calls on the host STA UI thread.
/// Reads document layout context and selection formatting, applies native formatted edits,
/// marks changes with soft yellow shading, and supports 1-step Undo.
/// </summary>
public sealed partial class WordAdapter : IOfficeAdapter
{
    private const int SoftYellowWdColor = 254 + (249 << 8) + (195 << 16); // RGB(254, 249, 195) #FEF9C3
    private const int WdColorAutomatic = -16777216;
    private const float WdUndefinedFloat = 9999999f;

    private readonly dynamic _wordApp;
    private readonly Control _uiDispatcher;
    private string? _lastHighlightBookmarkId;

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

    private readonly object? _boundWindow;
    private readonly string _instanceId = Guid.NewGuid().ToString("N")[..8];

    /// <param name="boundWindow">
    /// The Word Window hosting this adapter's task pane. When given, every read/write targets that window's
    /// document and selection instead of whichever document is active, so several open files never mix.
    /// </param>
    public WordAdapter(object wordApplication, Control uiDispatcher, object? boundWindow = null)
    {
        _wordApp = wordApplication ?? throw new ArgumentNullException(nameof(wordApplication));
        _uiDispatcher = uiDispatcher ?? throw new ArgumentNullException(nameof(uiDispatcher));
        _boundWindow = boundWindow;
    }

    /// <summary>The document this adapter works on, or null when it was closed / none is open.</summary>
    private dynamic? TryGetDocument()
    {
        try
        {
            if (_boundWindow is not null)
            {
                return ((dynamic)_boundWindow).Document;
            }

            return (int)_wordApp.Documents.Count == 0 ? null : _wordApp.ActiveDocument;
        }
        catch
        {
            return null;
        }
    }

    private dynamic ActiveDoc()
    {
        return TryGetDocument() ?? throw new InvalidOperationException("Tài liệu Word của bảng chat này đã đóng.");
    }

    private dynamic GetSelection()
    {
        if (_boundWindow is not null)
        {
            try
            {
                return ((dynamic)_boundWindow).Selection;
            }
            catch
            {
                // Fall back to the application selection.
            }
        }

        return _wordApp.Selection;
    }

    public string? LinkedFolder { get; set; }

    public OfficeAppType AppType => OfficeAppType.Word;

    public string GetActiveDocumentPath()
    {
        return InvokeOnUi(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return "unsaved://Word";
                }

                dynamic doc = ActiveDoc();
                string? fullName = Convert.ToString((object?)doc.FullName);
                string? path = Convert.ToString((object?)doc.Path);
                if (string.IsNullOrWhiteSpace(fullName))
                {
                    return "unsaved://Word";
                }

                // Unsaved documents ("Document1") get a per-instance id so different blank documents never share history.
                return string.IsNullOrWhiteSpace(path) ? $"unsaved://Word/{fullName}/{_instanceId}" : fullName;
            }
            catch
            {
                return "unsaved://Word";
            }
        });
    }

    public Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return string.Empty;
                }

                dynamic doc = ActiveDoc();
                string docName = Convert.ToString((object?)doc.Name) ?? "Document";
                int paraCount = (int)doc.Paragraphs.Count;
                int tableCount = (int)doc.Tables.Count;

                var sb = new StringBuilder();
                sb.AppendLine($"Tài liệu: {docName} ({paraCount} đoạn, {tableCount} bảng)");

                int pinStart = -1;
                if (!string.IsNullOrEmpty(activePinId) && (bool)doc.Bookmarks.Exists(activePinId))
                {
                    pinStart = (int)doc.Bookmarks.Item(activePinId).Range.Start;
                }

                var included = 0;
                for (var i = 1; i <= paraCount && included < 25 && sb.Length < 3200; i++)
                {
                    dynamic p = doc.Paragraphs.Item(i);
                    dynamic pRange = p.Range;
                    var text = NormalizeWordText(Convert.ToString((object?)pRange.Text) ?? string.Empty);
                    if (string.IsNullOrWhiteSpace(text))
                    {
                        continue;
                    }

                    int outlineLevel = 10;
                    try { outlineLevel = (int)p.OutlineLevel; } catch { }
                    int pStart = (int)pRange.Start;

                    var isLeading = i <= 8;
                    var isHeading = outlineLevel < 10;
                    var isNearPin = pinStart >= 0 && Math.Abs(pStart - pinStart) <= 1200;

                    if (isLeading || isHeading || isNearPin)
                    {
                        var prefix = isHeading ? $"[Đề mục {outlineLevel}] " : $"[Đoạn {i}] ";
                        var snippet = text.Length > 260 ? text[..260] + "..." : text;
                        sb.AppendLine(prefix + snippet);
                        included++;
                    }
                }

                for (var t = 1; t <= Math.Min(tableCount, 2) && sb.Length < 3600; t++)
                {
                    dynamic tbl = doc.Tables.Item(t);
                    int rows = (int)tbl.Rows.Count;
                    int cols = (int)tbl.Columns.Count;
                    var headerCells = new List<string>();
                    for (var c = 1; c <= Math.Min(cols, 6); c++)
                    {
                        try
                        {
                            var cellText = NormalizeWordText(Convert.ToString((object?)tbl.Cell(1, c).Range.Text) ?? string.Empty);
                            headerCells.Add(cellText);
                        }
                        catch { }
                    }

                    sb.AppendLine($"[Bảng {t}: {rows}x{cols}] Cột: {string.Join(" | ", headerCells)}");
                }

                return sb.ToString().Trim();
            }
            catch
            {
                return string.Empty;
            }
        }));
    }

    public Task<PinnedSelection?> CaptureCurrentSelectionAsync()
    {
        return Task.FromResult(InvokeOnUi<PinnedSelection?>(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return null;
                }

                dynamic sel = GetSelection();
                string rawText = Convert.ToString((object?)sel.Text) ?? string.Empty;
                var cleaned = NormalizeWordText(rawText);
                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    return null;
                }

                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                dynamic range = sel.Range;

                while (true)
                {
                    string rangeText = Convert.ToString((object?)range.Text) ?? string.Empty;
                    if (string.IsNullOrEmpty(rangeText))
                    {
                        break;
                    }

                    if (rangeText.StartsWith('\r') || rangeText.StartsWith('\a'))
                    {
                        int prevStart = (int)range.Start;
                        range.MoveStart(1 /* wdCharacter */, 1);
                        if ((int)range.Start == prevStart || (int)range.Start >= (int)range.End)
                        {
                            break;
                        }
                    }
                    else if (rangeText.EndsWith('\r') || rangeText.EndsWith('\a'))
                    {
                        int prevEnd = (int)range.End;
                        range.MoveEnd(1 /* wdCharacter */, -1);
                        if ((int)range.End == prevEnd || (int)range.End <= (int)range.Start)
                        {
                            break;
                        }
                    }
                    else
                    {
                        break;
                    }
                }

                ActiveDoc().Bookmarks.Add(pinId, range);

                var formatSummary = ReadFormatSummary(range);
                var structured = ReadStructuredContent(range);
                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    cleaned,
                    "Vùng chọn Word",
                    words,
                    formatSummary,
                    structured);
            }
            catch
            {
                return null;
            }
        }));
    }

    public Task<bool> ReplacePinnedSelectionAsync(string pinId, string newText)
    {
        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return false;
                }

                dynamic doc = ActiveDoc();
                if (!(bool)doc.Bookmarks.Exists(pinId))
                {
                    return false;
                }

                dynamic undoRecord = _wordApp.UndoRecord;
                undoRecord.StartCustomRecord("Office AI Sửa văn bản");
                try
                {
                    ClearLastHighlightInternal(doc);
                    dynamic bookmark = doc.Bookmarks.Item(pinId);
                    dynamic range = bookmark.Range;

                    range = ApplyFormattedContent(doc, range, newText);
                    MarkSoftYellowHighlight(doc, range);
                    range.Select();

                    if ((bool)doc.Bookmarks.Exists(pinId))
                    {
                        doc.Bookmarks.Item(pinId).Delete();
                    }
                    return true;
                }
                finally
                {
                    undoRecord.EndCustomRecord();
                }
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task<bool> InsertAfterPinnedOrCursorAsync(string? pinId, string newText)
    {
        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return false;
                }

                dynamic doc = ActiveDoc();
                dynamic undoRecord = _wordApp.UndoRecord;
                undoRecord.StartCustomRecord("Office AI Chèn văn bản");
                try
                {
                    ClearLastHighlightInternal(doc);
                    dynamic anchorRange = !string.IsNullOrEmpty(pinId) && (bool)doc.Bookmarks.Exists(pinId)
                        ? doc.Bookmarks.Item(pinId).Range
                        : GetSelection().Range;

                    string? fontName = SafeGetFontName(anchorRange);
                    float fontSize = SafeGetFontSize(anchorRange);
                    int alignment = SafeGetAlignment(anchorRange);

                    anchorRange.Collapse(0 /* wdCollapseEnd */);
                    anchorRange.InsertAfter("\r");
                    anchorRange.Collapse(0 /* wdCollapseEnd */);

                    anchorRange = ApplyFormattedContent(doc, anchorRange, newText, fontName, fontSize, alignment);
                    MarkSoftYellowHighlight(doc, anchorRange);
                    anchorRange.Select();
                    return true;
                }
                finally
                {
                    undoRecord.EndCustomRecord();
                }
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task ReleasePinAsync(string pinId)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return true;
                }

                dynamic doc = ActiveDoc();
                if ((bool)doc.Bookmarks.Exists(pinId))
                {
                    doc.Bookmarks.Item(pinId).Delete();
                }
            }
            catch
            {
                // Ignore if document was closed.
            }

            return true;
        }));
    }

    public Task<bool> ClearLastHighlightAsync()
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return false;
                }

                dynamic doc = ActiveDoc();
                return ClearLastHighlightInternal(doc);
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task<bool> UndoLastActionAsync()
    {
        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return false;
                }

                ActiveDoc().Undo(1);
                _lastHighlightBookmarkId = null;
                return true;
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            if (TryGetDocument() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có tài liệu Word nào đang mở.");
            }

            dynamic doc = ActiveDoc();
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

                ClearLastHighlightInternal(doc);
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
                    app = _wordApp,
                    doc = doc,
                    selection = sel,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj))
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);

                if (!highlighted)
                {
                    MarkSoftYellowHighlight(doc, targetRange);
                }

                if (!string.IsNullOrEmpty(pinId) && (bool)doc.Bookmarks.Exists(pinId))
                {
                    doc.Bookmarks.Item(pinId).Delete();
                }

                undoRecord.EndCustomRecord();
                recordEnded = true;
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
                var inner = ex.InnerException ?? ex;
                return new ScriptExecutionResult(false, $"{inner.GetType().Name}: {inner.Message}");
            }
        }));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode, readOnlyQuery: true);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnBoundDocument(() =>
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
                    app = _wordApp,
                    doc = doc,
                    selection = sel,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj))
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
                var inner = ex.InnerException ?? ex;
                return new ScriptExecutionResult(false, $"{inner.GetType().Name}: {inner.Message}");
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
        }));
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
            var cols = rowData[r];
            for (var c = 0; c < Math.Min(cols.Count, maxCols); c++)
            {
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
                var cols = new List<string>();
                foreach (Match cm in HtmlCellRegex().Matches(rm.Groups[1].Value))
                {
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
            if (line.Contains('\t'))
            {
                rows.Add(line.Split('\t').Select(x => x.Trim()).ToList());
            }
        }

        return rows;
    }

    private void MarkSoftYellowHighlight(dynamic doc, dynamic range)
    {
        try
        {
            range.Font.Shading.BackgroundPatternColor = SoftYellowWdColor;
            _lastHighlightBookmarkId = "_OfficeAiHL_" + Guid.NewGuid().ToString("N")[..8];
            doc.Bookmarks.Add(_lastHighlightBookmarkId, range);
        }
        catch
        {
            // Ignore shading errors on unsupported ranges.
        }
    }

    private bool ClearLastHighlightInternal(dynamic doc)
    {
        var cleared = false;

        if (!string.IsNullOrEmpty(_lastHighlightBookmarkId))
        {
            try
            {
                if ((bool)doc.Bookmarks.Exists(_lastHighlightBookmarkId))
                {
                    dynamic bm = doc.Bookmarks.Item(_lastHighlightBookmarkId);
                    ClearRangeShading(bm.Range);
                    bm.Delete();
                    cleared = true;
                }
            }
            catch
            {
                // Continue scanning orphaned highlight bookmarks and selection fallback.
            }
            finally
            {
                _lastHighlightBookmarkId = null;
            }
        }

        // Scan and clear any orphaned _OfficeAiHL_* bookmarks (including from earlier sessions).
        var originalShowHidden = false;
        var showHiddenCaptured = false;
        try
        {
            originalShowHidden = (bool)doc.Bookmarks.ShowHidden;
            showHiddenCaptured = true;
            if (!originalShowHidden)
            {
                doc.Bookmarks.ShowHidden = true;
            }

            var hlNames = new List<string>();
            int bmCount = (int)doc.Bookmarks.Count;
            for (var i = 1; i <= bmCount; i++)
            {
                try
                {
                    string name = Convert.ToString((object?)doc.Bookmarks.Item(i).Name) ?? string.Empty;
                    if (name.StartsWith("_OfficeAiHL_", StringComparison.Ordinal))
                    {
                        hlNames.Add(name);
                    }
                }
                catch { }
            }

            foreach (var name in hlNames)
            {
                try
                {
                    if ((bool)doc.Bookmarks.Exists(name))
                    {
                        dynamic bm = doc.Bookmarks.Item(name);
                        ClearRangeShading(bm.Range);
                        bm.Delete();
                        cleared = true;
                    }
                }
                catch { }
            }
        }
        catch { }
        finally
        {
            if (showHiddenCaptured)
            {
                try { doc.Bookmarks.ShowHidden = originalShowHidden; } catch { }
            }
        }

        // Fallback: clear shading on current Word selection in case highlight bookmark was removed earlier.
        try
        {
            dynamic selRange = GetSelection().Range;
            if (ClearRangeShading(selRange))
            {
                cleared = true;
            }
        }
        catch { }

        return cleared;
    }

    private static bool ClearRangeShading(dynamic range)
    {
        var touched = false;
        var inTable = false;
        try { inTable = (bool)range.Information(12 /* wdWithInTable */); } catch { }

        // Level 1: Character & Range level shading (only clear SoftYellowWdColor).
        try
        {
            if ((int)range.Font.Shading.BackgroundPatternColor == SoftYellowWdColor)
            {
                ResetShadingObject(range.Font.Shading);
                touched = true;
            }
        }
        catch { }

        try
        {
            if ((int)range.Shading.BackgroundPatternColor == SoftYellowWdColor)
            {
                ResetShadingObject(range.Shading);
                touched = true;
            }
        }
        catch { }

        // Level 2: Paragraph level shading (only clear SoftYellowWdColor).
        try
        {
            dynamic paras = range.Paragraphs;
            try
            {
                if ((int)paras.Shading.BackgroundPatternColor == SoftYellowWdColor)
                {
                    ResetShadingObject(paras.Shading);
                    touched = true;
                }
            }
            catch { }

            int pCount = (int)paras.Count;
            for (var i = 1; i <= pCount; i++)
            {
                try
                {
                    dynamic p = paras.Item(i);
                    try
                    {
                        if ((int)p.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Shading);
                            touched = true;
                        }
                    }
                    catch { }

                    try
                    {
                        if ((int)p.Range.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Range.Shading);
                            touched = true;
                        }
                    }
                    catch { }

                    try
                    {
                        if ((int)p.Range.Font.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Range.Font.Shading);
                            touched = true;
                        }
                    }
                    catch { }
                }
                catch { }
            }
        }
        catch { }

        // Level 3: Table Cell level shading (preserve non-highlight cell backgrounds).
        if (inTable)
        {
            try
            {
                dynamic cells = range.Cells;
                int cellCount = (int)cells.Count;
                for (var c = 1; c <= cellCount; c++)
                {
                    try
                    {
                        dynamic cell = cells.Item(c);
                        if ((int)cell.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(cell.Shading);
                            try { ResetShadingObject(cell.Range.Font.Shading); } catch { }
                            try
                            {
                                cell.Range.Paragraphs.Shading.Texture = 0;
                                cell.Range.Paragraphs.Shading.BackgroundPatternColor = WdColorAutomatic;
                            }
                            catch { }
                            touched = true;
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        return touched;
    }

    private static void ResetShadingObject(dynamic shading)
    {
        shading.Texture = 0;
        shading.BackgroundPatternColor = WdColorAutomatic;
        shading.ForegroundPatternColor = WdColorAutomatic;
    }

    private static string ReadFormatSummary(dynamic range)
    {
        var parts = new List<string>();
        var fontName = SafeGetFontName(range);
        if (!string.IsNullOrEmpty(fontName)) parts.Add($"Font {fontName}");

        var fontSize = SafeGetFontSize(range);
        if (fontSize > 0 && fontSize < 1000f) parts.Add($"{fontSize:0.#}pt");

        var align = SafeGetAlignment(range) switch
        {
            0 => "Căn trái",
            1 => "Căn giữa",
            2 => "Căn phải",
            3 => "Căn đều 2 bên",
            _ => null
        };
        if (align is not null) parts.Add(align);

        try
        {
            if ((bool)range.Information(12 /* wdWithInTable */))
            {
                parts.Add("Nằm trong Bảng (Table)");
            }
        }
        catch { }

        return parts.Count > 0 ? string.Join(", ", parts) : "Định dạng mặc định Word";
    }

    private static string? ReadStructuredContent(dynamic range)
    {
        try
        {
            if ((bool)range.Information(12 /* wdWithInTable */) && (int)range.Tables.Count >= 1)
            {
                dynamic tbl = range.Tables.Item(1);
                int rows = Math.Min(15, (int)tbl.Rows.Count);
                int cols = Math.Min(8, (int)tbl.Columns.Count);
                var sb = new StringBuilder("<table>\n");
                for (var r = 1; r <= rows; r++)
                {
                    sb.Append("  <tr>");
                    for (var c = 1; c <= cols; c++)
                    {
                        var val = NormalizeWordText(Convert.ToString((object?)tbl.Cell(r, c).Range.Text) ?? string.Empty);
                        sb.Append($"<td>{val}</td>");
                    }
                    sb.AppendLine("</tr>");
                }
                sb.Append("</table>");
                return sb.ToString();
            }

            int wordCount = (int)range.Words.Count;
            if (wordCount > 120)
            {
                return null;
            }

            var inlineSb = new StringBuilder();
            var hasFormatting = false;
            foreach (dynamic w in range.Words)
            {
                string wt = Convert.ToString((object?)w.Text) ?? string.Empty;
                var bold = false;
                var italic = false;
                try { bold = (int)w.Bold == -1; } catch { }
                try { italic = (int)w.Italic == -1; } catch { }

                if (bold && italic)
                {
                    inlineSb.Append($"<b><i>{wt}</i></b>");
                    hasFormatting = true;
                }
                else if (bold)
                {
                    inlineSb.Append($"<b>{wt}</b>");
                    hasFormatting = true;
                }
                else if (italic)
                {
                    inlineSb.Append($"<i>{wt}</i>");
                    hasFormatting = true;
                }
                else
                {
                    inlineSb.Append(wt);
                }
            }

            return hasFormatting ? NormalizeWordText(inlineSb.ToString()) : null;
        }
        catch
        {
            return null;
        }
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

    private static string? SafeGetFontName(dynamic range)
    {
        try
        {
            string? name = Convert.ToString((object?)range.Font.Name);
            return string.IsNullOrWhiteSpace(name) ? null : name;
        }
        catch
        {
            return null;
        }
    }

    private static float SafeGetFontSize(dynamic range)
    {
        try
        {
            return Convert.ToSingle((object?)range.Font.Size);
        }
        catch
        {
            return WdUndefinedFloat;
        }
    }

    private static int SafeGetAlignment(dynamic range)
    {
        try
        {
            int val = (int)range.ParagraphFormat.Alignment;
            return val >= 0 && val <= 3 ? val : -1;
        }
        catch
        {
            return -1;
        }
    }

    /// <summary>
    /// Runs an operation that changes the document with the pane's own window active, because Word groups an edit into one undo step (Application.UndoRecord) and undoes it only for the active document.
    /// The window the user was looking at is re-activated afterwards (e.g. they switched documents while waiting).
    /// </summary>
    private T InvokeOnBoundDocument<T>(Func<T> action) => InvokeOnUi(() =>
    {
        dynamic? previous = null;
        if (_boundWindow is not null)
        {
            try
            {
                dynamic active = _wordApp.ActiveWindow;
                if (!IsSameComObject(active, _boundWindow))
                {
                    previous = active;
                    ((dynamic)_boundWindow).Activate();
                }
            }
            catch
            {
                previous = null;
            }
        }

        try
        {
            return action();
        }
        finally
        {
            if (previous is not null)
            {
                try { previous.Activate(); } catch { }
            }
        }
    });

    private static bool IsSameComObject(object a, object b)
    {
        if (ReferenceEquals(a, b))
        {
            return true;
        }

        IntPtr pa = IntPtr.Zero, pb = IntPtr.Zero;
        try
        {
            pa = System.Runtime.InteropServices.Marshal.GetIUnknownForObject(a);
            pb = System.Runtime.InteropServices.Marshal.GetIUnknownForObject(b);
            return pa == pb;
        }
        catch
        {
            return false;
        }
        finally
        {
            if (pa != IntPtr.Zero) System.Runtime.InteropServices.Marshal.Release(pa);
            if (pb != IntPtr.Zero) System.Runtime.InteropServices.Marshal.Release(pb);
        }
    }

    private T InvokeOnUi<T>(Func<T> action)
    {
        if (_uiDispatcher.IsHandleCreated)
        {
            return _uiDispatcher.InvokeRequired
                ? (T)_uiDispatcher.Invoke(action)
                : action();
        }

        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA && !_uiDispatcher.IsDisposed)
        {
            return action();
        }

        throw new InvalidOperationException("UI dispatcher chưa sẵn sàng để thực thi thao tác Word COM trên STA thread.");
    }

    private static string NormalizeWordText(string text)
    {
        return text
            .Replace("\r\a", "\n")
            .Replace('\r', '\n')
            .Replace('\v', '\n')
            .Replace('\f', '\n')
            .Replace("\a", string.Empty)
            .Trim();
    }

    private static string NormalizeForWordWrite(string text)
    {
        return text
            .Replace("\r\n", "\r")
            .Replace('\n', '\r')
            .Trim();
    }
}
