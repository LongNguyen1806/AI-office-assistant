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

/// <summary>
/// Word COM adapter running all Office Interop calls on the host STA UI thread.
/// Reads document layout context and selection formatting, applies native formatted edits,
/// marks changes with Word's yellow highlighter (a layer apart from shading), and supports 1-step Undo.
/// </summary>
public sealed partial class WordAdapter : IOfficeAdapter
{
    /// <summary>Old marking (Font.Shading #FEF9C3): still cleared from documents edited by earlier versions.</summary>
    private const int SoftYellowWdColor = 254 + (249 << 8) + (195 << 16); // RGB(254, 249, 195) #FEF9C3
    private const int WdYellowHighlight = 7; // wdYellow
    private const int WdUndefined = 9999999;
    private const string HighlightBookmarkPrefix = "_OfficeAiHL_";

    /// <summary>
    /// Marks made with the highlighter (this version): clearing one is a single HighlightColorIndex = 0. Bookmarks with
    /// only <see cref="HighlightBookmarkPrefix"/> come from older versions, which may have painted soft-yellow shading
    /// that needs the slower shading clean-up.
    /// </summary>
    private const string HighlighterMarkPrefix = HighlightBookmarkPrefix + "h_";

    /// <summary>The user's own highlighter marks inside an AI-marked range ("_OfficeAiHK_{color}_{id}"), restored on clear.</summary>
    private const string KeepHighlightPrefix = "_OfficeAiHK_";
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

    public string? SandboxOutputFolder { get; set; }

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

                dynamic doc = ActiveDoc();
                dynamic sel = GetSelection();
                var pinClock = Stopwatch.StartNew();
                long msText = 0, msTrim = 0, msFormat = 0, msStructure = 0, msImages = 0;
                string rawText = Convert.ToString((object?)sel.Text) ?? string.Empty;
                var cleaned = NormalizeWordText(rawText);
                msText = pinClock.ElapsedMilliseconds;

                int selInlineCount = 0;
                int selShapeCount = 0;
                try { selInlineCount = (int)sel.InlineShapes.Count; } catch { }
                try { selShapeCount = (int)sel.ShapeRange.Count; } catch { }

                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    if (selInlineCount == 0 && selShapeCount == 0)
                    {
                        return null;
                    }

                    return CaptureVisualSelectionOnUi(doc, sel, selInlineCount, selShapeCount);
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

                try { doc.Bookmarks.Add(pinId, range); } catch { }
                msTrim = pinClock.ElapsedMilliseconds;

                var formatSummary = ReadFormatSummary(range);
                msFormat = pinClock.ElapsedMilliseconds;
                var structured = ReadStructuredContent(range);
                msStructure = pinClock.ElapsedMilliseconds;
                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;

                IReadOnlyList<OfficeImagePayload>? attachedImages = null;
                try
                {
                    int rangeInlineCount = 0;
                    try { rangeInlineCount = (int)range.InlineShapes.Count; } catch { }
                    if (rangeInlineCount > 0 || selShapeCount > 0)
                    {
                        // One picture at a time: the WordOpenXML of the whole selection carries every picture in it
                        // (tens of MB in a photo report, rule R9).
                        var extracted = new List<OfficeImagePayload>();
                        // B6: the first picture always, more while time allows. Each costs ~100 ms of COM plus a few
                        // hundred ms of decoding/resizing in .NET (measured on W-L), so the allowance is small.
                        // The budget counts attempts, not successes: a picture that cannot be extracted (linked, an
                        // unsupported format) must not make the loop try every picture of a long selection.
                        var imageBudget = TimeBudget.Start(200);
                        var attempts = 0;
                        foreach (dynamic ils in range.InlineShapes)
                        {
                            ScriptKeepAlive.Pulse();
                            if (extracted.Count >= 4 || attempts >= 6 || (attempts > 0 && imageBudget.Expired)) break;
                            attempts++;
                            try
                            {
                                string? xml = Convert.ToString((object?)ils.Range.WordOpenXML);
                                extracted.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{extracted.Count + 1}", "Hình trong vùng ghim", maxImages: 1));
                            }
                            catch { }
                        }

                        if (extracted.Count == 0 && selShapeCount > 0)
                        {
                            foreach (dynamic shp in sel.ShapeRange)
                            {
                                ScriptKeepAlive.Pulse();
                                if (extracted.Count >= 4) break;
                                try
                                {
                                    string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                                    extracted.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{extracted.Count + 1}", "Hình trong vùng ghim", maxImages: 1));
                                }
                                catch { }
                            }
                        }

                        if (extracted.Count > 0)
                        {
                            attachedImages = extracted;
                        }
                    }
                }
                catch { }

                msImages = pinClock.ElapsedMilliseconds;
                PerfLog.Record("CaptureSelection", "Word", msImages, 1000, counts: new Dictionary<string, long>
                {
                    ["chars"] = cleaned.Length,
                    ["images"] = attachedImages?.Count ?? 0,
                    ["msText"] = msText,
                    ["msTrim"] = msTrim - msText,
                    ["msFormat"] = msFormat - msTrim,
                    ["msStructure"] = msStructure - msFormat,
                    ["msImages"] = msImages - msStructure,
                });

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    cleaned,
                    "Vùng chọn Word",
                    words,
                    formatSummary,
                    structured,
                    attachedImages);
            }
            catch
            {
                return null;
            }
        }));
    }

    public async Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync()
    {
        var total = Stopwatch.StartNew();
        string? savedPath = null;
        try { savedPath = InvokeOnUi(() => SavedFilePath(TryGetDocument())); } catch { }
        int? pageCount = null;
        if (savedPath is not null)
        {
            pageCount = (await Task.Run(() => WordPackageIndex.TryGet(savedPath)).ConfigureAwait(false))?.PageCount;
        }

        var result = InvokeOnUi<IReadOnlyList<VisualItemDescriptor>>(() =>
        {
            if (TryGetDocument() is null)
            {
                return [];
            }

            dynamic doc = ActiveDoc();
            IReadOnlyList<VisualItemDescriptor> listed = ListWordVisualsOnUi(doc, 30, TimeBudget.Start(600));
            var items = listed.ToList();

            // Pages are always inspectable, so list them too: the agent can pick page:N in the same step instead of
            // guessing the ID. The page count is not asked from Word (ComputeStatistics lays out the whole document,
            // seconds on a long one); it comes from the saved file, else the first pages are listed without a total.
            var shown = Math.Min(pageCount ?? MaxListedPages, MaxListedPages);
            for (var p = 1; p <= shown; p++)
            {
                items.Add(new VisualItemDescriptor($"page:{p}", "Page", pageCount is int n ? $"Trang {p}/{n}" : $"Trang {p}", $"Trang {p}"));
            }

            return items;
        });

        PerfLog.Record("ListVisuals", "Word", total.ElapsedMilliseconds, 1000, counts: new Dictionary<string, long> { ["items"] = result.Count });
        return result;
    }

    private const int MaxListedPages = 20;

    public Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default)
    {
        return Task.FromResult(InvokeOnUi<OfficeImagePayload?>(() =>
        {
            if (TryGetDocument() is null || string.IsNullOrWhiteSpace(visualId))
            {
                return null;
            }

            return ExtractWordVisualOnUi(ActiveDoc(), visualId.Trim());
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
                    BeginEditMarking(doc);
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
                    BeginEditMarking(doc);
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

    /// <summary>
    /// Marks what the AI just wrote with Word's yellow highlighter. The old marking painted Font.Shading over the range:
    /// it overwrote shading the AI had set (grey code backgrounds), and "Xong" could only clear paragraphs
    /// whose shading was uniformly yellow, so every paragraph that also held other shading stayed yellow. The
    /// highlighter is a separate layer: one call clears it for any range, and shading is never touched. Highlights the
    /// user already had inside the range are remembered (hidden bookmarks) and put back on clear.
    /// </summary>
    private void MarkSoftYellowHighlight(dynamic doc, dynamic range)
    {
        try
        {
            range.HighlightColorIndex = WdYellowHighlight;
            _lastHighlightBookmarkId = HighlighterMarkPrefix + Guid.NewGuid().ToString("N")[..8];
            doc.Bookmarks.Add(_lastHighlightBookmarkId, range);
        }
        catch
        {
            // Ignore highlight errors on unsupported ranges.
        }
    }

    /// <summary>
    /// Before an AI edit: clear the previous AI mark, then remember the user's own highlighter marks of the whole
    /// document. Remembering them here — not when marking — matters: text the AI inserts next to a highlighted
    /// paragraph inherits that highlight (Word's typing behaviour), and the AI's own earlier marks are yellow too; read
    /// at marking time, both were taken for the user's highlights and put back after "Xong".
    /// </summary>
    private void BeginEditMarking(dynamic doc)
    {
        ClearLastHighlightInternal(doc);
        try { PreserveUserHighlights(doc, doc.Content); } catch { }
    }

    /// <summary>
    /// Text of each remembered highlight, by keep-bookmark name. A bookmark grows when text is inserted at its start
    /// (the AI inserting right before the user's highlighted paragraph), so on restore only this text is re-highlighted.
    /// </summary>
    private readonly Dictionary<string, string> _keptHighlightText = new(StringComparer.Ordinal);

    /// <summary>Allowance for remembering the user's highlights before an edit (B2 / rule R3).</summary>
    internal const int PreserveHighlightsBudgetMs = 250;

    /// <summary>At most this many remembered highlight spans (each is one hidden bookmark).</summary>
    internal const int MaxKeptHighlights = 300;

    /// <summary>A mixed-colour stretch up to this length is split into words; a longer one into paragraphs first.</summary>
    private const int WordSplitMaxChars = 3000;

    /// <summary>
    /// Remembers the user's own highlighter marks in <paramref name="range"/> (not earlier AI marks).
    /// Large documents: Word reports a document with tables as "mixed" and Find can return the whole document as one
    /// highlighted stretch, so a stretch is never walked word by word when it is long (rule R4): it is split into
    /// paragraphs, and only short mixed paragraphs into words. Neighbouring pieces of one colour are kept as one span,
    /// and the whole walk stops at <see cref="PreserveHighlightsBudgetMs"/> (what was not reached is not remembered;
    /// the [perf] log says so).
    /// </summary>
    private void PreserveUserHighlights(dynamic doc, dynamic range)
    {
        int existing;
        try { existing = Convert.ToInt32((object)range.HighlightColorIndex); } catch { return; }
        if (existing == 0)
        {
            return; // nothing highlighted in the range: the common case, one COM call
        }

        var total = System.Diagnostics.Stopwatch.StartNew();
        var budget = TimeBudget.Start(PreserveHighlightsBudgetMs);
        List<(int Start, int End)> aiMarks = MarkedSpans(doc, HighlightBookmarkPrefix);
        int start = (int)range.Start, end = (int)range.End;
        int kept = 0, pieces = 0;
        int spanStart = -1, spanEnd = -1, spanColor = 0;

        void KeepSpan(int s, int e, int color)
        {
            if (kept >= MaxKeptHighlights)
            {
                return;
            }

            try
            {
                var name = $"{KeepHighlightPrefix}{color}_{Guid.NewGuid().ToString("N")[..8]}";
                dynamic keptRange = doc.Range(s, e);
                doc.Bookmarks.Add(name, keptRange);
                _keptHighlightText[name] = Convert.ToString((object?)keptRange.Text) ?? string.Empty;
                kept++;
            }
            catch { }
        }

        void Flush()
        {
            if (spanColor > 0 && spanEnd > spanStart)
            {
                KeepSpan(spanStart, spanEnd, spanColor);
            }

            spanColor = 0;
            spanStart = spanEnd = -1;
        }

        void Add(int s, int e, int color)
        {
            pieces++;
            s = Math.Max(s, start);
            e = Math.Min(e, end);
            if (e <= s)
            {
                return;
            }

            if (color is <= 0 or WdUndefined || aiMarks.Any(m => s >= m.Start && e <= m.End))
            {
                Flush();
                return;
            }

            if (color == spanColor && s <= spanEnd + 1)
            {
                spanEnd = Math.Max(spanEnd, e);
                return;
            }

            Flush();
            (spanStart, spanEnd, spanColor) = (s, e, color);
        }

        void AddWords(dynamic part)
        {
            foreach (dynamic word in part.Words)
            {
                ScriptKeepAlive.Pulse();
                if (budget.Expired) return;
                try { Add((int)word.Start, (int)word.End, Convert.ToInt32((object)word.HighlightColorIndex)); } catch { }
            }
        }

        void AddMixed(dynamic part, int s, int e)
        {
            if (e - s <= WordSplitMaxChars)
            {
                AddWords(part);
                return;
            }

            foreach (dynamic para in part.Paragraphs)
            {
                ScriptKeepAlive.Pulse();
                if (budget.Expired) return;
                try
                {
                    dynamic pr = para.Range;
                    int ps = (int)pr.Start, pe = (int)pr.End;
                    int color = Convert.ToInt32((object)pr.HighlightColorIndex);
                    if (color != WdUndefined)
                    {
                        Add(ps, pe, color);
                    }
                    else if (pe - ps <= WordSplitMaxChars)
                    {
                        AddWords(pr);
                    }
                    else
                    {
                        Flush(); // a huge mixed paragraph: not remembered (would cost a word-by-word walk)
                    }
                }
                catch { }
            }
        }

        if (existing != WdUndefined)
        {
            Add(start, end, existing); // the whole range carries one highlight colour
            Flush();
            return;
        }

        // Mixed: walk the highlighted runs (Find on highlight).
        try
        {
            dynamic r = range.Duplicate;
            dynamic find = r.Find;
            find.ClearFormatting();
            find.Text = string.Empty;
            find.Highlight = 1;
            find.Format = true;
            find.Forward = true;
            find.Wrap = 0; // wdFindStop
            for (var guard = 0; guard < 2000 && !budget.Expired && (bool)find.Execute(); guard++)
            {
                ScriptKeepAlive.Pulse();
                int rs = (int)r.Start, re = (int)r.End;
                if (rs >= end || re <= rs)
                {
                    break;
                }

                int color = Convert.ToInt32((object)r.HighlightColorIndex);
                if (color == WdUndefined)
                {
                    AddMixed(r, rs, re);
                }
                else
                {
                    Add(rs, re, color);
                }

                r.SetRange(re, re); // continue after this run (the run may have been split above)
            }
        }
        catch
        {
            // Best effort: never fail the edit over remembering highlights.
        }

        Flush();
        PerfLog.Record("PreserveUserHighlights", "Word", total.ElapsedMilliseconds, PreserveHighlightsBudgetMs, budget.WasHit,
            new Dictionary<string, long> { ["pieces"] = pieces, ["kept"] = kept, ["docChars"] = end - start });
    }

    private static List<(int Start, int End)> MarkedSpans(dynamic doc, string prefix)
    {
        var spans = new List<(int, int)>();
        foreach (string name in (List<string>)BookmarkNames(doc, prefix))
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic r = doc.Bookmarks.Item(name).Range;
                spans.Add(((int)r.Start, (int)r.End));
            }
            catch { }
        }

        return spans;
    }

    /// <summary>Names of the (hidden) bookmarks starting with <paramref name="prefix"/>.</summary>
    private static List<string> BookmarkNames(dynamic doc, string prefix)
    {
        var names = new List<string>();
        var original = false;
        var captured = false;
        try
        {
            original = (bool)doc.Bookmarks.ShowHidden;
            captured = true;
            if (!original)
            {
                doc.Bookmarks.ShowHidden = true;
            }

            int count = (int)doc.Bookmarks.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    string name = Convert.ToString((object?)doc.Bookmarks.Item(i).Name) ?? string.Empty;
                    if (name.StartsWith(prefix, StringComparison.Ordinal))
                    {
                        names.Add(name);
                    }
                }
                catch { }
            }
        }
        catch { }
        finally
        {
            if (captured)
            {
                try { doc.Bookmarks.ShowHidden = original; } catch { }
            }
        }

        return names;
    }

    /// <summary>
    /// Removes an AI mark: the highlighter — one call, like selecting the text and choosing "No Color" — and, only for
    /// a mark left by an older version (<paramref name="legacy"/>), the soft-yellow shading it may have painted.
    /// </summary>
    private static void ClearMark(dynamic range, bool legacy)
    {
        try
        {
            // A bookmark cannot hold the document's final paragraph mark, but a mark over the whole document (or up to
            // its end) highlighted it too: extend to the real end so no yellow mark is left after the last paragraph.
            dynamic content = range.Document.Content;
            if ((int)range.End >= (int)content.End - 1)
            {
                range = range.Document.Range((int)range.Start, (int)content.End);
            }
        }
        catch { }

        try { range.HighlightColorIndex = 0; } catch { }
        if (legacy && MayHoldSoftYellowShading(range))
        {
            ClearRangeShading(range);
        }
    }

    /// <summary>
    /// Cheap pre-check (a few reads for the whole range) before the paragraph-by-paragraph shading clean-up: only a
    /// range whose shading is soft yellow, or mixed (soft yellow next to other shading), can need it.
    /// </summary>
    private static bool MayHoldSoftYellowShading(dynamic range)
    {
        foreach (var read in new Func<int>[]
                 {
                     () => (int)range.Font.Shading.BackgroundPatternColor,
                     () => (int)range.ParagraphFormat.Shading.BackgroundPatternColor,
                     () => (int)range.Shading.BackgroundPatternColor
                 })
        {
            try
            {
                var color = read();
                if (color is SoftYellowWdColor or WdUndefined)
                {
                    return true;
                }
            }
            catch
            {
                return true; // unknown: let the clean-up decide
            }
        }

        return false;
    }

    /// <summary>Names of the hidden AI-highlight and keep bookmarks, read in one pass (ShowHidden toggled once).</summary>
    private static (List<string> Marks, List<string> Keeps) MarkBookmarkNames(dynamic doc)
    {
        var marks = new List<string>();
        var keeps = new List<string>();
        var original = false;
        var captured = false;
        try
        {
            original = (bool)doc.Bookmarks.ShowHidden;
            captured = true;
            if (!original)
            {
                doc.Bookmarks.ShowHidden = true;
            }

            int count = (int)doc.Bookmarks.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    string name = Convert.ToString((object?)doc.Bookmarks.Item(i).Name) ?? string.Empty;
                    if (name.StartsWith(HighlightBookmarkPrefix, StringComparison.Ordinal)) marks.Add(name);
                    else if (name.StartsWith(KeepHighlightPrefix, StringComparison.Ordinal)) keeps.Add(name);
                }
                catch { }
            }
        }
        catch { }
        finally
        {
            if (captured)
            {
                try { doc.Bookmarks.ShowHidden = original; } catch { }
            }
        }

        return (marks, keeps);
    }

    /// <summary>Puts back the user's own highlights remembered before the AI edit.</summary>
    private void RestoreUserHighlights(dynamic doc, IEnumerable<string> keepNames)
    {
        foreach (string name in keepNames)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic bm = doc.Bookmarks.Item(name);
                var parts = name[KeepHighlightPrefix.Length..].Split('_');
                if (int.TryParse(parts[0], out var color) && color > 0)
                {
                    dynamic? target = bm.Range;
                    if (_keptHighlightText.TryGetValue(name, out var original) && original.Length > 0)
                    {
                        // The bookmark may have grown around text the AI inserted: re-highlight only the original text.
                        // Table text has more characters than positions ("\r\a" cell ends), so locate the original from
                        // the end it is anchored to rather than by character offset across the whole range.
                        var now = Convert.ToString((object?)target.Text) ?? string.Empty;
                        int start = (int)target.Start, end = (int)target.End;
                        if (now.EndsWith(original, StringComparison.Ordinal))
                        {
                            target = doc.Range(end - original.Length, end); // the AI inserted before it (the usual case)
                        }
                        else if (now.StartsWith(original, StringComparison.Ordinal))
                        {
                            target = doc.Range(start, start + original.Length); // the AI inserted after it
                        }
                        else if (now.IndexOf(original, StringComparison.Ordinal) is var at and >= 0 && now.Length == end - start)
                        {
                            target = doc.Range(start + at, start + at + original.Length);
                        }
                        else if (!string.Equals(now, original, StringComparison.Ordinal))
                        {
                            target = null; // the AI rewrote that text: nothing of the user's left to restore exactly
                        }
                    }

                    if (target is not null)
                    {
                        target.HighlightColorIndex = color;
                    }
                }

                _keptHighlightText.Remove(name);
                bm.Delete();
            }
            catch { }
        }
    }

    /// <summary>
    /// "Xong": removes every AI mark (this edit's and any left over, also from earlier sessions) and puts back the
    /// user's own highlights. A mark is one HighlightColorIndex = 0 call whatever the document's length; Word does not
    /// redraw until the end (ScreenUpdating off), and the bookmarks are listed once.
    /// </summary>
    private bool ClearLastHighlightInternal(dynamic doc)
    {
        var cleared = false;
        _lastHighlightBookmarkId = null;

        object? screenUpdating = null;
        try
        {
            screenUpdating = (object?)_wordApp.ScreenUpdating;
            _wordApp.ScreenUpdating = false;
        }
        catch
        {
            screenUpdating = null;
        }

        try
        {
            (List<string> marks, List<string> keeps) = ((List<string>, List<string>))MarkBookmarkNames(doc);
            foreach (var name in marks)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic bm = doc.Bookmarks.Item(name);
                    ClearMark(bm.Range, legacy: !name.StartsWith(HighlighterMarkPrefix, StringComparison.Ordinal));
                    bm.Delete();
                    cleared = true;
                }
                catch { }
            }

            // The user's own highlights the AI marked over come back once every AI mark is gone.
            RestoreUserHighlights(doc, keeps);

            // Fallback (older versions): soft-yellow shading on the selection whose bookmark was removed earlier.
            // The highlighter is not cleared here: on a plain selection it could be the user's own.
            try
            {
                dynamic selRange = GetSelection().Range;
                if (MayHoldSoftYellowShading(selRange) && ClearRangeShading(selRange))
                {
                    cleared = true;
                }
            }
            catch { }
        }
        finally
        {
            if (screenUpdating is not null)
            {
                try { _wordApp.ScreenUpdating = screenUpdating; } catch { }
                if (screenUpdating is true)
                {
                    try { _wordApp.ScreenRefresh(); } catch { }
                }
            }
        }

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

            foreach (dynamic p in paras)
            {
                ScriptKeepAlive.Pulse();
                try
                {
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
                        var fontBg = (int)p.Range.Font.Shading.BackgroundPatternColor;
                        if (fontBg == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Range.Font.Shading);
                            touched = true;
                        }
                        else if (fontBg == WdUndefined)
                        {
                            // Soft yellow mixed with other shading (e.g. grey code): clear only the yellow words.
                            foreach (dynamic w in p.Range.Words)
                            {
                                ScriptKeepAlive.Pulse();
                                try
                                {
                                    if ((int)w.Font.Shading.BackgroundPatternColor == SoftYellowWdColor)
                                    {
                                        ResetShadingObject(w.Font.Shading);
                                        touched = true;
                                    }
                                }
                                catch { }
                            }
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
                    ScriptKeepAlive.Pulse();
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

        try
        {
            int omathCount = (int)range.OMaths.Count;
            if (omathCount > 0)
            {
                parts.Add($"Chứa {omathCount} công thức toán (OMath)");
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
                int allRows = (int)tbl.Rows.Count;
                int rows = Math.Min(30, allRows);
                int cols = Math.Min(12, (int)tbl.Columns.Count);
                var sb = new StringBuilder("<table>\n");

                // Fast path: the table's WordprocessingML in one call (exact for merged cells) instead of up to 360 cell
                // reads. Not for tables with pictures (their bytes would come along) or very long tables.
                var grid = new string[rows, cols];
                for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++) grid[r, c] = string.Empty;
                if (allRows <= 1000 && SafeInt(() => tbl.Range.InlineShapes.Count, 1) == 0 &&
                    WordTableXml.TryFill(SafeString(() => tbl.Range.WordOpenXML), grid))
                {
                    for (var r = 0; r < rows; r++)
                    {
                        ScriptKeepAlive.Pulse();
                        sb.Append("  <tr>");
                        for (var c = 0; c < cols; c++) sb.Append($"<td>{NormalizeWordText(grid[r, c])}</td>");
                        sb.AppendLine("</tr>");
                    }

                    sb.Append("</table>");
                    return sb.ToString();
                }

                var seenCellStarts = new HashSet<int>();
                for (var r = 1; r <= rows; r++)
                {
                    ScriptKeepAlive.Pulse();
                    sb.Append("  <tr>");
                    for (var c = 1; c <= cols; c++)
                    {
                        ScriptKeepAlive.Pulse();
                        try
                        {
                            dynamic cellRange = tbl.Cell(r, c).Range;
                            try
                            {
                                int cellStart = (int)cellRange.Start;
                                if (!seenCellStarts.Add(cellStart))
                                {
                                    continue;
                                }
                            }
                            catch { }

                            var val = NormalizeWordText(Convert.ToString((object?)cellRange.Text) ?? string.Empty);
                            sb.Append($"<td>{val}</td>");
                        }
                        catch
                        {
                            // Merged or irregular cell coordinates in Word tables.
                        }
                    }
                    sb.AppendLine("</tr>");
                }
                sb.Append("</table>");
                return sb.ToString();
            }

            if ((int)range.End - (int)range.Start > 1500)
            {
                return null; // more than ~120 words: not worth a word-by-word walk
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
                ScriptKeepAlive.Pulse();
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
                if (!OfficeWindowIdentity.IsSameWindow((object)active, _boundWindow))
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


    /// <summary>
    /// Runs an AI script with Word's screen updating off (restored afterwards, also when the script fails): Word does
    /// not repaint after every change, which saves time and the flicker of a long edit.
    /// </summary>
    private Func<ScriptExecutionResult> WithoutScreenUpdating(Func<ScriptExecutionResult> run) => () =>
    {
        object? previous = null;
        try
        {
            previous = (object?)_wordApp.ScreenUpdating;
            _wordApp.ScreenUpdating = false;
        }
        catch
        {
            previous = null;
        }

        try
        {
            return run();
        }
        finally
        {
            if (previous is not null)
            {
                try { _wordApp.ScreenUpdating = previous; } catch { }
                if (previous is true)
                {
                    var refreshClock = Stopwatch.StartNew();
                    try { _wordApp.ScreenRefresh(); } catch { }
                    PerfLog.Record("ScreenRefresh", "Word", refreshClock.ElapsedMilliseconds, 200);
                }
            }
        }
    };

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

    private static void AppendWordVisualContext(StringBuilder sb, dynamic doc, TimeBudget budget, WordPackageIndex? index)
    {
        if (budget.Expired)
        {
            return;
        }

        try
        {
            int inlineCount = SafeCount(() => doc.InlineShapes.Count);
            int shapeCount = SafeCount(() => doc.Shapes.Count);
            var items = ListWordVisualsOnUi(doc, 12, budget);
            if (inlineCount == 0 && shapeCount == 0 && items.Count == 0)
            {
                return;
            }

            var pages = index?.PageCount is int p ? $", {p} trang" : string.Empty;
            sb.AppendLine($"[HÌNH ẢNH & ĐỐI TƯỢNG TRỰC QUAN] ({inlineCount} hình inline, {shapeCount} shape nổi{pages}):");
            foreach (var item in items)
            {
                ScriptKeepAlive.Pulse();
                var size = item.WidthPx > 0 && item.HeightPx > 0 ? $" | {item.WidthPx}x{item.HeightPx}px" : string.Empty;
                var alt = string.IsNullOrWhiteSpace(item.AltText) ? string.Empty : $" | Mô tả: {item.AltText}";
                sb.AppendLine($"- [{item.Id}] ({item.Kind}) {item.Label} | {item.Location}{size}{alt}");
            }

            var totalCount = inlineCount + shapeCount;
            if (totalCount > items.Count)
            {
                sb.AppendLine($"... còn {totalCount - items.Count} đối tượng khác (gọi office_inspect_visual(\"list\") để xem đủ).");
            }

            sb.AppendLine("(Nếu cần nhìn nội dung ảnh/biểu đồ/trang, gọi office_inspect_visual với ID như \"inline:1\", \"shape:1\" hoặc \"page:1\".)");
        }
        catch { }
    }

    /// <summary>
    /// The first <paramref name="maxItems"/> pictures / charts / shapes, walked with the collections' enumerators
    /// (rule R1) and stopped when <paramref name="budget"/> runs out (rule R3).
    /// </summary>
    private static IReadOnlyList<VisualItemDescriptor> ListWordVisualsOnUi(dynamic doc, int maxItems, TimeBudget? budget)
    {
        var items = new List<VisualItemDescriptor>();
        try
        {
            var i = 0;
            foreach (dynamic ils in doc.InlineShapes)
            {
                ScriptKeepAlive.Pulse();
                i++;
                if (items.Count >= maxItems || budget?.Expired == true)
                {
                    break;
                }

                try
                {
                    var kind = GetWordShapeKind(ils, isInline: true);
                    var wPx = PointsToPx(SafeDouble(() => ils.Width));
                    var hPx = PointsToPx(SafeDouble(() => ils.Height));
                    var page = SafePageNumber(ils.Range);
                    var alt = SafeWordAltText(ils);
                    var label = string.IsNullOrWhiteSpace(alt) ? $"{kind} #{i}" : $"{kind} #{i}: {ShortLabel(alt)}";
                    items.Add(new VisualItemDescriptor($"inline:{i}", kind, label, $"Trang {page}", wPx, hPx, alt));
                }
                catch { }
            }

            var s = 0;
            foreach (dynamic shp in doc.Shapes)
            {
                ScriptKeepAlive.Pulse();
                s++;
                if (items.Count >= maxItems || budget?.Expired == true)
                {
                    break;
                }

                try
                {
                    var kind = GetWordShapeKind(shp, isInline: false);
                    var name = SafeString(() => shp.Name);
                    var alt = SafeWordAltText(shp);
                    var wPx = PointsToPx(SafeDouble(() => shp.Width));
                    var hPx = PointsToPx(SafeDouble(() => shp.Height));
                    int page = 1;
                    try { page = SafePageNumber(shp.Anchor); } catch { }
                    var label = !string.IsNullOrWhiteSpace(name) ? name : $"{kind} #{s}";
                    items.Add(new VisualItemDescriptor($"shape:{s}", kind, label, $"Trang {page}", wPx, hPx, alt));
                }
                catch { }
            }
        }
        catch { }

        return items;
    }

    private PinnedSelection? CaptureVisualSelectionOnUi(dynamic doc, dynamic sel, int selInlineCount, int selShapeCount)
    {
        try
        {
            var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
            string label = "Hình ảnh Word";
            string kind = "Picture";
            int pageNum = 1;
            var images = new List<OfficeImagePayload>();

            if (selInlineCount > 0)
            {
                dynamic ils = sel.InlineShapes[1];
                kind = GetWordShapeKind(ils, isInline: true);
                var alt = SafeWordAltText(ils);
                label = string.IsNullOrWhiteSpace(alt) ? $"{kind} đã chọn" : $"{kind}: {ShortLabel(alt)}";
                if (selInlineCount > 1)
                {
                    label = $"{selInlineCount} đối tượng ({label})";
                }
                pageNum = SafePageNumber(ils.Range);

                string? xml = null;
                try { xml = Convert.ToString((object?)sel.Range.WordOpenXML); } catch { }
                if (string.IsNullOrWhiteSpace(xml))
                {
                    try { xml = Convert.ToString((object?)ils.Range.WordOpenXML); } catch { }
                }

                images.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, pinId, label, maxImages: 4));

                if (images.Count == 0)
                {
                    var pageImg = RenderWordPageOnUi(doc, pageNum, pinId, $"Trang {pageNum} ({label})");
                    if (pageImg is not null)
                    {
                        images.Add(pageImg);
                    }
                }

                if (images.Count == 0)
                {
                    return null;
                }

                try { doc.Bookmarks.Add(pinId, sel.Range); } catch { }

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    $"[Hình ảnh Word: {label}]",
                    $"Trang {pageNum} · {label}",
                    0,
                    $"Word {kind} ({images.Count} ảnh)",
                    null,
                    images);
            }
            else if (selShapeCount > 0)
            {
                var shapes = OfficeShapeInspector.CollectShapeRange((object)sel.ShapeRange, maxCount: 32);
                if (shapes.Count == 0)
                {
                    return null;
                }

                var shapeMeta = OfficeShapeInspector.DescribeShapeRange(shapes, OfficeAppType.Word);
                var plainText = OfficeShapeInspector.ExtractPlainTextFromShapes(shapes);
                var namesSummary = OfficeShapeInspector.FormatShapeNamesSummary(shapes, maxListed: 3);
                kind = shapes.Count == 1 ? GetWordShapeKind(shapes[0], isInline: false) : "Shapes";
                label = shapes.Count == 1
                    ? (SafeString(() => ((dynamic)shapes[0]).Name) ?? $"{kind} đã chọn")
                    : $"{shapes.Count} đối tượng ({namesSummary})";

                var pages = new List<int>();
                var seenB64 = new HashSet<string>(StringComparer.Ordinal);
                bool hasVectorOrComposite = false;

                for (var i = 0; i < shapes.Count; i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic shp = shapes[i];
                    try
                    {
                        var p = SafePageNumber(shp.Anchor);
                        if (!pages.Contains(p))
                        {
                            pages.Add(p);
                        }
                    }
                    catch { }

                    var shpKind = GetWordShapeKind(shp, isInline: false);
                    if (shpKind == "Picture")
                    {
                        try
                        {
                            string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                            foreach (var img in OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{i + 1}", label, maxImages: 4))
                            {
                                ScriptKeepAlive.Pulse();
                                if (images.Count >= 6) break;
                                if (seenB64.Add(img.Base64Data))
                                {
                                    images.Add(img);
                                }
                            }
                        }
                        catch { }
                    }
                    else
                    {
                        hasVectorOrComposite = true;
                    }
                }

                if (pages.Count > 0)
                {
                    pageNum = pages[0];
                }
                else
                {
                    pages.Add(1);
                }

                if (hasVectorOrComposite || images.Count == 0)
                {
                    foreach (var p in pages.Take(2))
                    {
                        ScriptKeepAlive.Pulse();
                        if (images.Count >= 6) break;
                        var pageImg = RenderWordPageOnUi(doc, p, $"{pinId}_p{p}", $"Trang {p} ({label})");
                        if (pageImg is not null)
                        {
                            images.Add(pageImg);
                        }
                    }
                }

                if (images.Count == 0 && string.IsNullOrWhiteSpace(shapeMeta) && string.IsNullOrWhiteSpace(plainText))
                {
                    return null;
                }

                try { doc.Bookmarks.Add(pinId, ((dynamic)shapes[0]).Anchor); } catch { }

                var pinText = !string.IsNullOrWhiteSpace(plainText)
                    ? plainText
                    : (shapes.Count > 1 ? $"[Cụm {shapes.Count} đối tượng Word: {label}]" : $"[Đối tượng Word: {label}]");
                var pinWords = !string.IsNullOrWhiteSpace(plainText)
                    ? plainText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length
                    : 0;
                var formatSummary = images.Count > 0
                    ? $"Word {kind} ({images.Count} ảnh)"
                    : $"Word {kind} ({shapes.Count} đối tượng)";

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    pinText,
                    $"Trang {pageNum} · {label}",
                    pinWords,
                    formatSummary,
                    string.IsNullOrWhiteSpace(shapeMeta) ? null : shapeMeta,
                    images.Count > 0 ? images : null);
            }

            return null;
        }
        catch
        {
            return null;
        }
    }

    private OfficeImagePayload? ExtractWordVisualOnUi(dynamic doc, string visualId)
    {
        if (visualId.StartsWith("page:", StringComparison.OrdinalIgnoreCase))
        {
            if (int.TryParse(visualId[5..].Trim(), out var pageNum))
            {
                return RenderWordPageOnUi(doc, pageNum, visualId, $"Trang {pageNum}");
            }

            return null;
        }

        if (visualId.StartsWith("inline:", StringComparison.OrdinalIgnoreCase))
        {
            if (!int.TryParse(visualId[7..].Trim(), out var idx) || idx < 1)
            {
                return null;
            }

            try
            {
                int count = (int)doc.InlineShapes.Count;
                if (idx > count) return null;

                dynamic ils = doc.InlineShapes.Item(idx);
                var kind = GetWordShapeKind(ils, isInline: true);
                var alt = SafeWordAltText(ils);
                var label = string.IsNullOrWhiteSpace(alt) ? $"{kind} #{idx}" : $"{kind} #{idx}: {ShortLabel(alt)}";
                var page = SafePageNumber(ils.Range);

                if (kind == "Picture" || kind == "InlineShape")
                {
                    string? xml = null;
                    try { xml = Convert.ToString((object?)ils.Range.WordOpenXML); } catch { }
                    var extracted = OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, visualId, label, maxImages: 1);
                    if (extracted.Count > 0)
                    {
                        return extracted[0];
                    }
                }
                else
                {
                    // A chart / SmartArt alone, not its whole page (a page full of photos renders several times
                    // slower). Measured safe on a chart linked to a missing workbook: it draws the cached image.
                    try
                    {
                        object? bits = ils.Range.EnhMetaFileBits;
                        if (bits is byte[] emf && emf.Length > 0)
                        {
                            var image = OfficeImageNormalizer.RenderEnhMetaFileBits(emf, visualId, $"{label} (trang {page})", "WordInlineEnhMetaFile");
                            if (image is not null)
                            {
                                return image;
                            }
                        }
                    }
                    catch { }
                }

                return RenderWordPageOnUi(doc, page, visualId, $"Trang {page} (chứa {label})");
            }
            catch
            {
                return null;
            }
        }

        if (visualId.StartsWith("shape:", StringComparison.OrdinalIgnoreCase))
        {
            var key = visualId[6..].Trim();
            if (string.IsNullOrEmpty(key)) return null;

            try
            {
                dynamic? shp = null;
                int count = (int)doc.Shapes.Count;
                if (int.TryParse(key, out var idx) && idx >= 1 && idx <= count)
                {
                    shp = doc.Shapes.Item(idx);
                }
                else
                {
                    for (var s = 1; s <= count; s++)
                    {
                        ScriptKeepAlive.Pulse();
                        dynamic candidate = doc.Shapes.Item(s);
                        if (string.Equals(SafeString(() => candidate.Name), key, StringComparison.OrdinalIgnoreCase))
                        {
                            shp = candidate;
                            break;
                        }
                    }
                }

                if (shp is null) return null;

                var kind = GetWordShapeKind(shp, isInline: false);
                var name = SafeString(() => shp.Name);
                var label = string.IsNullOrWhiteSpace(name) ? $"Shape {key}" : name;
                int page = 1;
                try { page = SafePageNumber(shp.Anchor); } catch { }

                if (kind == "Picture")
                {
                    try
                    {
                        string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                        var extracted = OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, visualId, label, maxImages: 1);
                        if (extracted.Count == 1)
                        {
                            return extracted[0];
                        }
                    }
                    catch { }
                }

                return RenderWordPageOnUi(doc, page, visualId, $"Trang {page} (chứa {label})");
            }
            catch
            {
                return null;
            }
        }

        return null;
    }

    private OfficeImagePayload? RenderWordPageOnUi(dynamic doc, int pageNum, string id, string label)
    {
        try
        {
            if (pageNum < 1) pageNum = 1;
            dynamic win = _boundWindow ?? doc.ActiveWindow;
            dynamic pane = win.Panes.Item(1);

            // Not Pages.Count: it lays out the whole document (seconds on a long one, rule R8). Item(n) lays out up
            // to page n and throws past the end.
            dynamic page = pane.Pages.Item(pageNum);
            object? rawBits = page.EnhMetaFileBits;
            if (rawBits is byte[] emfBytes && emfBytes.Length > 0)
            {
                return OfficeImageNormalizer.RenderEnhMetaFileBits(emfBytes, id, label, "WordPageEnhMetaFile");
            }
        }
        catch
        {
            // Pages collection may be unavailable in Draft/Outline view.
        }

        return null;
    }

    private static string GetWordShapeKind(dynamic shape, bool isInline)
    {
        try { if ((int)shape.HasChart != 0) return "Chart"; } catch { }
        try { if ((int)shape.HasSmartArt != 0) return "SmartArt"; } catch { }
        try
        {
            int type = (int)shape.Type;
            if (isInline)
            {
                return type switch
                {
                    3 or 4 => "Picture",
                    12 => "Chart",
                    15 => "SmartArt",
                    1 or 2 => "OLE",
                    _ => "InlineShape"
                };
            }

            return type switch
            {
                13 or 11 => "Picture",
                3 => "Chart",
                6 => "Group",
                17 => "TextBox",
                7 or 10 => "OLE",
                _ => "Shape"
            };
        }
        catch
        {
            return isInline ? "InlineShape" : "Shape";
        }
    }

    private static int SafePageNumber(dynamic range)
    {
        try
        {
            int p = (int)range.Information(3 /* wdActiveEndPageNumber */);
            return p > 0 ? p : 1;
        }
        catch
        {
            return 1;
        }
    }

    private static string? SafeWordAltText(dynamic shape)
    {
        var alt = SafeString(() => shape.AlternativeText);
        if (!string.IsNullOrWhiteSpace(alt)) return ShortLabel(alt, 80);
        var title = SafeString(() => shape.Title);
        return string.IsNullOrWhiteSpace(title) ? null : ShortLabel(title, 80);
    }

    private static string ShortLabel(string text, int max = 48)
    {
        var oneLine = text.Replace('\r', ' ').Replace('\n', ' ').Trim();
        return oneLine.Length <= max ? oneLine : oneLine[..max] + "…";
    }

    private static void AppendWordHeadersFooters(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int secCount = Math.Min(3, (int)doc.Sections.Count);
            if (secCount <= 0) return;

            var headers = new List<string>();
            var footers = new List<string>();
            var seenHeader = new HashSet<string>(StringComparer.Ordinal);
            var seenFooter = new HashSet<string>(StringComparer.Ordinal);

            void ReadHf(dynamic collection, List<string> target, HashSet<string> seen, string prefix)
            {
                foreach (var hfType in new[] { 1, 2, 3 })
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hf = collection.Item(hfType);
                        if (!(bool)hf.Exists) continue;
                        var text = NormalizeWordText(Convert.ToString((object?)hf.Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text) && seen.Add(text))
                        {
                            var snippet = text.Length > 200 ? text[..200] + "…" : text;
                            target.Add($"{prefix}: {snippet}");
                        }
                    }
                    catch { }
                }
            }

            for (var s = 1; s <= secCount && !budget.Expired; s++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic sec = doc.Sections.Item(s);
                    ReadHf(sec.Headers, headers, seenHeader, secCount > 1 ? $"S{s}" : "Header");
                    ReadHf(sec.Footers, footers, seenFooter, secCount > 1 ? $"S{s}" : "Footer");
                }
                catch { }
            }

            if (headers.Count > 0 || footers.Count > 0)
            {
                var combined = string.Join(" | ", headers.Concat(footers));
                if (combined.Length > 600) combined = combined[..600] + "…";
                sb.AppendLine($"[Header / Footer]: {combined}");
            }
        }
        catch { }
    }

    private static void AppendWordNotes(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int fnCount = 0;
            try { fnCount = (int)doc.Footnotes.Count; } catch { }
            if (fnCount > 0)
            {
                sb.AppendLine($"[Footnotes] ({fnCount} chú thích cuối trang):");
                for (var i = 1; i <= Math.Min(8, fnCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)doc.Footnotes.Item(i).Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            sb.AppendLine($"- [{i}] {(text.Length > 160 ? text[..160] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        try
        {
            int enCount = 0;
            try { enCount = (int)doc.Endnotes.Count; } catch { }
            if (enCount > 0)
            {
                sb.AppendLine($"[Endnotes] ({enCount} chú thích cuối tài liệu):");
                for (var i = 1; i <= Math.Min(8, enCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)doc.Endnotes.Item(i).Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            sb.AppendLine($"- [{i}] {(text.Length > 160 ? text[..160] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }
    }

    private static void AppendWordComments(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int cCount = (int)doc.Comments.Count;
            if (cCount <= 0) return;

            sb.AppendLine($"[Comments] ({cCount} nhận xét):");
            for (var i = 1; i <= Math.Min(12, cCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic cm = doc.Comments.Item(i);
                    var author = SafeString(() => cm.Author) ?? "Ẩn danh";
                    var scope = SafeString(() => NormalizeWordText(Convert.ToString((object?)cm.Scope.Text) ?? string.Empty));
                    var cText = NormalizeWordText(Convert.ToString((object?)cm.Range.Text) ?? string.Empty);
                    if (string.IsNullOrWhiteSpace(cText)) continue;
                    var scopePart = string.IsNullOrWhiteSpace(scope)
                        ? string.Empty
                        : $" (về \"{(scope.Length > 50 ? scope[..50] + "…" : scope)}\")";
                    sb.AppendLine($"- {author}{scopePart}: {(cText.Length > 160 ? cText[..160] + "…" : cText)}");
                }
                catch { }
            }
        }
        catch { }
    }

    private static void AppendWordRevisions(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            bool tracking = false;
            try { tracking = (bool)doc.TrackRevisions; } catch { }
            int revCount = 0;
            try { revCount = (int)doc.Revisions.Count; } catch { }
            if (!tracking && revCount == 0) return;

            sb.AppendLine($"[Track Changes]: {(tracking ? "Đang BẬT" : "Đang TẮT")}, {revCount} thay đổi (Revisions):");
            for (var i = 1; i <= Math.Min(15, revCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic rev = doc.Revisions.Item(i);
                    int type = 0;
                    try { type = (int)rev.Type; } catch { }
                    var kind = type switch
                    {
                        1 => "Chèn",
                        2 => "Xóa",
                        3 or 4 or 5 or 6 => "Định dạng",
                        14 => "Chuyển chỗ",
                        _ => $"Loại {type}"
                    };
                    var author = SafeString(() => rev.Author) ?? "Ẩn danh";
                    var text = NormalizeWordText(Convert.ToString((object?)rev.Range.Text) ?? string.Empty);
                    var snippet = text.Length > 100 ? text[..100] + "…" : text;
                    sb.AppendLine($"- [{kind}] {author}: \"{snippet}\"");
                }
                catch { }
            }
        }
        catch { }
    }

    /// <summary>
    /// Text boxes, SmartArt and charts. Charts give only their type here — never Chart.SeriesCollection() /
    /// ChartData (rule R5: on a chart linked to an external workbook that call kills Word). A saved document's charts
    /// (title, linked or not) come from the file instead.
    /// </summary>
    private static void AppendWordShapesAndSmartContent(StringBuilder sb, dynamic doc, TimeBudget budget, WordPackageIndex? index)
    {
        if (budget.Expired)
        {
            return;
        }

        // Floating TextBoxes
        try
        {
            var textBoxes = new List<string>();
            var s = 0;
            foreach (dynamic shp in doc.Shapes)
            {
                ScriptKeepAlive.Pulse();
                s++;
                if (textBoxes.Count >= 12 || s > 200 || budget.Expired)
                {
                    break;
                }

                try
                {
                    if ((int)shp.TextFrame.HasText != 0)
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)shp.TextFrame.TextRange.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            var name = SafeString(() => shp.Name) ?? $"TextBox {s}";
                            var snippet = text.Length > 200 ? text[..200] + "…" : text;
                            textBoxes.Add($"- [{name}]: {snippet}");
                        }
                    }
                }
                catch { }
            }

            if (textBoxes.Count > 0)
            {
                sb.AppendLine($"[TextBox / Shape có chữ] ({textBoxes.Count}):");
                foreach (var tb in textBoxes) sb.AppendLine(tb);
            }
        }
        catch { }

        if (index is not null && index.Charts.Count > 0)
        {
            sb.AppendLine($"[Biểu đồ Word] ({index.Charts.Count}):");
            foreach (var chart in index.Charts.Take(8))
            {
                var title = string.IsNullOrWhiteSpace(chart.Title) ? string.Empty : $" \"{chart.Title}\"";
                var linked = chart.LinkedToExternalFile ? " — liên kết file Excel ngoài: KHÔNG đọc/sửa dữ liệu (SeriesCollection, ChartData) vì có thể làm Word treo/đóng" : string.Empty;
                sb.AppendLine($"- Biểu đồ {chart.Number}{title}{linked}");
            }
        }

        // SmartArt & charts across InlineShapes + Shapes
        try
        {
            var smartCount = 0;
            var chartCount = 0;
            var visited = 0;
            void InspectCollection(dynamic col, string prefix)
            {
                var i = 0;
                foreach (dynamic item in col)
                {
                    ScriptKeepAlive.Pulse();
                    i++;
                    if (++visited > 400 || budget.Expired)
                    {
                        break;
                    }

                    try
                    {
                        var hasSmart = false;
                        try { hasSmart = (int)item.HasSmartArt != 0; } catch { }
                        if (hasSmart && smartCount < 3)
                        {
                            smartCount++;
                            var nodes = new List<string>();
                            foreach (dynamic n in item.SmartArt.AllNodes)
                            {
                                ScriptKeepAlive.Pulse();
                                if (nodes.Count >= 25 || budget.Expired) break;
                                try
                                {
                                    var t = NormalizeWordText(Convert.ToString((object?)n.TextFrame2.TextRange.Text) ?? string.Empty);
                                    if (!string.IsNullOrWhiteSpace(t))
                                    {
                                        int lvl = 1;
                                        try { lvl = Math.Clamp((int)n.Level, 1, 6); } catch { }
                                        nodes.Add($"{new string(' ', (lvl - 1) * 2)}- {t}");
                                    }
                                }
                                catch { }
                            }

                            if (nodes.Count > 0)
                            {
                                sb.AppendLine($"[SmartArt {prefix}:{i}]:");
                                foreach (var line in nodes) sb.AppendLine("  " + line);
                            }
                        }

                        if (index is null && chartCount < 5)
                        {
                            var hasChart = false;
                            try { hasChart = (int)item.HasChart != 0; } catch { }
                            if (hasChart)
                            {
                                chartCount++;
                                // Measured safe on a chart linked to a missing workbook: ChartType, HasTitle,
                                // ChartTitle.Text, ChartData.IsLinked (a few ms each). SeriesCollection() is not.
                                dynamic ch = item.Chart;
                                int chartType = 0;
                                try { chartType = (int)ch.ChartType; } catch { }
                                var title = string.Empty;
                                try { if ((bool)ch.HasTitle) title = NormalizeWordText(Convert.ToString((object?)ch.ChartTitle.Text) ?? string.Empty); } catch { }
                                var linked = false;
                                try { linked = (bool)ch.ChartData.IsLinked; } catch { }
                                var titlePart = string.IsNullOrWhiteSpace(title) ? string.Empty : $" \"{title}\"";
                                var linkedPart = linked ? " — liên kết file Excel ngoài: KHÔNG đọc/sửa dữ liệu (SeriesCollection, ChartData) vì có thể làm Word treo/đóng" : string.Empty;
                                sb.AppendLine($"[Biểu đồ Word {prefix}:{i}]{titlePart} (ChartType={chartType}){linkedPart}");
                            }
                        }
                    }
                    catch { }
                }
            }

            InspectCollection(doc.InlineShapes, "inline");
            InspectCollection(doc.Shapes, "shape");
        }
        catch { }
    }

    private static void AppendWordEquations(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int count = (int)doc.OMaths.Count;
            if (count <= 0) return;

            sb.AppendLine($"[Công thức toán (OMaths)] ({count} công thức):");
            for (var i = 1; i <= Math.Min(10, count) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    var text = NormalizeWordText(Convert.ToString((object?)doc.OMaths.Item(i).Range.Text) ?? string.Empty);
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        sb.AppendLine($"- [{i}] {(text.Length > 150 ? text[..150] + "…" : text)}");
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private static void AppendWordLinksAndControls(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int hlCount = (int)doc.Hyperlinks.Count;
            if (hlCount > 0)
            {
                sb.AppendLine($"[Hyperlinks] ({hlCount}):");
                for (var i = 1; i <= Math.Min(10, hlCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hl = doc.Hyperlinks.Item(i);
                        var label = SafeString(() => hl.TextToDisplay) ?? "Link";
                        var addr = SafeString(() => hl.Address) ?? SafeString(() => hl.SubAddress) ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(addr))
                        {
                            sb.AppendLine($"- {label} -> {addr}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        try
        {
            int ccCount = 0;
            try { ccCount = (int)doc.ContentControls.Count; } catch { }
            int fldCount = 0;
            try { fldCount = (int)doc.Fields.Count; } catch { }
            if (ccCount == 0 && fldCount == 0) return;

            sb.AppendLine($"[ContentControls & Fields]: {ccCount} ContentControls, {fldCount} Fields");
            for (var i = 1; i <= Math.Min(8, ccCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic cc = doc.ContentControls.Item(i);
                    var title = SafeString(() => cc.Title) ?? SafeString(() => cc.Tag) ?? $"Control {i}";
                    var val = NormalizeWordText(Convert.ToString((object?)cc.Range.Text) ?? string.Empty);
                    sb.AppendLine($"- [{title}]: {(val.Length > 120 ? val[..120] + "…" : val)}");
                }
                catch { }
            }
        }
        catch { }
    }
}
