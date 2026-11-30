using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

/// <summary>
/// PowerPoint COM adapter running all Office Interop calls on the host STA UI thread.
/// Tracks pinned text ranges, reads slide context, applies soft yellow highlight when supported, and supports Undo.
/// </summary>
public sealed class PowerPointAdapter : IOfficeAdapter
{
    private const int SoftYellowOleColor = 254 + (249 << 8) + (195 << 16); // #FEF9C3

    private readonly dynamic _pptApp;
    private readonly Control _uiDispatcher;
    private readonly Dictionary<string, (int SlideId, string ShapeName, int Start, int Length)> _pins = new();
    /// <summary>
    /// Undo entry. Native = an AI script, undone with PowerPoint's own Undo (keeps all formatting);
    /// otherwise a text edit, undone by restoring only the edited character span.
    /// </summary>
    private sealed record PptUndo(bool Native, int SlideId, string ShapeName, int Start, int Length, string PrevText);

    private readonly Stack<PptUndo> _undoStack = new();
    private (int SlideId, string ShapeName, int Start, int Length)? _lastHighlighted;

    private readonly object? _boundWindow;
    private readonly string _instanceId = Guid.NewGuid().ToString("N")[..8];

    /// <param name="boundWindow">
    /// The PowerPoint DocumentWindow hosting this adapter's task pane. When given, every read/write targets that
    /// window's presentation, slide and selection instead of whichever presentation is active.
    /// </param>
    public PowerPointAdapter(object pptApplication, Control uiDispatcher, object? boundWindow = null)
    {
        _pptApp = pptApplication ?? throw new ArgumentNullException(nameof(pptApplication));
        _uiDispatcher = uiDispatcher ?? throw new ArgumentNullException(nameof(uiDispatcher));
        _boundWindow = boundWindow;
    }

    /// <summary>The document window this adapter works on, or null when it was closed / none is open.</summary>
    private dynamic? TryGetWindow()
    {
        try
        {
            if (_boundWindow is not null)
            {
                dynamic win = _boundWindow;
                _ = win.Presentation; // throws if the window was closed
                return win;
            }

            return (int)_pptApp.Presentations.Count == 0 || (int)_pptApp.Windows.Count == 0 ? null : _pptApp.ActiveWindow;
        }
        catch
        {
            return null;
        }
    }

    private dynamic Win()
    {
        return TryGetWindow() ?? throw new InvalidOperationException("Bản trình chiếu của bảng chat này đã đóng.");
    }

    private dynamic Pres() => Win().Presentation;

    public string? LinkedFolder { get; set; }

    public string? SandboxOutputFolder { get; set; }

    public OfficeAppType AppType => OfficeAppType.PowerPoint;

    public string GetActiveDocumentPath()
    {
        return InvokeOnUi(() =>
        {
            try
            {
                if (TryGetWindow() is null)
                {
                    return "unsaved://PowerPoint";
                }

                dynamic pres = Pres();
                string? fullName = Convert.ToString((object?)pres.FullName);
                string? path = Convert.ToString((object?)pres.Path);
                if (string.IsNullOrWhiteSpace(fullName))
                {
                    return "unsaved://PowerPoint";
                }

                // Unsaved presentations get a per-instance id so different blank files never share history.
                return string.IsNullOrWhiteSpace(path) ? $"unsaved://PowerPoint/{fullName}/{_instanceId}" : fullName;
            }
            catch
            {
                return "unsaved://PowerPoint";
            }
        });
    }

    public Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetWindow() is null)
                {
                    return string.Empty;
                }

                dynamic pres = Pres();
                string name = Convert.ToString((object?)pres.Name) ?? "Presentation";
                int totalSlides = (int)pres.Slides.Count;
                dynamic activeSlide = Win().View.Slide;
                int activeSlideIndex = (int)activeSlide.SlideIndex;
                bool isHidden = false;
                try { isHidden = (int)activeSlide.SlideShowTransition.Hidden != 0; } catch { }

                var sb = new StringBuilder();
                sb.AppendLine($"PowerPoint: {name} ({totalSlides} slide, đang mở Slide {activeSlideIndex}{(isHidden ? " [Slide đang ẩn]" : string.Empty)})");

                var remainingChars = 5500;
                AppendSlideShapesRecursive(sb, (object)activeSlide.Shapes, 0, ref remainingChars);
                AppendSlideExtras(sb, activeSlide, activeSlideIndex);
                AppendAllSlidesOutline(sb, pres, activeSlideIndex, totalSlides);
                AppendSlideVisualsContext(sb, activeSlide, activeSlideIndex, totalSlides);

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
                if (TryGetWindow() is null)
                {
                    return null;
                }

                dynamic pres = Pres();
                dynamic sel = Win().Selection;
                int selType = (int)sel.Type;
                dynamic slide = Win().View.Slide;
                int slideId = (int)slide.SlideID;
                int slideIndex = (int)slide.SlideIndex;

                if (selType == 1 /* ppSelectionSlides */)
                {
                    var slidePinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                    var slideImg = ExportSlideToPayload(pres, slide, slidePinId, $"Slide {slideIndex}");
                    if (slideImg is null)
                    {
                        return null;
                    }

                    return new PinnedSelection(
                        slidePinId,
                        OfficeAppType.PowerPoint,
                        $"[Slide {slideIndex} PowerPoint]",
                        $"Slide {slideIndex}",
                        0,
                        $"PowerPoint Slide {slideIndex}",
                        null,
                        [slideImg]);
                }

                dynamic textRange;
                string shapeName;

                if (selType == 3 /* ppSelectionText */)
                {
                    textRange = sel.TextRange;
                    dynamic shape = textRange.Parent.Parent;
                    shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                }
                else if (selType == 2 /* ppSelectionShapes */)
                {
                    var selectedShapes = OfficeShapeInspector.CollectShapeRange((object)sel.ShapeRange, maxCount: 32);
                    if (selectedShapes.Count == 0)
                    {
                        return null;
                    }

                    dynamic firstShape = selectedShapes[0];
                    shapeName = Convert.ToString((object?)firstShape.Name) ?? "Shape";
                    var firstKind = ClassifyPowerPointShape(firstShape);

                    if (selectedShapes.Count == 1)
                    {
                        var hasText = false;
                        try
                        {
                            if ((int)firstShape.HasTextFrame != 0 && (int)firstShape.TextFrame.HasText != 0)
                            {
                                var probeText = Convert.ToString((object?)firstShape.TextFrame.TextRange.Text) ?? string.Empty;
                                hasText = !string.IsNullOrWhiteSpace(probeText);
                            }
                        }
                        catch { }

                        if (hasText)
                        {
                            textRange = firstShape.TextFrame.TextRange;
                            var textPinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                            string rawShapeText = Convert.ToString((object?)textRange.Text) ?? string.Empty;
                            var cleanedShapeText = rawShapeText.Replace('\r', '\n').Trim();
                            if (string.IsNullOrWhiteSpace(cleanedShapeText) || string.IsNullOrEmpty(shapeName))
                            {
                                return null;
                            }

                            int tStart = (int)textRange.Start;
                            int tLen = (int)textRange.Length;
                            _pins[textPinId] = (slideId, shapeName, tStart, tLen);

                            var singleMeta = OfficeShapeInspector.DescribeShapeRange(selectedShapes, OfficeAppType.PowerPoint);
                            IReadOnlyList<OfficeImagePayload>? shapeVisuals = null;
                            if (firstKind is "Picture" or "Chart" or "SmartArt" or "Group" or "Table" ||
                                IsStyledNonPlaceholderShape(selectedShapes[0]))
                            {
                                var exported = ExportShapeSelectionVisualsOnUi(
                                    pres,
                                    slide,
                                    (object)sel.ShapeRange,
                                    selectedShapes,
                                    textPinId,
                                    slideIndex,
                                    $"{shapeName} (Slide {slideIndex})");
                                if (exported.Count > 0)
                                {
                                    shapeVisuals = exported;
                                }
                            }

                            var shapeWords = cleanedShapeText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                            return new PinnedSelection(
                                textPinId,
                                OfficeAppType.PowerPoint,
                                cleanedShapeText,
                                $"Slide {slideIndex} · {shapeName}",
                                shapeWords,
                                $"PowerPoint Slide {slideIndex} ({shapeName})",
                                string.IsNullOrWhiteSpace(singleMeta) ? null : singleMeta,
                                shapeVisuals);
                        }
                    }

                    var visualPinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                    var contentBuilder = new StringBuilder();
                    var plainTextAll = OfficeShapeInspector.ExtractPlainTextFromShapes(selectedShapes);
                    if (!string.IsNullOrWhiteSpace(plainTextAll))
                    {
                        contentBuilder.AppendLine(plainTextAll);
                    }

                    foreach (var shpObj in selectedShapes)
                    {
                        ScriptKeepAlive.Pulse();
                        var st = ExtractShapeStructuredText(shpObj);
                        if (!string.IsNullOrWhiteSpace(st))
                        {
                            contentBuilder.AppendLine(st);
                        }
                    }

                    var contentText = contentBuilder.ToString().Trim();
                    var shapeMeta = OfficeShapeInspector.DescribeShapeRange(selectedShapes, OfficeAppType.PowerPoint);
                    var structuredContent = !string.IsNullOrWhiteSpace(contentText) && !string.IsNullOrWhiteSpace(shapeMeta)
                        ? $"{contentText}\n\n{shapeMeta}"
                        : (!string.IsNullOrWhiteSpace(contentText) ? contentText : shapeMeta);

                    var namesSummary = OfficeShapeInspector.FormatShapeNamesSummary(selectedShapes, maxListed: 3);
                    var single = selectedShapes.Count == 1;
                    var location = single
                        ? $"Slide {slideIndex} · {shapeName}"
                        : $"Slide {slideIndex} · {selectedShapes.Count} đối tượng ({namesSummary})";
                    var visualLabel = single
                        ? $"{shapeName} (Slide {slideIndex})"
                        : $"{selectedShapes.Count} đối tượng ({namesSummary}) - Slide {slideIndex}";
                    var formatSummary = single
                        ? $"PowerPoint {firstKind} ({shapeName})"
                        : $"PowerPoint {selectedShapes.Count} đối tượng ({namesSummary})";

                    var visuals = ExportShapeSelectionVisualsOnUi(
                        pres,
                        slide,
                        (object)sel.ShapeRange,
                        selectedShapes,
                        visualPinId,
                        slideIndex,
                        visualLabel);

                    if (visuals.Count == 0 && string.IsNullOrWhiteSpace(contentText) && string.IsNullOrWhiteSpace(shapeMeta))
                    {
                        return null;
                    }

                    var pinText = !string.IsNullOrWhiteSpace(contentText)
                        ? contentText
                        : (single
                            ? $"[Đối tượng PowerPoint: {shapeName}]"
                            : $"[Cụm {selectedShapes.Count} đối tượng PowerPoint: {namesSummary}]");
                    var pinWords = !string.IsNullOrWhiteSpace(contentText)
                        ? contentText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length
                        : 0;

                    return new PinnedSelection(
                        visualPinId,
                        OfficeAppType.PowerPoint,
                        pinText,
                        location,
                        pinWords,
                        formatSummary,
                        string.IsNullOrWhiteSpace(structuredContent) ? null : structuredContent,
                        visuals.Count > 0 ? visuals : null);
                }
                else
                {
                    return null;
                }

                if (string.IsNullOrEmpty(shapeName))
                {
                    return null;
                }

                string rawText = Convert.ToString((object?)textRange.Text) ?? string.Empty;
                var cleaned = rawText.Replace('\r', '\n').Trim();
                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    return null;
                }

                int start = (int)textRange.Start;
                int length = (int)textRange.Length;
                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                _pins[pinId] = (slideId, shapeName, start, length);

                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                return new PinnedSelection(
                    pinId,
                    OfficeAppType.PowerPoint,
                    cleaned,
                    $"Slide {slideIndex} · {shapeName}",
                    words,
                    $"PowerPoint Slide {slideIndex} ({shapeName})");
            }
            catch
            {
                return null;
            }
        }));
    }

    public Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync()
    {
        return Task.FromResult(InvokeOnUi<IReadOnlyList<VisualItemDescriptor>>(() =>
        {
            if (TryGetWindow() is null)
            {
                return [];
            }

            return ListSlideVisualsOnUi(Pres(), Win().View.Slide, maxItems: 35);
        }));
    }

    public Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default)
    {
        return Task.FromResult(InvokeOnUi<OfficeImagePayload?>(() =>
        {
            if (TryGetWindow() is null || string.IsNullOrWhiteSpace(visualId))
            {
                return null;
            }

            return ExtractPptVisualOnUi(Pres(), Win().View.Slide, visualId.Trim());
        }));
    }

    public Task<bool> ReplacePinnedSelectionAsync(string pinId, string newText)
    {
        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            try
            {
                if (TryGetWindow() is null || !_pins.TryGetValue(pinId, out var target))
                {
                    return false;
                }

                ClearLastHighlightInternal();

                dynamic slide = Pres().Slides.FindBySlideID(target.SlideId);
                dynamic shape = slide.Shapes[target.ShapeName];
                try { _pptApp.StartNewUndoEntry(); } catch { }

                var written = NormalizeForPowerPointWrite(newText);
                dynamic range = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                string prevSpan = Convert.ToString((object?)range.Text) ?? string.Empty;
                range.Text = written;
                _undoStack.Push(new PptUndo(false, target.SlideId, target.ShapeName, target.Start, written.Length, prevSpan));

                TryHighlightTextRange(shape.TextFrame2.TextRange.Characters(target.Start, written.Length));
                _lastHighlighted = (target.SlideId, target.ShapeName, target.Start, written.Length);

                _pins.Remove(pinId);
                return true;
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
                if (TryGetWindow() is null)
                {
                    return false;
                }

                ClearLastHighlightInternal();
                try { _pptApp.StartNewUndoEntry(); } catch { }

                var formatted = "\r" + NormalizeForPowerPointWrite(newText);

                if (!string.IsNullOrEmpty(pinId) && _pins.TryGetValue(pinId, out var target))
                {
                    dynamic slide = Pres().Slides.FindBySlideID(target.SlideId);
                    dynamic shape = slide.Shapes[target.ShapeName];
                    int prevLength = (int)shape.TextFrame.TextRange.Length;
                    shape.TextFrame.TextRange.InsertAfter(formatted);
                    _undoStack.Push(new PptUndo(false, target.SlideId, target.ShapeName, prevLength + 1, formatted.Length, string.Empty));
                    return true;
                }

                dynamic sel = Win().Selection;
                int selType = (int)sel.Type;
                if (selType == 3 /* ppSelectionText */)
                {
                    PptUndo? undo = null;
                    try
                    {
                        if ((int)sel.ShapeRange.Count >= 1)
                        {
                            dynamic shape = sel.ShapeRange[1];
                            int slideId = (int)Win().View.Slide.SlideID;
                            string shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                            int insertAt = (int)sel.TextRange.Start + (int)sel.TextRange.Length;
                            if (!string.IsNullOrEmpty(shapeName))
                            {
                                undo = new PptUndo(false, slideId, shapeName, insertAt, formatted.Length, string.Empty);
                            }
                        }
                    }
                    catch { }

                    sel.TextRange.InsertAfter(formatted);
                    if (undo is not null)
                    {
                        _undoStack.Push(undo);
                    }

                    return true;
                }

                if (selType == 2 /* ppSelectionShapes */
                    && (int)sel.ShapeRange.Count >= 1
                    && (int)sel.ShapeRange[1].HasTextFrame != 0)
                {
                    dynamic shape = sel.ShapeRange[1];
                    int slideId = (int)Win().View.Slide.SlideID;
                    string shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                    int prevLength = (int)shape.TextFrame.TextRange.Length;
                    shape.TextFrame.TextRange.InsertAfter(formatted);
                    if (!string.IsNullOrEmpty(shapeName))
                    {
                        _undoStack.Push(new PptUndo(false, slideId, shapeName, prevLength + 1, formatted.Length, string.Empty));
                    }

                    return true;
                }

                return false;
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
            _pins.Remove(pinId);
            return true;
        }));
    }

    public Task<bool> ClearLastHighlightAsync()
    {
        return Task.FromResult(InvokeOnUi(ClearLastHighlightInternal));
    }

    public Task<bool> UndoLastActionAsync()
    {
        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            try
            {
                if (TryGetWindow() is null || _undoStack.Count == 0)
                {
                    return false;
                }

                ClearLastHighlightInternal();
                var snap = _undoStack.Pop();
                if (snap.Native)
                {
                    return RunNativeUndo();
                }

                dynamic slide = Pres().Slides.FindBySlideID(snap.SlideId);
                dynamic shape = slide.Shapes[snap.ShapeName];
                try { _pptApp.StartNewUndoEntry(); } catch { }
                shape.TextFrame.TextRange.Characters(snap.Start, snap.Length).Text = snap.PrevText;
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

        return Task.FromResult(InvokeOnBoundDocument(ScriptKeepAlive.GuardUserInput(() =>
        {
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            string? fingerprintBefore = null;
            int? savedBefore = null;     // the presentation's own Saved flag before the script (-1 / 0)
            var changeFlagArmed = false; // Saved was set to "clean" so an edit by the script flips it
            try
            {
                ClearLastHighlightInternal();
                try { _pptApp.StartNewUndoEntry(); } catch { }

                dynamic pres = Pres();

                // Did the script change anything (decides whether a failed script is undone)? One flag instead of a
                // fingerprint of every shape on every slide (~23,000 COM calls on 300 slides, ~9 s, rule R3): mark
                // the presentation clean, any edit marks it dirty again. The user's own flag is restored afterwards.
                try
                {
                    savedBefore = Convert.ToInt32((object)pres.Saved);
                    pres.Saved = -1;
                    changeFlagArmed = Convert.ToInt32((object)pres.Saved) != 0;
                }
                catch
                {
                    changeFlagArmed = false;
                }

                if (!changeFlagArmed)
                {
                    fingerprintBefore = ComputeFingerprint(pres);
                }
                dynamic? targetRange = null;

                if (!string.IsNullOrEmpty(pinId) && _pins.TryGetValue(pinId, out var target))
                {
                    dynamic slide = pres.Slides.FindBySlideID(target.SlideId);
                    dynamic shape = slide.Shapes[target.ShapeName];
                    targetRange = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                }

                object selObj;
                try
                {
                    selObj = Win().Selection;
                }
                catch
                {
                    if (targetRange is null)
                    {
                        return new ScriptExecutionResult(false, "Không có vùng chọn hợp lệ trong PowerPoint.");
                    }

                    selObj = targetRange;
                }

                targetRange ??= selObj;

                void HighlightFn(object target)
                {
                    try { TryHighlightTextRange(target); } catch { }
                }

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    ppt = new PowerPointScriptToolkit((object)_pptApp, (object)pres, _boundWindow, isReadOnly: false),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
                _undoStack.Push(new PptUndo(true, 0, string.Empty, 0, 0, string.Empty));

                if (!string.IsNullOrEmpty(pinId))
                {
                    _pins.Remove(pinId);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                // Roll back a half-applied script, but only if it actually changed something -
                // otherwise PowerPoint's Undo would revert the user's own previous action.
                try
                {
                    var changed = changeFlagArmed
                        ? Convert.ToInt32((object)Pres().Saved) == 0
                        : fingerprintBefore is not null && ComputeFingerprint(Pres()) != fingerprintBefore;
                    if (changed)
                    {
                        RunNativeUndo();
                    }
                }
                catch { }

                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
            finally
            {
                // Give the user's "unsaved changes" state back: it was dirty before, so it stays dirty.
                if (changeFlagArmed && savedBefore == 0)
                {
                    try { Pres().Saved = 0; } catch { }
                }
            }
        })));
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
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            try
            {
                dynamic pres = Pres();
                dynamic? targetRange = null;

                if (!string.IsNullOrEmpty(pinId) && _pins.TryGetValue(pinId, out var target))
                {
                    dynamic slide = pres.Slides.FindBySlideID(target.SlideId);
                    dynamic shape = slide.Shapes[target.ShapeName];
                    targetRange = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                }

                object selObj;
                try
                {
                    selObj = Win().Selection;
                }
                catch
                {
                    if (targetRange is null)
                    {
                        return new ScriptExecutionResult(false, "Không có vùng chọn hợp lệ trong PowerPoint.");
                    }

                    selObj = targetRange;
                }

                targetRange ??= selObj;

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    ppt = new PowerPointScriptToolkit((object)_pptApp, (object)pres, _boundWindow, isReadOnly: true),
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
        })));
    }

    /// <summary>Runs PowerPoint's own Undo in this pane's window (restores formatting, shapes, everything).</summary>
    private bool RunNativeUndo()
    {
        try
        {
            Win().Activate();
            _pptApp.CommandBars.ExecuteMso("Undo");
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>Cheap structural fingerprint (slides, shapes, geometry, text) used to detect partial changes.</summary>
    private static string ComputeFingerprint(dynamic pres)
    {
        var sb = new StringBuilder();
        try
        {
            int slideCount = (int)pres.Slides.Count;
            sb.Append(slideCount).Append('|');
            for (var i = 1; i <= slideCount; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic slide = pres.Slides[i];
                int shapeCount = (int)slide.Shapes.Count;
                sb.Append((int)slide.SlideID).Append(':').Append(shapeCount).Append(';');
                for (var j = 1; j <= shapeCount; j++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic shape = slide.Shapes[j];
                    sb.Append(Convert.ToString((object?)shape.Name)).Append(',')
                      .Append(Convert.ToString((object?)shape.Left)).Append(',')
                      .Append(Convert.ToString((object?)shape.Top)).Append(',')
                      .Append(Convert.ToString((object?)shape.Width)).Append(',')
                      .Append(Convert.ToString((object?)shape.Height)).Append(',');
                    try
                    {
                        if ((int)shape.HasTextFrame != 0)
                        {
                            sb.Append(Convert.ToString((object?)shape.TextFrame.TextRange.Text));
                        }
                    }
                    catch { }

                    sb.Append(';');
                }
            }
        }
        catch { }

        return Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(sb.ToString())));
    }

    private static void TryHighlightTextRange(dynamic textRange2)
    {
        try
        {
            textRange2.Font.Highlight.RGB = SoftYellowOleColor;
        }
        catch
        {
            // Older PowerPoint versions may not support TextRange2 Highlight.
        }
    }

    private bool ClearLastHighlightInternal()
    {
        if (_lastHighlighted is null)
        {
            return false;
        }

        try
        {
            if (TryGetWindow() is null)
            {
                _lastHighlighted = null;
                return false;
            }

            var (slideId, shapeName, start, length) = _lastHighlighted.Value;
            dynamic slide = Pres().Slides.FindBySlideID(slideId);
            dynamic shape = slide.Shapes[shapeName];
            dynamic charRange = shape.TextFrame2.TextRange.Characters(start, length);
            charRange.Select();
            _pptApp.CommandBars.ExecuteMso("TextHighlightColorNoColor");
            _lastHighlighted = null;
            return true;
        }
        catch
        {
            _lastHighlighted = null;
            return false;
        }
    }

    /// <summary>
    /// Runs an operation that changes the document with the pane's own window active, because PowerPoint's native Undo (and its undo history) works on the active window.
    /// The window the user was looking at is re-activated afterwards (e.g. they switched documents while waiting).
    /// </summary>
    private T InvokeOnBoundDocument<T>(Func<T> action) => InvokeOnUi(() =>
    {
        dynamic? previous = null;
        if (_boundWindow is not null)
        {
            try
            {
                dynamic active = _pptApp.ActiveWindow;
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

        throw new InvalidOperationException("UI dispatcher chưa sẵn sàng để thực thi thao tác PowerPoint COM trên STA thread.");
    }

    private static string NormalizeForPowerPointWrite(string text)
    {
        return text
            .Replace("\r\n", "\r")
            .Replace('\n', '\r')
            .Trim();
    }

    private static void AppendSlideVisualsContext(StringBuilder sb, dynamic activeSlide, int activeSlideIndex, int totalSlides)
    {
        try
        {
            var visualItems = CollectSlideShapes(activeSlide, activeSlideIndex, maxItems: 12);
            sb.AppendLine($"[HÌNH ẢNH & ĐỐI TƯỢNG TRỰC QUAN — Slide {activeSlideIndex}/{totalSlides}]:");
            if (visualItems.Count > 0)
            {
                foreach (var item in visualItems)
                {
                    ScriptKeepAlive.Pulse();
                    var size = item.WidthPx > 0 && item.HeightPx > 0 ? $" | {item.WidthPx}x{item.HeightPx}px" : string.Empty;
                    var alt = string.IsNullOrWhiteSpace(item.AltText) ? string.Empty : $" | Mô tả: {item.AltText}";
                    sb.AppendLine($"- [{item.Id}] ({item.Kind}) {item.Label}{size}{alt}");
                }
            }
            else
            {
                sb.AppendLine($"- [slide:{activeSlideIndex}] (Slide) Toàn bộ Slide {activeSlideIndex}");
            }

            sb.AppendLine($"(Dùng office_inspect_visual với ID \"slide:<số>\" [1..{totalSlides}] để xem ảnh toàn slide hoặc \"slide:{activeSlideIndex}:shape:<tên>\" để xem từng đối tượng.)");
        }
        catch { }
    }

    private static IReadOnlyList<VisualItemDescriptor> ListSlideVisualsOnUi(dynamic pres, dynamic activeSlide, int maxItems)
    {
        var list = new List<VisualItemDescriptor>();
        try
        {
            int activeIdx = (int)activeSlide.SlideIndex;
            int totalSlides = (int)pres.Slides.Count;
            list.Add(new VisualItemDescriptor(
                $"slide:{activeIdx}",
                "Slide",
                $"Toàn bộ Slide {activeIdx}/{totalSlides}",
                $"Slide {activeIdx}",
                0,
                0,
                totalSlides > 1 ? $"Có thể xem slide khác bằng slide:1..{totalSlides}" : null));

            foreach (var item in CollectSlideShapes(activeSlide, activeIdx, Math.Max(1, maxItems - 1)))
            {
                ScriptKeepAlive.Pulse();
                list.Add(item);
            }
        }
        catch { }

        return list;
    }

    private static List<VisualItemDescriptor> CollectSlideShapes(dynamic slide, int slideIndex, int maxItems)
    {
        var items = new List<VisualItemDescriptor>();
        try
        {
            foreach (dynamic shape in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                if (items.Count >= maxItems)
                {
                    break;
                }

                var kind = ClassifyPowerPointShape(shape);
                var hasText = false;
                try { hasText = (int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0; } catch { }
                if (kind == "Shape" && hasText)
                {
                    continue;
                }

                var shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
                var wPx = PointsToPx(SafeDouble(() => shape.Width));
                var hPx = PointsToPx(SafeDouble(() => shape.Height));
                var alt = SafeString(() => shape.AlternativeText);
                items.Add(new VisualItemDescriptor(
                    $"slide:{slideIndex}:shape:{shapeName}",
                    kind,
                    shapeName,
                    $"Slide {slideIndex}",
                    wPx,
                    hPx,
                    alt));
            }
        }
        catch { }

        return items;
    }

    private static OfficeImagePayload? ExtractPptVisualOnUi(dynamic pres, dynamic activeSlide, string visualId)
    {
        try
        {
            if (visualId.StartsWith("slide:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = visualId[6..];
                var shapeSep = rest.IndexOf(":shape:", StringComparison.OrdinalIgnoreCase);
                if (shapeSep > 0)
                {
                    if (!int.TryParse(rest[..shapeSep].Trim(), out var slideNum) || slideNum < 1 || slideNum > (int)pres.Slides.Count)
                    {
                        return null;
                    }

                    var shapeKey = rest[(shapeSep + 7)..].Trim();
                    if (string.IsNullOrEmpty(shapeKey)) return null;

                    dynamic slide = pres.Slides[slideNum];
                    var shape = FindShape(slide, shapeKey);
                    if (shape is null) return null;

                    var kind = ClassifyPowerPointShape(shape);
                    var shapeName = Convert.ToString((object?)shape.Name) ?? shapeKey;
                    return ExportShapeToPayload(shape, visualId, $"{shapeName} (Slide {slideNum})", $"PowerPoint{kind}");
                }

                if (int.TryParse(rest.Trim(), out var sIdx) && sIdx >= 1 && sIdx <= (int)pres.Slides.Count)
                {
                    dynamic slide = pres.Slides[sIdx];
                    return ExportSlideToPayload(pres, slide, visualId, $"Slide {sIdx}");
                }

                return null;
            }

            if (visualId.StartsWith("shape:", StringComparison.OrdinalIgnoreCase))
            {
                var shapeKey = visualId[6..].Trim();
                if (string.IsNullOrEmpty(shapeKey)) return null;

                var shape = FindShape(activeSlide, shapeKey);
                if (shape is null) return null;

                int slideIndex = (int)activeSlide.SlideIndex;
                var kind = ClassifyPowerPointShape(shape);
                var shapeName = Convert.ToString((object?)shape.Name) ?? shapeKey;
                return ExportShapeToPayload(shape, visualId, $"{shapeName} (Slide {slideIndex})", $"PowerPoint{kind}");
            }
        }
        catch
        {
            return null;
        }

        return null;
    }

    private static dynamic? FindShape(dynamic slide, string nameOrIndex)
    {
        try
        {
            return slide.Shapes[nameOrIndex];
        }
        catch { }

        try
        {
            if (int.TryParse(nameOrIndex, out var idx) && idx >= 1 && idx <= (int)slide.Shapes.Count)
            {
                return slide.Shapes[idx];
            }

            foreach (dynamic candidate in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                var n = Convert.ToString((object?)candidate.Name);
                if (string.Equals(n, nameOrIndex, StringComparison.OrdinalIgnoreCase))
                {
                    return candidate;
                }
            }
        }
        catch { }

        return null;
    }

    private static OfficeImagePayload? ExportShapeToPayload(dynamic shape, string id, string label, string sourceKind)
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_shape_{Guid.NewGuid():N}.png");
        try
        {
            // ppShapeFormatPNG = 2, ppRelativeToSlide = 1
            shape.Export(tempPath, 2, 0, 0, 1);
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, sourceKind);
        }
        catch
        {
            return null;
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    private static OfficeImagePayload? ExportSlideToPayload(dynamic pres, dynamic slide, string id, string label)
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_slide_{Guid.NewGuid():N}.png");
        try
        {
            double slideW = 0;
            double slideH = 0;
            try
            {
                slideW = Convert.ToDouble((object?)pres.PageSetup.SlideWidth);
                slideH = Convert.ToDouble((object?)pres.PageSetup.SlideHeight);
            }
            catch { }

            int exportW = 1536;
            int exportH = slideW > 0 && slideH > 0 ? Math.Max(1, (int)Math.Round(exportW * (slideH / slideW))) : 864;
            slide.Export(tempPath, "PNG", exportW, exportH);
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, "PowerPointSlideExport");
        }
        catch
        {
            return null;
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    private List<OfficeImagePayload> ExportShapeSelectionVisualsOnUi(
        dynamic pres,
        dynamic slide,
        object shapeRangeObj,
        IReadOnlyList<object> shapes,
        string pinId,
        int slideIndex,
        string label)
    {
        var results = new List<OfficeImagePayload>();
        if (shapes.Count == 0)
        {
            return results;
        }

        // Primary: Hybrid WYSIWYG Slide Export + Crop to union bounding box when inside slide bounds.
        var bounds = OfficeShapeInspector.ComputeUnionBoundsPt(shapes);
        double slideW = SafeDouble(() => pres.PageSetup.SlideWidth);
        double slideH = SafeDouble(() => pres.PageSetup.SlideHeight);
        if (bounds is not null && slideW > 0 && slideH > 0)
        {
            double ix1 = Math.Max(0, bounds.Left);
            double iy1 = Math.Max(0, bounds.Top);
            double ix2 = Math.Min(slideW, bounds.Right);
            double iy2 = Math.Min(slideH, bounds.Bottom);
            double shapeArea = Math.Max(1.0, bounds.Width * bounds.Height);
            double interArea = Math.Max(0.0, ix2 - ix1) * Math.Max(0.0, iy2 - iy1);

            if (interArea / shapeArea >= 0.85)
            {
                double pad = Math.Clamp(Math.Max(bounds.Width, bounds.Height) * 0.05, 8.0, 24.0);
                double normLeft = Math.Clamp((bounds.Left - pad) / slideW, 0.0, 1.0);
                double normTop = Math.Clamp((bounds.Top - pad) / slideH, 0.0, 1.0);
                double normRight = Math.Clamp((bounds.Right + pad) / slideW, 0.0, 1.0);
                double normBottom = Math.Clamp((bounds.Bottom + pad) / slideH, 0.0, 1.0);

                double spanNorm = Math.Max(normRight - normLeft, normBottom - normTop);
                int desiredW = spanNorm > 0.02 ? (int)Math.Ceiling(960.0 / spanNorm) : 3072;
                int exportW = Math.Clamp(desiredW, 1536, 3072);
                int exportH = Math.Max(1, (int)Math.Round(exportW * (slideH / slideW)));

                var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_crop_{Guid.NewGuid():N}.png");
                try
                {
                    slide.Export(tempPath, "PNG", exportW, exportH);
                    var cropped = OfficeImageNormalizer.NormalizeCroppedRegionFromFile(
                        tempPath,
                        normLeft,
                        normTop,
                        normRight,
                        normBottom,
                        pinId,
                        label,
                        "PowerPointSlideCrop");
                    if (cropped is not null)
                    {
                        results.Add(cropped);
                        return results;
                    }
                }
                catch { }
                finally
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                }
            }
        }

        // Fallback 1: ShapeRange.Export (or single Shape.Export).
        var primarySourceKind = shapes.Count > 1
            ? "PowerPointShapeRange"
            : $"PowerPoint{ClassifyPowerPointShape((dynamic)shapes[0])}";
        var rangeImg = ExportShapeToPayload((dynamic)shapeRangeObj, pinId, label, primarySourceKind);
        if (rangeImg is null && shapes.Count == 1)
        {
            rangeImg = ExportShapeToPayload((dynamic)shapes[0], pinId, label, primarySourceKind);
        }

        if (rangeImg is not null)
        {
            results.Add(rangeImg);
            return results;
        }

        // Fallback 2: Export each shape individually if combined ShapeRange.Export failed.
        if (shapes.Count > 1)
        {
            var limit = Math.Min(6, shapes.Count);
            for (var i = 0; i < limit; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic shp = shapes[i];
                string sName = SafeString(() => shp.Name) ?? $"Shape {i + 1}";
                var sKind = ClassifyPowerPointShape(shp);
                var singleImg = ExportShapeToPayload(shp, $"{pinId}_{i + 1}", $"{sName} (Slide {slideIndex})", $"PowerPoint{sKind}");
                if (singleImg is not null)
                {
                    results.Add(singleImg);
                }
            }

            if (results.Count > 0)
            {
                return results;
            }
        }

        // Fallback 3: Full slide export.
        var slideImg = ExportSlideToPayload(pres, slide, pinId, $"Slide {slideIndex} ({label})");
        if (slideImg is not null)
        {
            results.Add(slideImg);
        }

        return results;
    }

    private static bool IsStyledNonPlaceholderShape(object shapeObj)
    {
        try
        {
            dynamic shape = shapeObj;
            int type = 0;
            try { type = (int)shape.Type; } catch { }
            if (type == 14 /* msoPlaceholder */)
            {
                return false;
            }

            try
            {
                if (Convert.ToInt32((object?)shape.Fill.Visible) != 0)
                {
                    return true;
                }
            }
            catch { }

            try
            {
                if (Convert.ToInt32((object?)shape.Line.Visible) != 0)
                {
                    return true;
                }
            }
            catch { }
        }
        catch { }

        return false;
    }

    private static string ClassifyPowerPointShape(dynamic shape)
    {
        try { if ((int)shape.HasChart != 0) return "Chart"; } catch { }
        try { if ((int)shape.HasSmartArt != 0) return "SmartArt"; } catch { }
        try { if ((int)shape.HasTable != 0) return "Table"; } catch { }
        try
        {
            int type = (int)shape.Type;
            return type switch
            {
                13 or 11 => "Picture",
                6 => "Group",
                7 or 10 => "OLE",
                _ => "Shape"
            };
        }
        catch
        {
            return "Shape";
        }
    }

    private static void AppendSlideShapesRecursive(StringBuilder sb, object shapesObj, int depth, ref int remainingChars)
    {
        if (depth > 4 || remainingChars <= 0)
        {
            return;
        }

        try
        {
            dynamic shapes = shapesObj;
            foreach (dynamic shape in shapes)
            {
                ScriptKeepAlive.Pulse();
                if (remainingChars <= 0)
                {
                    break;
                }

                try
                {
                    string shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
                    int shapeType = 0;
                    try { shapeType = (int)shape.Type; } catch { }

                    if (shapeType == 6 /* msoGroup */)
                    {
                        try
                        {
                            AppendSlideShapesRecursive(sb, (object)shape.GroupItems, depth + 1, ref remainingChars);
                            continue;
                        }
                        catch { }
                    }

                    bool hasText = false;
                    try { hasText = (int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0; } catch { }
                    if (hasText)
                    {
                        string text = (Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', '\n').Trim();
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            var cap = Math.Min(1200, Math.Max(80, remainingChars));
                            var snippet = text.Length > cap ? text[..cap] + "…" : text;
                            var line = $"[{shapeName}]: {snippet}";
                            sb.AppendLine(line);
                            remainingChars -= line.Length;
                        }
                    }

                    bool hasTable = false;
                    try { hasTable = (int)shape.HasTable != 0; } catch { }
                    if (hasTable)
                    {
                        var tableText = FormatPowerPointTable((object)shape.Table, shapeName);
                        if (!string.IsNullOrWhiteSpace(tableText))
                        {
                            sb.AppendLine(tableText);
                            remainingChars -= tableText.Length;
                        }
                    }

                    bool hasSmartArt = false;
                    try { hasSmartArt = (int)shape.HasSmartArt != 0; } catch { }
                    if (hasSmartArt)
                    {
                        var smartText = FormatPowerPointSmartArt((object)shape.SmartArt, shapeName);
                        if (!string.IsNullOrWhiteSpace(smartText))
                        {
                            sb.AppendLine(smartText);
                            remainingChars -= smartText.Length;
                        }
                    }

                    bool hasChart = false;
                    try { hasChart = (int)shape.HasChart != 0; } catch { }
                    if (hasChart)
                    {
                        var chartText = FormatPowerPointChart((object)shape.Chart, shapeName);
                        if (!string.IsNullOrWhiteSpace(chartText))
                        {
                            sb.AppendLine(chartText);
                            remainingChars -= chartText.Length;
                        }
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private static string ExtractShapeStructuredText(object shapeObj)
    {
        var sb = new StringBuilder();
        try
        {
            dynamic shape = shapeObj;
            string shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
            int shapeType = 0;
            try { shapeType = (int)shape.Type; } catch { }

            if (shapeType == 6 /* msoGroup */)
            {
                var budget = 3000;
                AppendSlideShapesRecursive(sb, (object)shape.GroupItems, depth: 1, ref budget);
            }
            else
            {
                try
                {
                    if ((int)shape.HasTable != 0)
                    {
                        sb.AppendLine(FormatPowerPointTable((object)shape.Table, shapeName));
                    }
                }
                catch { }

                try
                {
                    if ((int)shape.HasSmartArt != 0)
                    {
                        sb.AppendLine(FormatPowerPointSmartArt((object)shape.SmartArt, shapeName));
                    }
                }
                catch { }

                try
                {
                    if ((int)shape.HasChart != 0)
                    {
                        sb.AppendLine(FormatPowerPointChart((object)shape.Chart, shapeName));
                    }
                }
                catch { }
            }
        }
        catch { }

        return sb.ToString().Trim();
    }

    private static string FormatPowerPointTable(object tableObj, string shapeName)
    {
        try
        {
            dynamic tbl = tableObj;
            int rows = (int)tbl.Rows.Count;
            int cols = (int)tbl.Columns.Count;
            if (rows <= 0 || cols <= 0) return string.Empty;

            var maxRows = Math.Min(12, rows);
            var maxCols = Math.Min(10, cols);
            var sb = new StringBuilder();
            sb.AppendLine($"[Bảng {shapeName} ({rows}x{cols})]:");
            for (var r = 1; r <= maxRows; r++)
            {
                ScriptKeepAlive.Pulse();
                var cells = new List<string>(maxCols);
                for (var c = 1; c <= maxCols; c++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var val = (Convert.ToString((object?)tbl.Cell(r, c).Shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', ' ').Replace('\n', ' ').Trim();
                        cells.Add(val);
                    }
                    catch
                    {
                        cells.Add(string.Empty);
                    }
                }

                sb.AppendLine($"  Hàng {r}: {string.Join(" | ", cells)}");
            }

            if (rows > maxRows || cols > maxCols)
            {
                sb.AppendLine($"  ... (hiển thị {maxRows}x{maxCols}/{rows}x{cols})");
            }

            return sb.ToString().TrimEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string FormatPowerPointSmartArt(object smartArtObj, string shapeName)
    {
        try
        {
            dynamic sa = smartArtObj;
            var sb = new StringBuilder();
            sb.AppendLine($"[SmartArt {shapeName}]:");
            var count = 0;
            foreach (dynamic node in sa.AllNodes)
            {
                ScriptKeepAlive.Pulse();
                if (count >= 40) break;
                try
                {
                    int level = 1;
                    try { level = Math.Clamp((int)node.Level, 1, 6); } catch { }
                    string text = (Convert.ToString((object?)node.TextFrame2.TextRange.Text) ?? string.Empty)
                        .Replace('\r', ' ').Replace('\n', ' ').Trim();
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        sb.AppendLine($"{new string(' ', (level - 1) * 2)}- {text}");
                        count++;
                    }
                }
                catch { }
            }

            return count > 0 ? sb.ToString().TrimEnd() : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string FormatPowerPointChart(object chartObj, string shapeName)
    {
        try
        {
            dynamic ch = chartObj;
            string title = string.Empty;
            try
            {
                if ((bool)ch.HasTitle)
                {
                    title = (Convert.ToString((object?)ch.ChartTitle.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                }
            }
            catch { }

            int chartType = 0;
            try { chartType = (int)ch.ChartType; } catch { }

            var sb = new StringBuilder();
            sb.AppendLine(string.IsNullOrWhiteSpace(title)
                ? $"[Biểu đồ {shapeName}] (ChartType={chartType})"
                : $"[Biểu đồ {shapeName}] Tiêu đề: \"{title}\" (ChartType={chartType})");

            // No Chart.SeriesCollection() / ChartData here (rule R5, DOC/large-document-performance-process.md): on a
            // chart linked to an external workbook that call kills Word, and PowerPoint shares the same chart engine.
            sb.AppendLine("  (Xem nội dung bằng office_inspect_visual; không đọc SeriesCollection/ChartData nếu biểu đồ liên kết file ngoài.)");
            return sb.ToString().TrimEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    private static void AppendSlideExtras(StringBuilder sb, dynamic activeSlide, int slideIndex)
    {
        // Speaker Notes
        try
        {
            var notesParts = new List<string>();
            foreach (dynamic nShape in activeSlide.NotesPage.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)nShape.HasTextFrame == 0 || (int)nShape.TextFrame.HasText == 0)
                    {
                        continue;
                    }

                    // Skip slide number placeholder (ppPlaceholderSlideNumber = 13).
                    try
                    {
                        if ((int)nShape.PlaceholderFormat.Type == 13)
                        {
                            continue;
                        }
                    }
                    catch { }

                    var noteText = (Convert.ToString((object?)nShape.TextFrame.TextRange.Text) ?? string.Empty)
                        .Replace('\r', '\n').Trim();
                    if (!string.IsNullOrWhiteSpace(noteText))
                    {
                        notesParts.Add(noteText);
                    }
                }
                catch { }
            }

            if (notesParts.Count > 0)
            {
                var combined = string.Join("\n", notesParts);
                if (combined.Length > 1500) combined = combined[..1500] + "…";
                sb.AppendLine($"[Ghi chú diễn giả (Speaker Notes) Slide {slideIndex}]: {combined}");
            }
        }
        catch { }

        // Comments
        try
        {
            int cCount = (int)activeSlide.Comments.Count;
            if (cCount > 0)
            {
                sb.AppendLine($"[Bình luận Slide {slideIndex}] ({cCount} bình luận):");
                var max = Math.Min(15, cCount);
                for (var i = 1; i <= max; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic cm = activeSlide.Comments[i];
                        var author = SafeString(() => cm.Author) ?? "Ẩn danh";
                        var cText = (Convert.ToString((object?)cm.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(cText))
                        {
                            if (cText.Length > 200) cText = cText[..200] + "…";
                            sb.AppendLine($"- {author}: {cText}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        // Hyperlinks
        try
        {
            int hCount = (int)activeSlide.Hyperlinks.Count;
            if (hCount > 0)
            {
                sb.AppendLine($"[Liên kết (Hyperlinks) Slide {slideIndex}]:");
                var max = Math.Min(15, hCount);
                for (var i = 1; i <= max; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hl = activeSlide.Hyperlinks[i];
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
    }

    private static void AppendAllSlidesOutline(StringBuilder sb, dynamic pres, int activeSlideIndex, int totalSlides)
    {
        try
        {
            try
            {
                dynamic secProps = pres.SectionProperties;
                int secCount = (int)secProps.Count;
                if (secCount > 0)
                {
                    var secList = new List<string>();
                    for (var s = 1; s <= Math.Min(15, secCount); s++)
                    {
                        ScriptKeepAlive.Pulse();
                        try
                        {
                            string secName = Convert.ToString((object?)secProps.Name(s)) ?? $"Section {s}";
                            int firstSlide = (int)secProps.FirstSlide(s);
                            secList.Add($"{secName} (từ Slide {firstSlide})");
                        }
                        catch { }
                    }

                    if (secList.Count > 0)
                    {
                        sb.AppendLine($"[Các phần (Sections)]: {string.Join(", ", secList)}");
                    }
                }
            }
            catch { }

            if (totalSlides <= 1)
            {
                return;
            }

            sb.AppendLine($"[Mục lục toàn bộ {totalSlides} Slide]:");
            var maxSlides = Math.Min(40, totalSlides);
            for (var i = 1; i <= maxSlides; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic s = pres.Slides[i];
                    var title = TryGetSlideTitle((object)s);
                    var hidden = false;
                    try { hidden = (int)s.SlideShowTransition.Hidden != 0; } catch { }

                    int tables = 0, charts = 0, pics = 0, smarts = 0;
                    CountSlideElements((object)s.Shapes, depth: 0, ref tables, ref charts, ref pics, ref smarts);
                    var notesLen = SafeSlideNotesFlag((object)s);

                    var flags = new List<string>();
                    if (i == activeSlideIndex) flags.Add("ĐANG MỞ");
                    if (hidden) flags.Add("ẨN");
                    var flagText = flags.Count > 0 ? " [" + string.Join(", ", flags) + "]" : string.Empty;

                    var counts = new List<string>();
                    if (tables > 0) counts.Add($"{tables} bảng");
                    if (charts > 0) counts.Add($"{charts} biểu đồ");
                    if (pics > 0) counts.Add($"{pics} ảnh");
                    if (smarts > 0) counts.Add($"{smarts} SmartArt");
                    if (notesLen) counts.Add("có ghi chú");
                    var countText = counts.Count > 0 ? $" ({string.Join(", ", counts)})" : string.Empty;

                    var titleText = string.IsNullOrWhiteSpace(title) ? "(không tiêu đề)" : $"\"{title}\"";
                    sb.AppendLine($"- Slide {i}{flagText}: {titleText}{countText}");
                }
                catch { }
            }

            if (totalSlides > maxSlides)
            {
                sb.AppendLine($"... (hiển thị {maxSlides}/{totalSlides} slide; dùng office_query duyệt doc.Slides[i] để xem phần còn lại).");
            }
        }
        catch { }
    }

    private static string? TryGetSlideTitle(object slideObj)
    {
        try
        {
            dynamic slide = slideObj;
            try
            {
                if ((int)slide.Shapes.HasTitle != 0)
                {
                    var t = (Convert.ToString((object?)slide.Shapes.Title.TextFrame.TextRange.Text) ?? string.Empty)
                        .Replace('\r', ' ').Replace('\n', ' ').Trim();
                    if (!string.IsNullOrWhiteSpace(t))
                    {
                        return t.Length <= 80 ? t : t[..80] + "…";
                    }
                }
            }
            catch { }

            foreach (dynamic shape in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0)
                    {
                        var t = (Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(t))
                        {
                            return t.Length <= 80 ? t : t[..80] + "…";
                        }
                    }
                }
                catch { }
            }
        }
        catch { }

        return null;
    }

    private static void CountSlideElements(object shapesObj, int depth, ref int tables, ref int charts, ref int pics, ref int smarts)
    {
        if (depth > 3) return;
        try
        {
            dynamic shapes = shapesObj;
            foreach (dynamic shape in shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    int t = 0;
                    try { t = (int)shape.Type; } catch { }
                    if (t == 6 /* msoGroup */)
                    {
                        CountSlideElements((object)shape.GroupItems, depth + 1, ref tables, ref charts, ref pics, ref smarts);
                        continue;
                    }

                    if (t == 13 || t == 11) pics++;
                    try { if ((int)shape.HasTable != 0) tables++; } catch { }
                    try { if ((int)shape.HasChart != 0) charts++; } catch { }
                    try { if ((int)shape.HasSmartArt != 0) smarts++; } catch { }
                }
                catch { }
            }
        }
        catch { }
    }

    private static bool SafeSlideNotesFlag(object slideObj)
    {
        try
        {
            dynamic slide = slideObj;
            foreach (dynamic nShape in slide.NotesPage.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)nShape.HasTextFrame == 0 || (int)nShape.TextFrame.HasText == 0) continue;
                    try { if ((int)nShape.PlaceholderFormat.Type == 13) continue; } catch { }
                    var text = Convert.ToString((object?)nShape.TextFrame.TextRange.Text);
                    if (!string.IsNullOrWhiteSpace(text)) return true;
                }
                catch { }
            }
        }
        catch { }

        return false;
    }
}
