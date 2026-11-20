using System.Text;
using System.Windows.Forms;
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
                int activeSlideIndex = (int)Win().View.Slide.SlideIndex;

                var sb = new StringBuilder();
                sb.AppendLine($"PowerPoint: {name} ({totalSlides} slide, đang mở Slide {activeSlideIndex})");

                dynamic activeSlide = Win().View.Slide;
                foreach (dynamic shape in activeSlide.Shapes)
                {
                    if ((int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0)
                    {
                        string shapeName = Convert.ToString((object?)shape.Name) ?? "TextBox";
                        string text = (Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', '\n').Trim();
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            sb.AppendLine($"[{shapeName}]: {text}");
                        }
                    }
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
                if (TryGetWindow() is null)
                {
                    return null;
                }

                dynamic sel = Win().Selection;
                int selType = (int)sel.Type;
                dynamic slide = Win().View.Slide;
                int slideId = (int)slide.SlideID;
                int slideIndex = (int)slide.SlideIndex;

                dynamic textRange;
                string shapeName;

                if (selType == 3 /* ppSelectionText */)
                {
                    textRange = sel.TextRange;
                    dynamic shape = textRange.Parent.Parent;
                    shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                }
                else if (selType == 2 /* ppSelectionShapes */ && (int)sel.ShapeRange.Count >= 1)
                {
                    dynamic shape = sel.ShapeRange[1];
                    if ((int)shape.HasTextFrame == 0)
                    {
                        return null;
                    }

                    textRange = shape.TextFrame.TextRange;
                    shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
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

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnBoundDocument(() =>
        {
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            string? fingerprintBefore = null;
            try
            {
                ClearLastHighlightInternal();
                try { _pptApp.StartNewUndoEntry(); } catch { }

                dynamic pres = Pres();
                fingerprintBefore = ComputeFingerprint(pres);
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
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj))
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
                    if (fingerprintBefore is not null && ComputeFingerprint(Pres()) != fingerprintBefore)
                    {
                        RunNativeUndo();
                    }
                }
                catch { }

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
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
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
        }));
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
                dynamic slide = pres.Slides[i];
                int shapeCount = (int)slide.Shapes.Count;
                sb.Append((int)slide.SlideID).Append(':').Append(shapeCount).Append(';');
                for (var j = 1; j <= shapeCount; j++)
                {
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

        throw new InvalidOperationException("UI dispatcher chưa sẵn sàng để thực thi thao tác PowerPoint COM trên STA thread.");
    }

    private static string NormalizeForPowerPointWrite(string text)
    {
        return text
            .Replace("\r\n", "\r")
            .Replace('\n', '\r')
            .Trim();
    }
}
