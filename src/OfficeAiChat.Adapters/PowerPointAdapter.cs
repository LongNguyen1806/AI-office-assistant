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
    private readonly Stack<(int SlideId, string ShapeName, string PrevText)> _undoStack = new();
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
        return Task.FromResult(InvokeOnUi(() =>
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
                string prevText = Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty;
                _undoStack.Push((target.SlideId, target.ShapeName, prevText));

                try { _pptApp.StartNewUndoEntry(); } catch { }

                var written = NormalizeForPowerPointWrite(newText);
                dynamic range = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                range.Text = written;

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
        return Task.FromResult(InvokeOnUi(() =>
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
                    string prevText = Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty;
                    _undoStack.Push((target.SlideId, target.ShapeName, prevText));

                    shape.TextFrame.TextRange.InsertAfter(formatted);
                    return true;
                }

                dynamic sel = Win().Selection;
                int selType = (int)sel.Type;
                if (selType == 3 /* ppSelectionText */)
                {
                    try
                    {
                        if ((int)sel.ShapeRange.Count >= 1)
                        {
                            dynamic shape = sel.ShapeRange[1];
                            int slideId = (int)Win().View.Slide.SlideID;
                            string shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                            string prevText = Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty;
                            if (!string.IsNullOrEmpty(shapeName))
                            {
                                _undoStack.Push((slideId, shapeName, prevText));
                            }
                        }
                    }
                    catch { }

                    sel.TextRange.InsertAfter(formatted);
                    return true;
                }

                if (selType == 2 /* ppSelectionShapes */
                    && (int)sel.ShapeRange.Count >= 1
                    && (int)sel.ShapeRange[1].HasTextFrame != 0)
                {
                    dynamic shape = sel.ShapeRange[1];
                    int slideId = (int)Win().View.Slide.SlideID;
                    string shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                    string prevText = Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty;
                    if (!string.IsNullOrEmpty(shapeName))
                    {
                        _undoStack.Push((slideId, shapeName, prevText));
                    }

                    shape.TextFrame.TextRange.InsertAfter(formatted);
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
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetWindow() is null || _undoStack.Count == 0)
                {
                    return false;
                }

                ClearLastHighlightInternal();
                var snap = _undoStack.Pop();
                dynamic slide = Pres().Slides.FindBySlideID(snap.SlideId);
                dynamic shape = slide.Shapes[snap.ShapeName];
                shape.TextFrame.TextRange.Text = snap.PrevText;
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

        return Task.FromResult(InvokeOnUi(() =>
        {
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            try
            {
                ClearLastHighlightInternal();
                try { _pptApp.StartNewUndoEntry(); } catch { }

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

                void HighlightFn(object target)
                {
                    try { TryHighlightTextRange(target); } catch { }
                }

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj))
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);

                if (!string.IsNullOrEmpty(pinId))
                {
                    _pins.Remove(pinId);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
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

        return Task.FromResult(InvokeOnUi(() =>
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
