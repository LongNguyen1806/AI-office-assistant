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

    private const int MaxListedPages = 20;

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
}
