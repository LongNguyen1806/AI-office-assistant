using System.Diagnostics;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Time and recursion budget for AI-generated scripts that run synchronously on the Office STA UI thread.
/// <see cref="ScriptGuardRewriter"/> injects calls to <see cref="Tick"/> into every loop and
/// <see cref="Enter"/>/<see cref="Exit"/> around local functions and block lambdas,
/// so a runaway script throws instead of freezing Word/Excel/PowerPoint.
/// </summary>
public sealed class ScriptExecutionGuard
{
    /// <summary>Name of the global the rewritten script uses to reach this guard.</summary>
    public const string GlobalName = "__ai_guard";

    public const int DefaultMaxDepth = 200;

    private long _deadlineTimestamp;
    private int _depth;
    private TimeSpan _budget;

    public int MaxDepth { get; init; } = DefaultMaxDepth;

    /// <summary>
    /// Called from every loop tick and every COM call/assignment the script makes: the host uses it to tell Windows
    /// the Office UI thread is still alive while a long script runs (it must be cheap and must not dispatch messages).
    /// </summary>
    public Action? KeepAlive { get; set; }

    /// <summary>The COM object the last call/assignment acted on (for tracing a failed write to its sheet).</summary>
    public object? LastTarget { get; set; }

    /// <summary>Member of that call/assignment ("Value2", "Delete", "Name"...).</summary>
    public string? LastMember { get; private set; }

    /// <summary>Host check before a call/assignment on a COM object; it may throw to stop the script there.</summary>
    public Action<object, string>? BeforeComAction { get; set; }

    /// <summary>
    /// Injected around the receiver of every COM call and assignment (<c>x.P = v</c> → <c>Target(x, "P").P = v</c>):
    /// records what is acted on and lets the host stop it first. Returns the receiver unchanged.
    /// </summary>
    public dynamic Target(object receiver, string member)
    {
        LastTarget = receiver;
        LastMember = member;
        BeforeComAction?.Invoke(receiver, member);
        return receiver;
    }

    public void Start(TimeSpan budget)
    {
        _budget = budget;
        _depth = 0;
        _pathArgumentSeen.Clear();
        _deadlineTimestamp = budget > TimeSpan.Zero
            ? Stopwatch.GetTimestamp() + (long)(budget.TotalSeconds * Stopwatch.Frequency)
            : 0;
    }

    public void Tick()
    {
        KeepAlive?.Invoke();
        if (_deadlineTimestamp != 0 && Stopwatch.GetTimestamp() > _deadlineTimestamp)
        {
            throw new TimeoutException(
                $"Script chạy quá {(int)_budget.TotalSeconds}s nên đã bị dừng để tránh treo Office. " +
                "Hãy dùng thao tác theo khối (đọc/ghi mảng 2D, xl.ReadValues/WriteValues) thay vì lặp từng ô.");
        }
    }

    public void Enter()
    {
        Tick();
        if (++_depth > MaxDepth)
        {
            _depth = 0;
            throw new InsufficientExecutionStackException(
                $"Script đệ quy quá sâu (> {MaxDepth} cấp) nên đã bị dừng để tránh làm sập Office.");
        }
    }

    public void Exit()
    {
        if (_depth > 0)
        {
            _depth--;
        }
    }

    /// <summary>
    /// Runtime check injected around every value written to / passed into an Office COM object, so a formula
    /// assembled at run time (e.g. "=WEB" + "SERVICE(...)") is caught before Office ever sees it.
    /// </summary>
    public T Check<T>(T value) => CheckContent(value, ActiveContentContext.Cell);

    /// <summary>
    /// Same as <see cref="Check{T}(T)"/> with the assigned member ("Receiver.Member", "Receiver[]") so the rules
    /// match where the value goes: Word/PowerPoint text is never evaluated, a Word field code is.
    /// </summary>
    public T Check<T>(T value, string member) => CheckContent(value, ContextForMember(member));

    /// <summary>Members whose text Office never evaluates (Range.Text, TextRange.Text, captions...).</summary>
    private static readonly HashSet<string> PlainTextMembers = new(StringComparer.Ordinal)
    {
        "Text", "Caption", "Title", "AlternativeText", "Descr", "PlaceholderText"
    };

    /// <summary>Methods whose string arguments are inserted as plain text.</summary>
    private static readonly HashSet<string> PlainTextMethods = new(StringComparer.Ordinal)
    {
        // Not Excel Range.Replace / Characters.Insert: those can turn a cell into a formula.
        "InsertAfter", "InsertBefore", "TypeText", "AddComment", "AddCommentThreaded", "Execute", "SetPlaceholderText"
    };

    /// <summary>Methods that evaluate their argument as a formula whether or not it starts with "=".</summary>
    private static readonly HashSet<string> FormulaMethods = new(StringComparer.Ordinal)
    {
        "Evaluate", "_Evaluate", "ExecuteExcel4Macro", "ConvertFormula"
    };

    internal static ActiveContentContext ContextForMember(string? member)
    {
        if (string.IsNullOrEmpty(member))
        {
            return ActiveContentContext.Cell;
        }

        var dot = member.LastIndexOf('.');
        var name = dot >= 0 ? member[(dot + 1)..] : member;
        var receiver = dot >= 0 ? member[..dot] : string.Empty;
        if (name == "Text" && receiver == "Code")
        {
            return ActiveContentContext.FieldCode; // Word Field.Code.Text rewrites a field's instruction
        }

        return PlainTextMembers.Contains(name) ? ActiveContentContext.PlainText : ActiveContentContext.Cell;
    }

    internal static ActiveContentContext ContextForCall(string receiver, string method)
    {
        if (method == "Add" && receiver == "Fields")
        {
            return ActiveContentContext.FieldCode;
        }

        if (method == "InsertXML")
        {
            return ActiveContentContext.Xml;
        }

        if (method == "Add" && receiver == "Comments")
        {
            return ActiveContentContext.PlainText; // Word Comments.Add(range, text)
        }

        if (FormulaMethods.Contains(method))
        {
            return ActiveContentContext.Formula;
        }

        return PlainTextMethods.Contains(method) ? ActiveContentContext.PlainText : ActiveContentContext.Cell;
    }

    private T CheckContent<T>(T value, ActiveContentContext context)
    {
        KeepAlive?.Invoke();
        switch (value)
        {
            case string text:
                var checkedText = ActiveContentGate.Inspect(text, context);
                return ReferenceEquals(checkedText, text) ? value : (T)(object)checkedText;
            case Array array:
                ActiveContentGate.InspectArray(array, context);
                return value;
            default:
                return value;
        }
    }

    /// <summary>The chat's linked folder or file: the only place file-taking COM methods may read from or write to.</summary>
    public string? LinkedPath { get; set; }

    /// <summary>COM methods whose first text argument is a file the method reads.</summary>
    public static readonly IReadOnlySet<string> ReadPathMethods = new HashSet<string>(StringComparer.Ordinal)
    {
        "Open", "OpenText", "OpenXML", "InsertFile", "InsertFromFile", "AddPicture", "AddPicture2",
        "AddMediaObject", "AddMediaObject2", "Merge", "Compare", "XmlImport", "UserPicture", "UserTextured",
        "ImportFragment", "ApplyTemplate", "ApplyTheme", "LoadThemeColorScheme", "LoadThemeFontScheme"
    };

    /// <summary>Read methods that only take a picture: a real local picture file is allowed from any folder.</summary>
    private static readonly HashSet<string> PictureMethods = new(StringComparer.Ordinal)
    {
        "AddPicture", "AddPicture2", "UserPicture", "UserTextured"
    };

    /// <summary>COM methods whose first text argument is a file the method writes.</summary>
    public static readonly IReadOnlySet<string> WritePathMethods = new HashSet<string>(StringComparer.Ordinal)
    {
        "SaveAs", "SaveAs2", "SaveCopyAs", "SaveCopyAs2", "ExportAsFixedFormat", "ExportAsFixedFormat2",
        "ExportAsFixedFormat3", "Export"
    };

    /// <summary>Word field types a script may create with doc.Fields.Add(range, type, ...): page/date/TOC/ref style fields only.</summary>
    private static readonly HashSet<int> SafeWordFieldTypes = [-1, 3, 12, 13, 26, 31, 32, 33, 37, 88];

    private readonly Dictionary<int, bool> _pathArgumentSeen = [];

    /// <summary>
    /// Runtime check injected around every argument of a COM method call (<paramref name="site"/> identifies the call in
    /// the script, <paramref name="call"/> is "Receiver.Method", <paramref name="index"/> the argument position).
    /// File arguments are resolved by <see cref="PathPolicy"/> and replaced with the full path; network locations are refused.
    /// </summary>
    public T Arg<T>(int site, string call, int index, T value)
    {
        var dot = call.LastIndexOf('.');
        var method = dot >= 0 ? call[(dot + 1)..] : call;
        var receiver = dot >= 0 ? call[..dot] : string.Empty;
        var context = ContextForCall(receiver, method);
        value = CheckContent(value, context);

        if (index == 0)
        {
            _pathArgumentSeen[site] = false;
        }

        if (method == "Add" && receiver == "Fields" && index == 1 && value is not null and not string &&
            TryGetInt(value, out var fieldType) && !SafeWordFieldTypes.Contains(fieldType))
        {
            throw new InvalidOperationException(
                $"Loại field Word {fieldType} bị chặn (có thể chạy macro hoặc lấy dữ liệu ngoài tài liệu). Dùng -1 kèm mã field dạng chữ, ví dụ \"PAGE\", \"DATE\", \"TOC\".");
        }

        if (value is not string text)
        {
            return value;
        }

        var isRead = ReadPathMethods.Contains(method);
        var isWrite = WritePathMethods.Contains(method);
        if ((isRead || isWrite) && !_pathArgumentSeen.GetValueOrDefault(site))
        {
            _pathArgumentSeen[site] = true;

            // Pictures are inserted from anywhere on the machine (agent-generated, downloaded, sandbox, any folder).
            if (PictureMethods.Contains(method) && PathPolicy.LocalImagePath(text) is { } picture)
            {
                return (T)(object)picture;
            }

            var resolved = PathPolicy.Resolve(text, LinkedPath, isWrite);
            if (isWrite && File.Exists(resolved))
            {
                // Office overwrites without asking: keep the previous version in the linked folder's trash.
                FileTrash.Preserve(resolved, LinkedPath);
            }

            return (T)(object)resolved;
        }

        // Text inserted as text (InsertAfter, a comment...) may contain a link: Office never opens it by itself.
        // InsertXML is skipped: every OOXML package names its namespaces "http://schemas...", and real external
        // links in it (TargetMode="External") are already caught by the XML check of ActiveContentPolicy.
        if (context is not (ActiveContentContext.PlainText or ActiveContentContext.Xml) && PathPolicy.IsRemoteOrUrl(text) && !IsHyperlinkTarget(receiver, method))
        {
            throw new InvalidOperationException(
                $"Không được truyền đường dẫn mạng/URL vào '{call}' (Office sẽ tự kết nối ra ngoài). Muốn chèn liên kết hãy dùng Hyperlinks.Add.");
        }

        return value;
    }

    // Tolerant conversions of COM values, injected by ScriptRuntimeGuardRewriter in place of C# casts / implicit
    // conversions of dynamic values ((int)font.Bold, (string)cell.Value2, if (shape.HasTable)...). See ComValue.
    public int ComInt(object? value) => ComValue.ToInt(value);
    public long ComLong(object? value) => ComValue.ToLong(value);
    public bool ComBool(object? value) => ComValue.ToBool(value);
    public double ComDouble(object? value) => ComValue.ToDouble(value);
    public float ComFloat(object? value) => ComValue.ToFloat(value);
    public decimal ComDecimal(object? value) => ComValue.ToDecimal(value);
    public string? ComStr(object? value) => ComValue.ToStr(value);
    public bool ComEq(object? left, object? right) => ComValue.AreEqual(left, right);

    private static bool IsHyperlinkTarget(string receiver, string method) =>
        receiver == "Hyperlinks" && method == "Add";

    private static bool TryGetInt(object value, out int result)
    {
        switch (value)
        {
            case int i: result = i; return true;
            case short s: result = s; return true;
            case long l when l is >= int.MinValue and <= int.MaxValue: result = (int)l; return true;
            case double d when d == Math.Floor(d) && d is >= int.MinValue and <= int.MaxValue: result = (int)d; return true;
            default: result = 0; return false;
        }
    }
}
