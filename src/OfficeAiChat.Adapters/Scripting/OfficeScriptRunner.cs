using System.Diagnostics.CodeAnalysis;
using System.Dynamic;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp.Scripting;
using Microsoft.CodeAnalysis.Scripting;
using Microsoft.CodeAnalysis.Scripting.Hosting;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Validates, compiles, caches, and executes restricted Roslyn C# scripts against Office COM globals.
/// </summary>
public static class OfficeScriptRunner
{
    public const int DefaultQueryMaxOutputLength = 24000;
    internal const int MaxCachedScripts = 128;

    private static readonly IReadOnlyList<Assembly> RestrictedReferences = BuildRestrictedReferences();
    private static readonly ScriptOptions RestrictedOptions = BuildRestrictedOptions(RestrictedReferences);
    private static readonly InteractiveAssemblyLoader SharedAssemblyLoader = BuildAssemblyLoader(RestrictedReferences);

    private static readonly object CompileLock = new();
    private static readonly ScriptLruCache DefaultCache = new(MaxCachedScripts);

    private static int _warmUpStarted;
    private static Task? _warmUpTask;

    /// <summary>Time budget for an &lt;office_script&gt; running on the Office UI thread.</summary>
    public static readonly TimeSpan ScriptTimeBudget = TimeSpan.FromSeconds(60);

    /// <summary>Time budget for a read-only &lt;office_query&gt;.</summary>
    public static readonly TimeSpan QueryTimeBudget = TimeSpan.FromSeconds(30);

    internal static Task? WarmUpTaskForTests => _warmUpTask;

    internal static ScriptLruCache CreateIsolatedCacheForTests(int maxEntries) => new(maxEntries);

    /// <summary>
    /// Pre-warms Roslyn compilation pipeline once on a background thread when the task pane opens
    /// so the user's first script/query avoids cold-start latency.
    /// </summary>
    public static void StartBackgroundWarmUp()
    {
        if (Interlocked.Exchange(ref _warmUpStarted, 1) != 0)
        {
            return;
        }

        _warmUpTask = Task.Run(() =>
        {
            try
            {
                ValidateAndCompileCore("var _w = 1 + 1;", readOnlyQuery: true, cache: null);
            }
            catch
            {
                // Best-effort warm-up only; real errors surface normally on actual script execution.
            }
        });
    }

    internal static (Script<object>? CompiledScript, string? ErrorMessage) ValidateAndCompile(string code, bool readOnlyQuery = false) =>
        ValidateAndCompileCore(code, readOnlyQuery, DefaultCache);

    internal static (Script<object>? CompiledScript, string? ErrorMessage) ValidateAndCompileWithCacheForTests(
        string code,
        bool readOnlyQuery,
        ScriptLruCache cache) =>
        ValidateAndCompileCore(code, readOnlyQuery, cache);

    private static (Script<object>? CompiledScript, string? ErrorMessage) ValidateAndCompileCore(
        string code,
        bool readOnlyQuery,
        ScriptLruCache? cache)
    {
        var validation = OfficeScriptSecurityValidator.Validate(code);
        if (!validation.IsValid)
        {
            return (null, validation.ErrorMessage);
        }

        var normalized = NormalizeLineEndings(code);
        var cacheKey = (readOnlyQuery ? "Q:" : "W:") + ComputeSha256Hex(normalized);

        if (cache is not null && cache.TryGet(cacheKey, out var cachedScript))
        {
            return (cachedScript, null);
        }

        try
        {
            lock (CompileLock)
            {
                if (cache is not null && cache.TryGet(cacheKey, out var cachedAfterLock))
                {
                    return (cachedAfterLock, null);
                }

                // Inject loop/recursion guards so a runaway script cannot freeze Office.
                var guardedCode = ScriptGuardRewriter.Rewrite(code);
                var script = CSharpScript.Create<object>(
                    guardedCode,
                    RestrictedOptions,
                    typeof(OfficeScriptGlobals),
                    SharedAssemblyLoader);

                // Pass 1: run syntax/semantic diagnostics ONLY (without emitting IL) to validate types
                // and build the Compilation needed by ValidateReadOnlyQuery + ScriptRuntimeGuardRewriter.
                var compilation = script.GetCompilation();
                var errors = compilation.GetDiagnostics()
                    .Where(d => d.Severity == DiagnosticSeverity.Error)
                    .ToList();

                if (errors.Count > 0)
                {
                    // Wrong toolkit calls get the right signature back, read from the toolkit classes themselves.
                    var message = "Lỗi biên dịch C#:\n" + string.Join("\n", errors.Select(d => d.ToString()));
                    return (null, ScriptHints.ForCompileErrors(compilation, errors) is { } hints ? message + "\n" + hints : message);
                }

                var semantic = OfficeScriptSecurityValidator.ValidateSemantic(compilation);
                if (!semantic.IsValid)
                {
                    return (null, semantic.ErrorMessage);
                }

                if (readOnlyQuery)
                {
                    var readOnly = OfficeScriptSecurityValidator.ValidateReadOnlyQuery(compilation);
                    if (!readOnly.IsValid)
                    {
                        return (null, readOnly.ErrorMessage);
                    }
                }

                // Pass 2: insert runtime checks for dynamic COM arguments/assignments, then emit IL once.
                // The tolerant COM conversions ((int)font.Bold → __ai_guard.ComInt(...)) are a convenience: if they
                // ever make a valid script fail to compile, run it with the strict C# conversions instead.
                var runtimeGuardedCode = ScriptRuntimeGuardRewriter.Rewrite(compilation, coerceComValues: true);
                var guardedScript = CSharpScript.Create<object>(
                    runtimeGuardedCode,
                    RestrictedOptions,
                    typeof(OfficeScriptGlobals),
                    SharedAssemblyLoader);
                var guardErrors = guardedScript.Compile()
                    .Where(d => d.Severity == DiagnosticSeverity.Error)
                    .Select(d => d.ToString())
                    .ToList();
                if (guardErrors.Count > 0)
                {
                    runtimeGuardedCode = ScriptRuntimeGuardRewriter.Rewrite(compilation, coerceComValues: false);
                    guardedScript = CSharpScript.Create<object>(
                        runtimeGuardedCode,
                        RestrictedOptions,
                        typeof(OfficeScriptGlobals),
                        SharedAssemblyLoader);
                    guardErrors = guardedScript.Compile()
                        .Where(d => d.Severity == DiagnosticSeverity.Error)
                        .Select(d => d.ToString())
                        .ToList();
                }
                if (guardErrors.Count > 0)
                {
                    return (null, "Lỗi biên dịch C# (sau khi chèn kiểm tra an toàn):\n" + string.Join("\n", guardErrors));
                }

                cache?.Store(cacheKey, guardedScript);
                return (guardedScript, null);
            }
        }
        catch (Exception ex)
        {
            return (null, $"Lỗi biên dịch script: {ex.Message}");
        }
    }

    internal sealed class ScriptLruCache
    {
        private readonly int _capacity;
        private readonly object _lock = new();
        private readonly Dictionary<string, LinkedListNode<(string Key, Script<object> Script)>> _map = new(StringComparer.Ordinal);
        private readonly LinkedList<(string Key, Script<object> Script)> _lru = new();

        public ScriptLruCache(int capacity) => _capacity = Math.Max(1, capacity);

        public int Count
        {
            get
            {
                lock (_lock)
                {
                    return _map.Count;
                }
            }
        }

        public bool TryGet(string key, [NotNullWhen(true)] out Script<object>? script)
        {
            lock (_lock)
            {
                if (_map.TryGetValue(key, out var node))
                {
                    _lru.Remove(node);
                    _lru.AddFirst(node);
                    script = node.Value.Script;
                    return true;
                }
            }

            script = null;
            return false;
        }

        public void Store(string key, Script<object> script)
        {
            lock (_lock)
            {
                if (_map.TryGetValue(key, out var existing))
                {
                    _lru.Remove(existing);
                    existing.Value = (key, script);
                    _lru.AddFirst(existing);
                    return;
                }

                while (_map.Count >= _capacity && _lru.Last is { } oldest)
                {
                    _lru.RemoveLast();
                    _map.Remove(oldest.Value.Key);
                }

                var node = new LinkedListNode<(string Key, Script<object> Script)>((key, script));
                _lru.AddFirst(node);
                _map[key] = node;
            }
        }
    }

    private static string NormalizeLineEndings(string? text) =>
        (text ?? string.Empty).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');

    private static string ComputeSha256Hex(string text)
    {
        byte[] bytes = Encoding.UTF8.GetBytes(text);
        byte[] hash = SHA256.HashData(bytes);
        return Convert.ToHexString(hash).ToLowerInvariant();
    }

    private const int MsoAutomationSecurityForceDisable = 3;

    public static object? ExecuteCompiled(Script<object> script, OfficeScriptGlobals globals, TimeSpan? timeBudget = null)
    {
        var prevCtx = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(null);
        globals.__ai_guard.Start(timeBudget ?? ScriptTimeBudget);
        globals.__ai_guard.LinkedPath = globals.LinkedPathForGuard;
        globals.__ai_guard.KeepAlive = ScriptKeepAlive.Pulse; // Office stays "responding" during long scripts

        // Files a script opens (Workbooks.Open, Documents.Open, InsertFile...) must never run their macros.
        object? previousSecurity = null;
        try
        {
            dynamic app = globals.app;
            previousSecurity = (object?)app.AutomationSecurity;
            app.AutomationSecurity = MsoAutomationSecurityForceDisable;
        }
        catch
        {
            previousSecurity = null;
        }

        try
        {
            return script.RunAsync(globals).GetAwaiter().GetResult().ReturnValue;
        }
        finally
        {
            if (previousSecurity is not null)
            {
                try { ((dynamic)globals.app).AutomationSecurity = previousSecurity; } catch { }
            }

            SynchronizationContext.SetSynchronizationContext(prevCtx);
        }
    }

    /// <summary>File name the scripts are compiled under (shows up in run-time stack traces with the line).</summary>
    public const string ScriptFileName = "script.csx";

    /// <summary>
    /// Error text for a script that threw: the script line and its source, the exception, and a hint for the error
    /// kinds AI scripts keep hitting (COM type mismatches, members that do not exist, values out of range...).
    /// </summary>
    public static string DescribeFailure(Exception ex, string? code)
    {
        ArgumentNullException.ThrowIfNull(ex);
        var inner = ex.InnerException ?? ex;
        var message = $"{inner.GetType().Name}: {inner.Message}";

        var line = ScriptLine(ex) ?? ScriptLine(inner);
        if (line is > 0 && SourceLine(code, line.Value) is { } source)
        {
            message = $"Dòng {line}: `{source}` → {message}";
        }
        else if (line is > 0)
        {
            message = $"Dòng {line}: {message}";
        }

        var hint = HintFor(inner);
        return hint is null ? message : message + "\nGợi ý: " + hint;
    }

    private static int? ScriptLine(Exception ex)
    {
        try
        {
            var trace = new System.Diagnostics.StackTrace(ex, fNeedFileInfo: true);
            foreach (var frame in trace.GetFrames())
            {
                var file = frame.GetFileName();
                var line = frame.GetFileLineNumber();
                if (line > 0 && file is not null && file.EndsWith(ScriptFileName, StringComparison.OrdinalIgnoreCase))
                {
                    return line;
                }
            }
        }
        catch
        {
            // No debug information: fall back to the text of the trace.
        }

        var match = System.Text.RegularExpressions.Regex.Match(
            ex.StackTrace ?? string.Empty,
            System.Text.RegularExpressions.Regex.Escape(ScriptFileName) + @":\D*(\d+)");
        return match.Success && int.TryParse(match.Groups[1].Value, out var parsed) ? parsed : null;
    }

    private static string? SourceLine(string? code, int line)
    {
        if (string.IsNullOrEmpty(code))
        {
            return null;
        }

        var lines = NormalizeLineEndings(code).Split('\n');
        if (line < 1 || line > lines.Length)
        {
            return null;
        }

        var text = lines[line - 1].Trim();
        if (text.Length == 0)
        {
            return null;
        }

        return text.Length <= 160 ? text : text[..160] + "…";
    }

    private static string? HintFor(Exception ex)
    {
        var msg = ex.Message ?? string.Empty;
        var type = ex.GetType().Name;

        if (type == "RuntimeBinderException")
        {
            if (ScriptHints.ForRuntimeBinder(msg) is { } toolkitHint)
            {
                return toolkitHint;
            }

            if (msg.Contains("get_Style", StringComparison.Ordinal))
            {
                return "Không gọi get_Style(): dùng p.Style.NameLocal hoặc wd.InspectStyles().";
            }

            if (msg.Contains("convert type", StringComparison.OrdinalIgnoreCase))
            {
                return "Office trả về kiểu khác với kiểu đang ép (Word: Bold/Italic là số -1/0/9999999, Excel: Font.Bold là bool, " +
                       "PowerPoint: HasTable/Visible là số -1/0; Value2 có thể là số hoặc chuỗi). Đọc bằng ComInt(x), ComBool(x), " +
                       "ComDouble(x), ComStr(x) thay vì (int)/(bool)/(string).";
            }

            if (msg.Contains("System.__ComObject", StringComparison.Ordinal) && msg.Contains("does not contain a definition", StringComparison.Ordinal))
            {
                return "Đối tượng COM này không có thành viên đó: kiểm tra lại đối tượng đang dùng (vd OutlineLevel nằm ở Paragraph/ParagraphFormat, " +
                       "màu nền là Shading.BackgroundPatternColor) hoặc dùng hàm của toolkit (wd/xl/ppt).";
            }

            if (msg.StartsWith("'string' does not contain a definition", StringComparison.Ordinal))
            {
                return "Giá trị này là chuỗi (vd ReadLinkedFile trả về string, Range.Text là string): dùng .Length / .Split(...), không dùng .Count hay thuộc tính COM.";
            }

            if (msg.Contains("cannot be applied to operands", StringComparison.OrdinalIgnoreCase))
            {
                return "Hai vế khác kiểu (bool với số, chuỗi với số): đưa về cùng kiểu bằng ComInt(x) / ComDouble(x) / ComStr(x) trước khi so sánh hoặc tính.";
            }

            if (msg.Contains("best overloaded method match", StringComparison.OrdinalIgnoreCase) || msg.Contains("has some invalid arguments", StringComparison.OrdinalIgnoreCase))
            {
                return "Sai kiểu tham số khi gọi hàm toolkit: ép rõ giá trị COM bằng ComInt/ComDouble/ComStr trước khi truyền vào.";
            }

            return null;
        }

        var between = System.Text.RegularExpressions.Regex.Match(msg, @"must be between (-?\d+(?:\.\d+)?) and (-?\d+(?:\.\d+)?)");
        if (between.Success)
        {
            var hint = $"Một tham số nằm ngoài khoảng {between.Groups[1].Value}–{between.Groups[2].Value} mà Office cho phép.";
            if (between.Groups[1].Value == "0" && between.Groups[2].Value == "100")
            {
                hint += " Chiều rộng bảng Word theo phần trăm (PreferredWidthType = 2, wd.CreateStyledTable) tính bằng %: tổng các cột ≤ 100.";
            }

            return hint;
        }

        if (msg.Contains("out of range", StringComparison.OrdinalIgnoreCase) && msg.Contains("AddTable", StringComparison.Ordinal))
        {
            return "Bảng PowerPoint tối đa 75 dòng và 75 cột: chia dữ liệu ra nhiều slide.";
        }

        if (msg.Contains("invalid name for a sheet", StringComparison.OrdinalIgnoreCase) ||
            msg.Contains("name is already taken", StringComparison.OrdinalIgnoreCase) ||
            msg.Contains("Cannot rename a sheet", StringComparison.OrdinalIgnoreCase))
        {
            return "Tên sheet tối đa 31 ký tự, không chứa : \\ / ? * [ ] và không trùng sheet khác: dùng xl.SafeSheetName(tên).";
        }

        if (msg.Contains("vertically merged", StringComparison.OrdinalIgnoreCase) || msg.Contains("mixed cell widths", StringComparison.OrdinalIgnoreCase) ||
            msg.Contains("merged cell", StringComparison.OrdinalIgnoreCase))
        {
            return "Bảng có ô gộp: đọc bằng wd.ReadTable(tbl), hoặc tbl.Cell(r, c) trong try/catch, không dùng Rows[i].Cells / Columns[j].";
        }

        if (msg.Contains("requested member of the collection does not exist", StringComparison.OrdinalIgnoreCase) ||
            msg.Contains("Index out of range", StringComparison.OrdinalIgnoreCase) ||
            msg.Contains("Invalid index", StringComparison.OrdinalIgnoreCase))
        {
            return "Chỉ số ngoài phạm vi: tập hợp COM đếm từ 1 đến .Count; số phần tử có thể đã đổi sau khi xóa/chèn.";
        }

        if (ex is NullReferenceException)
        {
            return "Một giá trị COM là null (ô trống có Value2 = null, Range.Text có thể rỗng): kiểm tra null hoặc dùng ComStr/ComDouble.";
        }

        return null;
    }

    public static string FormatOutput(StringBuilder printLog, object? returnValue, int maxLength = 6000)
    {
        var sb = new StringBuilder();
        var logged = printLog.ToString().Trim();
        if (!string.IsNullOrEmpty(logged))
        {
            sb.Append(logged);
        }

        if (returnValue is not null)
        {
            var retText = Convert.ToString(returnValue)?.Trim();
            if (!string.IsNullOrEmpty(retText))
            {
                if (sb.Length > 0)
                {
                    sb.AppendLine();
                }

                sb.Append(retText);
            }
        }

        var combined = sb.ToString().Trim();
        if (combined.Length > maxLength)
        {
            return combined[..maxLength] + "\n... (đã cắt bớt do vượt giới hạn hiển thị)";
        }

        return combined;
    }

    private static IReadOnlyList<Assembly> BuildRestrictedReferences()
    {
        var refs = new List<Assembly>
        {
            typeof(object).Assembly,
            typeof(Enumerable).Assembly,
            typeof(Microsoft.CSharp.RuntimeBinder.Binder).Assembly,
            typeof(ExpandoObject).Assembly
        };

        // The globals type and every add-in assembly its public surface uses (e.g. OfficeAiChat.Core for
        // ScriptExecutionGuard) must be registered with the script loader. Inside Office the add-in lives in an
        // isolated AssemblyLoadContext; an unregistered dependency would be resolved to a second copy and the
        // compiled script then fails with MissingMethodException on members typed with it.
        refs.AddRange(AddInAssembliesUsedByScripts());

        foreach (var asmName in new[] { "System.Runtime", "System.Collections", "System.Dynamic.Runtime", "netstandard" })
        {
            try
            {
                refs.Add(Assembly.Load(asmName));
            }
            catch
            {
                // Ignore if not separately present on target runtime.
            }
        }

        return refs.Distinct().ToArray();
    }

    /// <summary>
    /// The assembly of the script globals plus all OfficeAiChat assemblies it references, taken from the
    /// globals' own load context so the script binds to exactly the instances the add-in is running.
    /// </summary>
    internal static IReadOnlyList<Assembly> AddInAssembliesUsedByScripts()
    {
        var globalsAssembly = typeof(OfficeScriptGlobals).Assembly;
        var context = System.Runtime.Loader.AssemblyLoadContext.GetLoadContext(globalsAssembly)
                      ?? System.Runtime.Loader.AssemblyLoadContext.Default;
        var result = new List<Assembly> { globalsAssembly, typeof(ScriptExecutionGuard).Assembly };
        foreach (var name in globalsAssembly.GetReferencedAssemblies())
        {
            if (name.Name?.StartsWith("OfficeAiChat.", StringComparison.Ordinal) == true)
            {
                result.Add(context.LoadFromAssemblyName(name));
            }
        }

        return result.Distinct().ToArray();
    }

    private static ScriptOptions BuildRestrictedOptions(IReadOnlyList<Assembly> references)
    {
        // Debug information gives run-time errors the script line ("script.csx:line 87") so the AI is told which
        // statement failed instead of rewriting the whole script.
        return ScriptOptions.Default
            .WithEmitDebugInformation(true)
            .WithFilePath(ScriptFileName)
            .WithFileEncoding(Encoding.UTF8)
            .WithReferences(references)
            .WithImports("System", "System.Linq", "System.Collections.Generic", "System.Text");
    }

    private static InteractiveAssemblyLoader BuildAssemblyLoader(IReadOnlyList<Assembly> references)
    {
        var loader = new InteractiveAssemblyLoader();
        foreach (var asm in references)
        {
            loader.RegisterDependency(asm);
        }

        return loader;
    }
}
