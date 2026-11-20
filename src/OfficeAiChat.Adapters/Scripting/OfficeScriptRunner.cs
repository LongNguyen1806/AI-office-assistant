using System.Dynamic;
using System.Reflection;
using System.Text;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp.Scripting;
using Microsoft.CodeAnalysis.Scripting;
using Microsoft.CodeAnalysis.Scripting.Hosting;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Validates, compiles, and executes restricted Roslyn C# scripts against Office COM globals.
/// </summary>
internal static class OfficeScriptRunner
{
    public const int DefaultQueryMaxOutputLength = 24000;

    private static readonly IReadOnlyList<Assembly> RestrictedReferences = BuildRestrictedReferences();
    private static readonly ScriptOptions RestrictedOptions = BuildRestrictedOptions(RestrictedReferences);
    private static readonly InteractiveAssemblyLoader SharedAssemblyLoader = BuildAssemblyLoader(RestrictedReferences);

    /// <summary>Time budget for an &lt;office_script&gt; running on the Office UI thread.</summary>
    public static readonly TimeSpan ScriptTimeBudget = TimeSpan.FromSeconds(60);

    /// <summary>Time budget for a read-only &lt;office_query&gt;.</summary>
    public static readonly TimeSpan QueryTimeBudget = TimeSpan.FromSeconds(30);

    public static (Script<object>? CompiledScript, string? ErrorMessage) ValidateAndCompile(string code, bool readOnlyQuery = false)
    {
        var validation = OfficeScriptSecurityValidator.Validate(code);
        if (!validation.IsValid)
        {
            return (null, validation.ErrorMessage);
        }

        try
        {
            // Inject loop/recursion guards so a runaway script cannot freeze Office.
            var guardedCode = ScriptGuardRewriter.Rewrite(code);
            var script = CSharpScript.Create<object>(
                guardedCode,
                RestrictedOptions,
                typeof(OfficeScriptGlobals),
                SharedAssemblyLoader);

            var diagnostics = script.Compile();
            var errors = diagnostics
                .Where(d => d.Severity == DiagnosticSeverity.Error)
                .Select(d => d.ToString())
                .ToList();

            if (errors.Count > 0)
            {
                return (null, "Lỗi biên dịch C#:\n" + string.Join("\n", errors));
            }

            if (readOnlyQuery)
            {
                var readOnly = OfficeScriptSecurityValidator.ValidateReadOnlyQuery(script.GetCompilation());
                if (!readOnly.IsValid)
                {
                    return (null, readOnly.ErrorMessage);
                }
            }

            // Semantic pass: check every value written to / passed into COM at run time (catches formulas
            // assembled by string concatenation) and guard expression-bodied lambdas against runaway recursion.
            var runtimeGuardedCode = ScriptRuntimeGuardRewriter.Rewrite(script.GetCompilation());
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
                return (null, "Lỗi biên dịch C# (sau khi chèn kiểm tra an toàn):\n" + string.Join("\n", guardErrors));
            }

            return (guardedScript, null);
        }
        catch (Exception ex)
        {
            return (null, $"Lỗi biên dịch script: {ex.Message}");
        }
    }

    public static object? ExecuteCompiled(Script<object> script, OfficeScriptGlobals globals, TimeSpan? timeBudget = null)
    {
        var prevCtx = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(null);
        globals.__ai_guard.Start(timeBudget ?? ScriptTimeBudget);
        try
        {
            return script.RunAsync(globals).GetAwaiter().GetResult().ReturnValue;
        }
        finally
        {
            SynchronizationContext.SetSynchronizationContext(prevCtx);
        }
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
        return ScriptOptions.Default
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
