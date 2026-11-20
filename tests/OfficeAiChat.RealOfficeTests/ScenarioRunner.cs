using System.Diagnostics;

namespace OfficeAiChat.RealOfficeTests;

internal sealed class ScenarioFailedException(string message) : Exception(message);

/// <summary>Runs named scenarios, prints PASS/FAIL with details and keeps a summary.</summary>
internal sealed class ScenarioRunner
{
    private readonly List<(string Name, bool Passed, string Detail, TimeSpan Elapsed)> _results = [];

    public int Failed => _results.Count(r => !r.Passed);

    public void Run(string name, Action scenario)
    {
        var sw = Stopwatch.StartNew();
        try
        {
            scenario();
            sw.Stop();
            _results.Add((name, true, string.Empty, sw.Elapsed));
            Console.WriteLine($"  PASS  {name}  ({sw.Elapsed.TotalSeconds:0.0}s)");
        }
        catch (Exception ex)
        {
            sw.Stop();
            var root = ex is System.Reflection.TargetInvocationException { InnerException: { } inner } ? inner : ex;
            var detail = root is ScenarioFailedException ? root.Message : $"{root.GetType().Name}: {root.Message}";
            _results.Add((name, false, detail, sw.Elapsed));
            Console.WriteLine($"  FAIL  {name}  ({sw.Elapsed.TotalSeconds:0.0}s)\n        -> {detail}");
        }
    }

    public void Skip(string name, string reason)
    {
        Console.WriteLine($"  SKIP  {name}  ({reason})");
    }

    public void PrintSummary()
    {
        Console.WriteLine();
        Console.WriteLine($"=== {_results.Count - Failed}/{_results.Count} passed, {Failed} failed ===");
        foreach (var r in _results.Where(r => !r.Passed))
        {
            Console.WriteLine($"  FAIL  {r.Name}: {r.Detail}");
        }
    }

    public static void Check(bool condition, string message)
    {
        if (!condition)
        {
            throw new ScenarioFailedException(message);
        }
    }

    /// <summary>Waits for a Task returned by the add-in (created in the isolated context) and returns its result.</summary>
    public static dynamic Await(object task)
    {
        var t = (Task)task;

        // Keep pumping messages like Office does: the adapters marshal COM calls back onto this STA thread
        // (Control.Invoke), so blocking it without a message loop would deadlock any async chat turn.
        while (!t.IsCompleted)
        {
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(10);
        }

        t.GetAwaiter().GetResult();
        var resultProperty = t.GetType().GetProperty("Result");
        return resultProperty is null || resultProperty.PropertyType.Name == "VoidTaskResult" ? null! : resultProperty.GetValue(t)!;
    }

    /// <summary>Asserts a ScriptExecutionResult succeeded and returns its output.</summary>
    public static string Ok(dynamic result, string what)
    {
        if (!(bool)result.Success)
        {
            throw new ScenarioFailedException($"{what} failed: {(string?)result.ErrorMessage}");
        }

        return (string?)result.Output ?? string.Empty;
    }

    /// <summary>Asserts a ScriptExecutionResult failed and returns its error message.</summary>
    public static string Rejected(dynamic result, string what)
    {
        if ((bool)result.Success)
        {
            throw new ScenarioFailedException($"{what} should have been rejected but succeeded (output: {(string?)result.Output}).");
        }

        return (string?)result.ErrorMessage ?? string.Empty;
    }
}
