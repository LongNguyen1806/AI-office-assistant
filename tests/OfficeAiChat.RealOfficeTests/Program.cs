using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace OfficeAiChat.RealOfficeTests;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var addInDir = Path.GetFullPath(args.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal)) ?? DefaultAddInDir());
        var apps = args.Where(a => a.StartsWith("--app=", StringComparison.Ordinal))
            .Select(a => a[6..].ToLowerInvariant())
            .ToHashSet();
        bool Want(string app) => apps.Count == 0 || apps.Contains(app);

        Console.WriteLine($"Add-in: {addInDir}");
        var host = new AddInHost(addInDir);
        Console.WriteLine($"Isolated load context (like Office): {host.IsIsolated}");

        using var ui = new Control();
        _ = ui.Handle; // the adapters marshal COM calls onto this control's thread
        var runner = new ScenarioRunner();

        var makeCorpus = args.FirstOrDefault(a => a.StartsWith("--make-corpus", StringComparison.Ordinal));
        if (makeCorpus is not null)
        {
            var dir = makeCorpus.Contains('=') ? Path.GetFullPath(makeCorpus[(makeCorpus.IndexOf('=') + 1)..]) : CorpusBuilder.DefaultDirectory(addInDir);
            Console.WriteLine($"\n--- Building the performance corpus in {dir} ---");
            CorpusBuilder.Build(dir);
            return 0;
        }

        var perf = args.FirstOrDefault(a => a == "--perf" || a.StartsWith("--perf=", StringComparison.Ordinal));
        if (perf is not null)
        {
            var target = perf.Contains('=') ? Path.GetFullPath(perf[7..]) : CorpusBuilder.DefaultDirectory(addInDir);
            Console.WriteLine($"\n--- Word performance: {target} ---");
            PerfScenarios.Run(host, ui, runner, target, args);
            runner.PrintSummary();
            return runner.Failed == 0 ? 0 : 1;
        }

        // --speed: built-in helpers that used to work cell by cell — right result within a time budget.
        if (args.Contains("--speed"))
        {
            if (Want("excel")) { Console.WriteLine("\n--- Excel speed ---"); SpeedScenarios.RunExcel(host, ui, runner); }
            if (Want("word")) { Console.WriteLine("\n--- Word speed ---"); SpeedScenarios.RunWord(host, ui, runner); }
            if (Want("powerpoint")) { Console.WriteLine("\n--- PowerPoint speed ---"); SpeedScenarios.RunPowerPoint(host, ui, runner); }
            runner.PrintSummary();
            return runner.Failed == 0 ? 0 : 1;
        }

        // --toolkit: the full xl/wd/ppt helper suites (every public method, many cases each) instead of the app scenarios.
        if (args.Contains("--toolkit"))
        {
            if (Want("excel"))
            {
                Console.WriteLine("\n--- Excel toolkit (xl.*) ---");
                ToolkitExcelScenarios.Run(host, ui, runner);
            }

            if (Want("word"))
            {
                Console.WriteLine("\n--- Word toolkit (wd.*) ---");
                ToolkitWordScenarios.Run(host, ui, runner);
            }

            if (Want("powerpoint"))
            {
                Console.WriteLine("\n--- PowerPoint toolkit (ppt.*) ---");
                ToolkitPowerPointScenarios.Run(host, ui, runner);
            }

            runner.PrintSummary();
            return runner.Failed == 0 ? 0 : 1;
        }

        if (Want("excel"))
        {
            Console.WriteLine("\n--- Excel ---");
            ExcelScenarios.Run(host, ui, runner);
        }

        if (Want("original"))
        {
            Console.WriteLine("\n--- Excel: duyệt sửa dữ liệu gốc ---");
            OriginalDataScenarios.RunExcel(host, ui, runner);
        }

        if (Want("word"))
        {
            Console.WriteLine("\n--- Word ---");
            WordScenarios.Run(host, ui, runner);
        }

        if (Want("powerpoint"))
        {
            Console.WriteLine("\n--- PowerPoint ---");
            PowerPointScenarios.Run(host, ui, runner);
        }

        if (args.Contains("--e2e"))
        {
            Console.WriteLine("\n--- End-to-end with real agy + Excel ---");
            EndToEndScenarios.Run(host, ui, runner, args);
        }

        runner.PrintSummary();
        return runner.Failed == 0 ? 0 : 1;
    }

    private static string DefaultAddInDir()
    {
        var dir = AppContext.BaseDirectory;
        for (var i = 0; i < 8 && dir is not null; i++)
        {
            var candidate = Path.Combine(dir, "src", "OfficeAiChat.AddIn", "bin", "Release", "net10.0-windows");
            if (File.Exists(Path.Combine(candidate, "OfficeAiChat.AddIn.dll")))
            {
                return candidate;
            }

            dir = Path.GetDirectoryName(dir.TrimEnd(Path.DirectorySeparatorChar));
        }

        throw new DirectoryNotFoundException("Pass the add-in build folder as the first argument.");
    }

    /// <summary>Starts a NEW instance of an Office app (never attaches to the user's running one).</summary>
    public static dynamic? StartOffice(string progId, string processName, ScenarioRunner runner, string label)
    {
        // Word and PowerPoint hand out the already running instance; never touch the user's documents.
        if (processName != "EXCEL" && Process.GetProcessesByName(processName).Length > 0)
        {
            runner.Skip(label, $"{processName} is already running with the user's documents; close it to run these tests");
            return null;
        }

        var type = Type.GetTypeFromProgID(progId) ?? throw new InvalidOperationException($"{progId} not installed");
        return Activator.CreateInstance(type)!;
    }

    public static void Release(object? com)
    {
        if (com is not null && Marshal.IsComObject(com))
        {
            try { Marshal.FinalReleaseComObject(com); } catch { }
        }
    }
}
