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

        if (Want("excel"))
        {
            Console.WriteLine("\n--- Excel ---");
            ExcelScenarios.Run(host, ui, runner);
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
