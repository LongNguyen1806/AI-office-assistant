using System.Diagnostics;

namespace OfficeAiChat.Adapters.Sandbox;

/// <summary>
/// Finds the Python the sandbox runs: a runtime shipped next to the add-in (python\python.exe) first, then the
/// user's default Python reported by the py launcher, then python.exe on PATH (never the Microsoft Store stub).
/// </summary>
public static class PythonRuntime
{
    private static readonly Lazy<string?> Cached = new(Locate);

    private static readonly Lazy<IReadOnlyCollection<string>?> CachedImports = new(() => ReadManifestImports(BundledDirectory()));

    public static string? FindPython() => Cached.Value;

    /// <summary>
    /// Import names of the bundled runtime, from officeai-packages.json (written by installer\fetch-python.ps1).
    /// Null without a bundled runtime: the user's own Python is then used and its libraries are unknown.
    /// Reads one small file and never starts a process.
    /// </summary>
    public static IReadOnlyCollection<string>? BundledImports() => CachedImports.Value;

    internal static IReadOnlyCollection<string>? ReadManifestImports(string pythonDirectory)
    {
        try
        {
            var manifest = Path.Combine(pythonDirectory, "officeai-packages.json");
            if (!File.Exists(manifest) || !File.Exists(Path.Combine(pythonDirectory, "python.exe")))
            {
                return null;
            }

            using var json = System.Text.Json.JsonDocument.Parse(File.ReadAllText(manifest));
            return json.RootElement.GetProperty("imports").EnumerateArray()
                .Select(e => e.GetString())
                .Where(s => !string.IsNullOrEmpty(s))
                .Select(s => s!)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
        }
        catch
        {
            return null;
        }
    }

    // Next to the add-in's own DLL: inside Office, AppContext.BaseDirectory may be Office's folder.
    private static string BundledDirectory() =>
        Path.Combine(Path.GetDirectoryName(typeof(PythonRuntime).Assembly.Location) ?? AppContext.BaseDirectory, "python");

    private static string? Locate()
    {
        var bundled = Path.Combine(BundledDirectory(), "python.exe");
        if (File.Exists(bundled))
        {
            return bundled;
        }

        var fromLauncher = RunAndRead("py", "-0p")?
            .Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(line => (IsDefault: line.Contains('*'), Path: line[(line.IndexOf(' ') is var i and >= 0 ? i : 0)..].Replace("*", string.Empty).Trim()))
            .Where(x => x.Path.EndsWith("python.exe", StringComparison.OrdinalIgnoreCase) && File.Exists(x.Path))
            .OrderByDescending(x => x.IsDefault)
            .Select(x => x.Path)
            .FirstOrDefault();
        if (fromLauncher is not null)
        {
            return fromLauncher;
        }

        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? string.Empty).Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            var candidate = Path.Combine(dir.Trim(), "python.exe");
            if (File.Exists(candidate) && !candidate.Contains("WindowsApps", StringComparison.OrdinalIgnoreCase))
            {
                return candidate;
            }
        }

        return null;
    }

    private static string? RunAndRead(string file, string args)
    {
        try
        {
            using var p = Process.Start(new ProcessStartInfo(file, args)
            {
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            });
            if (p is null) return null;
            var output = p.StandardOutput.ReadToEnd();
            return p.WaitForExit(5000) ? output : null;
        }
        catch
        {
            return null;
        }
    }
}
