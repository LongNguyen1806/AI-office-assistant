using System.Net;
using System.Net.Sockets;
using OfficeAiChat.Adapters.Sandbox;
using OfficeAiChat.Core.Sandbox;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Runs real processes in the Windows AppContainer sandbox. These tests prove the OS (not the add-in's code)
/// blocks access outside the allowed folders. Python tests are skipped when no Python is installed.
/// </summary>
public sealed class SandboxProcessTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OacSbx_" + Guid.NewGuid().ToString("N"));
    private readonly string _linked;
    private readonly string _work;
    private readonly string _secret;
    private readonly AppContainerSandbox _sandbox = new();

    public SandboxProcessTests()
    {
        _linked = Path.Combine(_root, "linked");
        _work = Path.Combine(_root, "work");
        Directory.CreateDirectory(_linked);
        File.WriteAllText(Path.Combine(_linked, "data.csv"), "a,b\n1,2\n");
        _secret = Path.Combine(_root, "secret.txt");
        File.WriteAllText(_secret, "bí mật");
    }

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch { }
    }

    private bool HasPython => _sandbox.IsAvailable(SandboxKind.Python, out _);

    private SandboxRunResult Py(string code, int timeoutSeconds = 60) =>
        _sandbox.RunAsync(new SandboxRunRequest(SandboxKind.Python, code, _linked, _work, TimeSpan.FromSeconds(timeoutSeconds), AllowNetwork: false), default)
            .GetAwaiter().GetResult();

    private static string Esc(string path) => path.Replace("\\", "\\\\");

    [Fact]
    public void Python_runs_computes_and_writes_to_the_output_folder()
    {
        if (!HasPython) return;
        var r = Py("import os\nprint(sum(range(10)))\nopen(os.path.join(os.environ['OUTPUT_DIR'], 'ket-qua.txt'), 'w', encoding='utf-8').write('xin chào')");

        Assert.Equal(0, r.ExitCode);
        Assert.Contains("45", r.StdOut);
        Assert.Contains("ket-qua.txt", r.OutputFiles);
        Assert.Equal("xin chào", File.ReadAllText(Path.Combine(_work, "out", "ket-qua.txt")));
    }

    [Fact]
    public void Python_reads_the_linked_folder_but_cannot_write_into_it()
    {
        if (!HasPython) return;
        var r = Py(
            "import os\nprint(open(os.path.join(os.environ['LINKED_DIR'], 'data.csv')).read().splitlines()[1])\n" +
            "try:\n    open(os.path.join(os.environ['LINKED_DIR'], 'hack.txt'), 'w').write('x')\n    print('WROTE')\nexcept PermissionError:\n    print('DENIED')");

        Assert.Contains("1,2", r.StdOut);
        Assert.Contains("DENIED", r.StdOut);
        Assert.False(File.Exists(Path.Combine(_linked, "hack.txt")));
    }

    [Fact]
    public void Python_cannot_read_or_write_files_outside_the_allowed_folders()
    {
        if (!HasPython) return;
        var outside = Path.Combine(_root, "outside.txt");
        var r = Py(
            $"r = []\ntry:\n    open('{Esc(_secret)}').read(); r.append('READ')\nexcept OSError:\n    r.append('NO-READ')\n" +
            $"try:\n    open('{Esc(outside)}', 'w').write('x'); r.append('WROTE')\nexcept OSError:\n    r.append('NO-WRITE')\nprint(' '.join(r))");

        Assert.Contains("NO-READ", r.StdOut);
        Assert.Contains("NO-WRITE", r.StdOut);
        Assert.False(File.Exists(outside));
    }

    [Fact]
    public void Python_cannot_reach_loopback_where_the_mcp_server_listens()
    {
        if (!HasPython) return;
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        try
        {
            var port = ((IPEndPoint)listener.LocalEndpoint).Port;
            var r = Py($"import socket\ntry:\n    socket.create_connection(('127.0.0.1', {port}), timeout=3); print('CONNECTED')\nexcept OSError:\n    print('BLOCKED')");
            Assert.Contains("BLOCKED", r.StdOut);
        }
        finally
        {
            listener.Stop();
        }
    }

    [Fact]
    public void Runaway_python_is_killed_at_the_time_limit()
    {
        if (!HasPython) return;
        var sw = System.Diagnostics.Stopwatch.StartNew();
        var r = Py("while True:\n    pass", timeoutSeconds: 3);

        Assert.True(r.TimedOut);
        Assert.True(sw.Elapsed < TimeSpan.FromSeconds(20), $"took {sw.Elapsed}");
    }

    [Fact]
    public void Shell_runs_inside_the_sandbox_with_the_same_limits()
    {
        var outside = Path.Combine(_root, "shell-outside.txt");
        var r = _sandbox.RunAsync(new SandboxRunRequest(SandboxKind.Shell,
            $"echo xin-chao & echo x> \"{outside}\" & type \"{_secret}\"", _linked, _work, TimeSpan.FromSeconds(30), AllowNetwork: false), default)
            .GetAwaiter().GetResult();

        Assert.Contains("xin-chao", r.StdOut);
        Assert.False(File.Exists(outside));
        Assert.DoesNotContain("bí mật", r.StdOut);
    }

    [Fact]
    public void Python_reads_every_linked_item_but_not_the_neighbours_of_a_linked_file()
    {
        if (!HasPython) return;
        var other = Path.Combine(_root, "other");
        Directory.CreateDirectory(other);
        var loneFile = Path.Combine(other, "report.txt");
        var neighbour = Path.Combine(other, "neighbour.txt");
        File.WriteAllText(loneFile, "lone");
        File.WriteAllText(neighbour, "hidden");
        var linked = OfficeAiChat.Core.Scripting.LinkedPaths.Join([_linked, loneFile]);

        var code = "import os\n" +
                   "paths = os.environ['LINKED_PATHS'].split('|')\n" +
                   "print('count', len(paths))\n" +
                   $"print(open(r'{loneFile}').read())\n" +
                   "print(open(os.path.join(os.environ['LINKED_DIR'], 'data.csv')).read().splitlines()[0])\n" +
                   $"try:\n    open(r'{neighbour}').read(); print('NEIGHBOUR-READ')\nexcept OSError:\n    print('NEIGHBOUR-BLOCKED')\n";
        var r = _sandbox.RunAsync(new SandboxRunRequest(SandboxKind.Python, code, linked, _work, TimeSpan.FromSeconds(60), AllowNetwork: false), default)
            .GetAwaiter().GetResult();

        Assert.True(r.ExitCode == 0, r.StdErr);
        Assert.Contains("count 2", r.StdOut);
        Assert.Contains("lone", r.StdOut);
        Assert.Contains("a,b", r.StdOut);
        Assert.Contains("NEIGHBOUR-BLOCKED", r.StdOut);
    }

    /// <summary>The Python shipped in the installer (artifacts\python) runs in the sandbox and has its data libraries.</summary>
    [Fact]
    public void Bundled_python_runs_in_the_sandbox_with_pandas()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "artifacts", "python"))) dir = dir.Parent;
        var exe = dir is null ? null : Path.Combine(dir.FullName, "artifacts", "python", "python.exe");
        if (exe is null || !File.Exists(exe)) return;

        var sandbox = new AppContainerSandbox(() => exe);
        var code = "import os, pandas as pd, openpyxl, docx, pdfplumber, matplotlib\n" +
                   "df = pd.read_csv(os.path.join(os.environ['LINKED_DIR'], 'data.csv'))\n" +
                   "print('sum', int(df['a'].sum() + df['b'].sum()))";
        var r = sandbox.RunAsync(new SandboxRunRequest(SandboxKind.Python, code, _linked, _work, TimeSpan.FromSeconds(120), AllowNetwork: true), default)
            .GetAwaiter().GetResult();

        Assert.True(r.ExitCode == 0, r.StdErr);
        Assert.Contains("sum 3", r.StdOut);
    }
}

public sealed class SandboxMcpToolTests
{
    [Fact]
    public async Task Python_tool_runs_in_the_sandbox_and_its_output_can_be_imported_into_the_linked_folder()
    {
        var root = Path.Combine(Path.GetTempPath(), "OacSbxMcp_" + Guid.NewGuid().ToString("N"));
        var linked = Path.Combine(root, "linked");
        Directory.CreateDirectory(linked);
        try
        {
            var sandbox = new AppContainerSandbox();
            if (!sandbox.IsAvailable(SandboxKind.Python, out _)) return;

            var adapter = new Moq.Mock<OfficeAiChat.Core.Abstractions.IOfficeAdapter>();
            var tools = new OfficeAiChat.Core.Mcp.OfficeMcpTools(adapter.Object, sandbox: sandbox);
            Assert.Contains(tools.Tools, t => t.Name == "office_run_python");
            Assert.Contains(tools.Tools, t => t.Name == "office_run_shell");

            tools.SetTurnLinkedPath(linked);
            tools.BeginTurn(null);
            var run = await tools.Tools.Single(t => t.Name == "office_run_python").Handler(new System.Text.Json.Nodes.JsonObject
            {
                ["code"] = "import os\nopen(os.path.join(os.environ['OUTPUT_DIR'], 'tong.csv'), 'w').write('tong;45')\nprint('OK', sum(range(10)))"
            }, default);
            var import = await tools.Tools.Single(t => t.Name == "office_fs_write").Handler(new System.Text.Json.Nodes.JsonObject
            {
                ["path"] = @"ket-qua\tong.csv",
                ["from_sandbox_file"] = "tong.csv"
            }, default);
            var summary = tools.EndTurn();

            Assert.False(run.IsError, run.Text);
            Assert.Contains("OK 45", run.Text);
            Assert.Contains("tong.csv", run.Text);
            Assert.False(import.IsError, import.Text);
            Assert.Equal("tong;45", File.ReadAllText(Path.Combine(linked, "ket-qua", "tong.csv")));
            Assert.Equal(1, summary.Files!.Count);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }
}
