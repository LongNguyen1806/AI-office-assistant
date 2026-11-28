using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32.SafeHandles;
using OfficeAiChat.Core.Sandbox;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Sandbox;

/// <summary>
/// <see cref="ISandboxRunner"/> on a Windows AppContainer. The child process gets a lowbox token: it can read
/// system folders, the Python runtime and the linked folder (read-only ACE for the container SID), write only the
/// per-turn work folder, cannot reach loopback (so not the add-in's MCP server), and has network only with the
/// internetClient capability. A Job Object caps memory and kills the whole tree on timeout or when done.
/// </summary>
public sealed class AppContainerSandbox : ISandboxRunner
{
    public const string ContainerName = "OfficeAiChat.Sandbox";
    private const string InternetClientCapabilitySid = "S-1-15-3-1";
    private const long MemoryLimitBytes = 1536L * 1024 * 1024;
    private const int MaxOutputChars = 12000;

    private readonly Func<string?> _pythonProvider;
    private readonly object _grantLock = new();
    private readonly HashSet<string> _granted = new(StringComparer.OrdinalIgnoreCase);
    private SecurityIdentifier? _containerSid;

    public AppContainerSandbox(Func<string?>? pythonProvider = null)
    {
        _pythonProvider = pythonProvider ?? PythonRuntime.FindPython;
        _defaultRuntime = pythonProvider is null;
    }

    private readonly bool _defaultRuntime;

    /// <summary>Libraries of the bundled runtime (null for a custom provider or the user's own Python).</summary>
    public IReadOnlyCollection<string>? PythonImports => _defaultRuntime ? PythonRuntime.BundledImports() : null;

    public bool IsAvailable(SandboxKind kind, out string? reason)
    {
        if (!OperatingSystem.IsWindowsVersionAtLeast(10))
        {
            reason = "Sandbox cần Windows 10 trở lên.";
            return false;
        }

        if (kind == SandboxKind.Python && _pythonProvider() is null)
        {
            reason = "Không tìm thấy Python trên máy (cài Python 3 hoặc dùng bản cài add-in có kèm Python).";
            return false;
        }

        reason = null;
        return true;
    }

    public Task<SandboxRunResult> RunAsync(SandboxRunRequest request, CancellationToken cancellationToken) =>
        Task.Run(() => Run(request, cancellationToken), cancellationToken);

    private SandboxRunResult Run(SandboxRunRequest request, CancellationToken ct)
    {
        if (!IsAvailable(request.Kind, out var reason))
        {
            return new SandboxRunResult(-1, string.Empty, string.Empty, false, [], reason);
        }

        var sid = ContainerSid();
        var work = Path.GetFullPath(request.WorkDirectory);
        var outDir = Path.Combine(work, "out");
        var jobDir = Path.Combine(work, "job");
        var tmpDir = Path.Combine(jobDir, "tmp");
        Directory.CreateDirectory(outDir);
        Directory.CreateDirectory(tmpDir);
        Grant(work, sid, FileSystemRights.Modify | FileSystemRights.Synchronize, isDirectory: true, cache: true);

        // Every linked folder/file becomes readable (never writable) inside the sandbox.
        string? linkedWarning = null;
        var granted = new List<LinkedItem>();
        foreach (var item in LinkedPaths.Existing(request.LinkedPath))
        {
            try
            {
                Grant(item.FullPath, sid, FileSystemRights.ReadAndExecute | FileSystemRights.Synchronize, !item.IsFile, cache: true);
                granted.Add(item);
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or InvalidOperationException)
            {
                linkedWarning = $"Không cấp được quyền đọc '{item.FullPath}' cho sandbox ({ex.Message}).";
            }
        }

        var linkedDir = granted.FirstOrDefault(i => !i.IsFile)?.FullPath ?? granted.FirstOrDefault()?.Root;

        string application;
        string commandLine;
        string? pathDir;
        if (request.Kind == SandboxKind.Python)
        {
            var python = _pythonProvider()!;
            var home = Path.GetDirectoryName(python)!;
            Grant(home, sid, FileSystemRights.ReadAndExecute | FileSystemRights.Synchronize, isDirectory: true, cache: true);
            var scriptPath = Path.Combine(jobDir, "job.py");
            File.WriteAllText(scriptPath, request.Code, new UTF8Encoding(false));
            application = python;
            commandLine = $"\"{python}\" -I -X utf8 \"{scriptPath}\"";
            pathDir = home;
        }
        else
        {
            application = Path.Combine(Environment.SystemDirectory, "cmd.exe");
            commandLine = $"\"{application}\" /d /s /c \"{request.Code}\"";
            pathDir = null;
        }

        var environment = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["SystemRoot"] = Environment.GetFolderPath(Environment.SpecialFolder.Windows),
            ["windir"] = Environment.GetFolderPath(Environment.SpecialFolder.Windows),
            ["ComSpec"] = Path.Combine(Environment.SystemDirectory, "cmd.exe"),
            ["PATHEXT"] = ".COM;.EXE;.BAT;.CMD",
            ["PATH"] = string.Join(';', new[] { pathDir, Environment.SystemDirectory, Environment.GetFolderPath(Environment.SpecialFolder.Windows) }.Where(p => p is not null)),
            ["TEMP"] = tmpDir,
            ["TMP"] = tmpDir,
            ["USERPROFILE"] = work,
            ["HOME"] = work,
            ["APPDATA"] = tmpDir,
            ["LOCALAPPDATA"] = tmpDir,
            ["PYTHONIOENCODING"] = "utf-8",
            ["PYTHONDONTWRITEBYTECODE"] = "1",
            ["OUTPUT_DIR"] = outDir,
            ["LINKED_DIR"] = linkedDir ?? string.Empty,
            ["LINKED_PATHS"] = string.Join(LinkedPaths.Separator, granted.Select(i => i.FullPath)),
            ["NUMBER_OF_PROCESSORS"] = Environment.ProcessorCount.ToString()
        };

        var before = SnapshotFiles(outDir);
        var (exitCode, stdout, stderr, timedOut) = Launch(application, commandLine, outDir, environment, sid,
            request.AllowNetwork, request.Timeout, ct);
        var created = SnapshotFiles(outDir)
            .Where(kv => !before.TryGetValue(kv.Key, out var t) || t != kv.Value)
            .Select(kv => Path.GetRelativePath(outDir, kv.Key))
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new SandboxRunResult(exitCode, Limit(stdout), Limit(stderr), timedOut, created, linkedWarning);
    }

    private static Dictionary<string, DateTime> SnapshotFiles(string dir) =>
        Directory.Exists(dir)
            ? Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories).Take(2000).ToDictionary(f => f, File.GetLastWriteTimeUtc, StringComparer.OrdinalIgnoreCase)
            : [];

    private static string Limit(string text) =>
        text.Length > MaxOutputChars ? text[..MaxOutputChars] + $"\n… (đã cắt, tổng {text.Length:N0} ký tự)" : text;

    private SecurityIdentifier ContainerSid()
    {
        if (_containerSid is not null)
        {
            return _containerSid;
        }

        var hr = Native.CreateAppContainerProfile(ContainerName, "Office AI sandbox", "Python/shell sandbox for the Office AI add-in", IntPtr.Zero, 0, out var sidPtr);
        if (hr == unchecked((int)0x800700B7)) // already exists
        {
            hr = Native.DeriveAppContainerSidFromAppContainerName(ContainerName, out sidPtr);
        }

        if (hr != 0)
        {
            throw new InvalidOperationException($"Không tạo được AppContainer (0x{hr:X8}).");
        }

        try
        {
            _containerSid = new SecurityIdentifier(sidPtr);
        }
        finally
        {
            Native.FreeSid(sidPtr);
        }

        return _containerSid;
    }

    private void Grant(string path, SecurityIdentifier sid, FileSystemRights rights, bool isDirectory, bool cache)
    {
        var key = $"{path}|{rights}";
        lock (_grantLock)
        {
            if (cache && _granted.Contains(key))
            {
                return;
            }

            if (isDirectory)
            {
                var dir = new DirectoryInfo(path);
                var acl = dir.GetAccessControl();
                if (!HasRule(acl.GetAccessRules(true, false, typeof(SecurityIdentifier)), sid, rights))
                {
                    acl.AddAccessRule(new FileSystemAccessRule(sid, rights,
                        InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
                    dir.SetAccessControl(acl);
                }
            }
            else
            {
                var file = new FileInfo(path);
                var acl = file.GetAccessControl();
                if (!HasRule(acl.GetAccessRules(true, false, typeof(SecurityIdentifier)), sid, rights))
                {
                    acl.AddAccessRule(new FileSystemAccessRule(sid, rights, AccessControlType.Allow));
                    file.SetAccessControl(acl);
                }
            }

            _granted.Add(key);
        }
    }

    private static bool HasRule(AuthorizationRuleCollection rules, SecurityIdentifier sid, FileSystemRights rights) =>
        rules.OfType<FileSystemAccessRule>().Any(r =>
            r.IdentityReference == sid && r.AccessControlType == AccessControlType.Allow && (r.FileSystemRights & rights) == rights);

    // ---------------------------------------------------------------- process launch

    private static (int ExitCode, string StdOut, string StdErr, bool TimedOut) Launch(
        string application,
        string commandLine,
        string workingDirectory,
        IDictionary<string, string> environment,
        SecurityIdentifier containerSid,
        bool allowNetwork,
        TimeSpan timeout,
        CancellationToken ct)
    {
        var sa = new Native.SECURITY_ATTRIBUTES { nLength = Marshal.SizeOf<Native.SECURITY_ATTRIBUTES>(), bInheritHandle = 1 };
        if (!Native.CreatePipe(out var outRead, out var outWrite, ref sa, 0) ||
            !Native.CreatePipe(out var errRead, out var errWrite, ref sa, 0) ||
            !Native.CreatePipe(out var inRead, out var inWrite, ref sa, 0))
        {
            throw new Win32Exception(Marshal.GetLastWin32Error(), "CreatePipe");
        }

        Native.SetHandleInformation(outRead, Native.HANDLE_FLAG_INHERIT, 0);
        Native.SetHandleInformation(errRead, Native.HANDLE_FLAG_INHERIT, 0);
        Native.SetHandleInformation(inWrite, Native.HANDLE_FLAG_INHERIT, 0);
        inWrite.Dispose(); // the child gets an empty stdin

        var sidBytes = new byte[containerSid.BinaryLength];
        containerSid.GetBinaryForm(sidBytes, 0);
        var sidPtr = Marshal.AllocHGlobal(sidBytes.Length);
        Marshal.Copy(sidBytes, 0, sidPtr, sidBytes.Length);

        IntPtr capSid = IntPtr.Zero, capArray = IntPtr.Zero, capsPtr = IntPtr.Zero, handleList = IntPtr.Zero, attrList = IntPtr.Zero, env = IntPtr.Zero;
        IntPtr job = IntPtr.Zero;
        var pi = default(Native.PROCESS_INFORMATION);
        try
        {
            var capCount = 0;
            if (allowNetwork)
            {
                if (!Native.ConvertStringSidToSid(InternetClientCapabilitySid, out capSid))
                {
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "ConvertStringSidToSid");
                }

                capArray = Marshal.AllocHGlobal(Marshal.SizeOf<Native.SID_AND_ATTRIBUTES>());
                Marshal.StructureToPtr(new Native.SID_AND_ATTRIBUTES { Sid = capSid, Attributes = Native.SE_GROUP_ENABLED }, capArray, false);
                capCount = 1;
            }

            var caps = new Native.SECURITY_CAPABILITIES { AppContainerSid = sidPtr, Capabilities = capArray, CapabilityCount = capCount };
            capsPtr = Marshal.AllocHGlobal(Marshal.SizeOf<Native.SECURITY_CAPABILITIES>());
            Marshal.StructureToPtr(caps, capsPtr, false);

            // Only the three pipe ends are inherited by the child.
            handleList = Marshal.AllocHGlobal(IntPtr.Size * 3);
            Marshal.WriteIntPtr(handleList, 0, inRead.DangerousGetHandle());
            Marshal.WriteIntPtr(handleList, IntPtr.Size, outWrite.DangerousGetHandle());
            Marshal.WriteIntPtr(handleList, IntPtr.Size * 2, errWrite.DangerousGetHandle());

            var size = IntPtr.Zero;
            Native.InitializeProcThreadAttributeList(IntPtr.Zero, 2, 0, ref size);
            attrList = Marshal.AllocHGlobal(size);
            if (!Native.InitializeProcThreadAttributeList(attrList, 2, 0, ref size) ||
                !Native.UpdateProcThreadAttribute(attrList, 0, (IntPtr)Native.PROC_THREAD_ATTRIBUTE_SECURITY_CAPABILITIES, capsPtr,
                    (IntPtr)Marshal.SizeOf<Native.SECURITY_CAPABILITIES>(), IntPtr.Zero, IntPtr.Zero) ||
                !Native.UpdateProcThreadAttribute(attrList, 0, (IntPtr)Native.PROC_THREAD_ATTRIBUTE_HANDLE_LIST, handleList,
                    (IntPtr)(IntPtr.Size * 3), IntPtr.Zero, IntPtr.Zero))
            {
                throw new Win32Exception(Marshal.GetLastWin32Error(), "ProcThreadAttributeList");
            }

            var envBlock = new StringBuilder();
            foreach (var (k, v) in environment)
            {
                envBlock.Append(k).Append('=').Append(v).Append('\0');
            }

            envBlock.Append('\0');
            env = Marshal.StringToHGlobalUni(envBlock.ToString());

            var si = new Native.STARTUPINFOEX();
            si.StartupInfo.cb = Marshal.SizeOf<Native.STARTUPINFOEX>();
            si.StartupInfo.dwFlags = Native.STARTF_USESTDHANDLES;
            si.StartupInfo.hStdInput = inRead.DangerousGetHandle();
            si.StartupInfo.hStdOutput = outWrite.DangerousGetHandle();
            si.StartupInfo.hStdError = errWrite.DangerousGetHandle();
            si.lpAttributeList = attrList;

            var cmd = new StringBuilder(commandLine);
            if (!Native.CreateProcessW(application, cmd, IntPtr.Zero, IntPtr.Zero, true,
                    Native.EXTENDED_STARTUPINFO_PRESENT | Native.CREATE_NO_WINDOW | Native.CREATE_SUSPENDED | Native.CREATE_UNICODE_ENVIRONMENT,
                    env, workingDirectory, ref si, out pi))
            {
                throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateProcess (AppContainer)");
            }

            job = Native.CreateJobObjectW(IntPtr.Zero, null);
            var limits = new Native.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
            {
                BasicLimitInformation = new Native.JOBOBJECT_BASIC_LIMIT_INFORMATION
                {
                    LimitFlags = Native.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE | Native.JOB_OBJECT_LIMIT_JOB_MEMORY | Native.JOB_OBJECT_LIMIT_ACTIVE_PROCESS,
                    ActiveProcessLimit = 32
                },
                JobMemoryLimit = (UIntPtr)MemoryLimitBytes
            };
            if (job == IntPtr.Zero ||
                !Native.SetInformationJobObject(job, Native.JobObjectExtendedLimitInformation, ref limits, Marshal.SizeOf<Native.JOBOBJECT_EXTENDED_LIMIT_INFORMATION>()) ||
                !Native.AssignProcessToJobObject(job, pi.hProcess))
            {
                Native.TerminateProcess(pi.hProcess, 1);
                throw new Win32Exception(Marshal.GetLastWin32Error(), "Job Object");
            }

            // The child now owns its ends: close ours so reads end when it exits.
            outWrite.Dispose();
            errWrite.Dispose();
            inRead.Dispose();

            var stdoutTask = ReadAllAsync(outRead);
            var stderrTask = ReadAllAsync(errRead);
            Native.ResumeThread(pi.hThread);

            var deadline = DateTime.UtcNow + (timeout <= TimeSpan.Zero ? TimeSpan.FromSeconds(120) : timeout);
            var timedOut = false;
            while (Native.WaitForSingleObject(pi.hProcess, 200) == Native.WAIT_TIMEOUT)
            {
                if (ct.IsCancellationRequested || DateTime.UtcNow > deadline)
                {
                    timedOut = !ct.IsCancellationRequested;
                    Native.TerminateJobObject(job, 1);
                    Native.WaitForSingleObject(pi.hProcess, 5000);
                    break;
                }
            }

            Native.GetExitCodeProcess(pi.hProcess, out var exit);
            Native.TerminateJobObject(job, 0); // children left behind (background processes) do not outlive the run

            // Every writer is gone now, so both reads finish as soon as they drain what is buffered. Wait for that
            // (bounded only as a safety net): a short wait here returned an EMPTY output when the machine was busy.
            Task.WaitAll([stdoutTask, stderrTask], TimeSpan.FromSeconds(60));
            return ((int)exit, stdoutTask.IsCompletedSuccessfully ? stdoutTask.Result : string.Empty,
                stderrTask.IsCompletedSuccessfully ? stderrTask.Result : string.Empty, timedOut);
        }
        finally
        {
            outWrite.Dispose();
            errWrite.Dispose();
            inRead.Dispose();
            if (pi.hThread != IntPtr.Zero) Native.CloseHandle(pi.hThread);
            if (pi.hProcess != IntPtr.Zero) Native.CloseHandle(pi.hProcess);
            if (job != IntPtr.Zero) Native.CloseHandle(job);
            if (attrList != IntPtr.Zero)
            {
                Native.DeleteProcThreadAttributeList(attrList);
                Marshal.FreeHGlobal(attrList);
            }

            if (handleList != IntPtr.Zero) Marshal.FreeHGlobal(handleList);
            if (capsPtr != IntPtr.Zero) Marshal.FreeHGlobal(capsPtr);
            if (capArray != IntPtr.Zero) Marshal.FreeHGlobal(capArray);
            if (capSid != IntPtr.Zero) Native.LocalFree(capSid);
            if (env != IntPtr.Zero) Marshal.FreeHGlobal(env);
            Marshal.FreeHGlobal(sidPtr);
        }
    }

    /// <summary>
    /// Drains a pipe on its own thread (synchronous reads; the child is still suspended when this starts). Not a
    /// pool thread: when the pool is busy a queued reader could start late, and a child writing more than the pipe
    /// buffer would block until it does.
    /// </summary>
    private static Task<string> ReadAllAsync(SafeFileHandle handle) => Task.Factory.StartNew(() =>
    {
        using var stream = new FileStream(handle, FileAccess.Read, 4096, isAsync: false);
        using var reader = new StreamReader(stream, new UTF8Encoding(false));
        var sb = new StringBuilder();
        var buffer = new char[4096];
        int read;
        while ((read = reader.Read(buffer, 0, buffer.Length)) > 0)
        {
            if (sb.Length < MaxOutputChars * 4)
            {
                sb.Append(buffer, 0, read);
            }
        }

        return sb.ToString();
    }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

    private static class Native
    {
        public const int HANDLE_FLAG_INHERIT = 1;
        public const int STARTF_USESTDHANDLES = 0x100;
        public const int EXTENDED_STARTUPINFO_PRESENT = 0x00080000;
        public const int CREATE_NO_WINDOW = 0x08000000;
        public const int CREATE_SUSPENDED = 0x00000004;
        public const int CREATE_UNICODE_ENVIRONMENT = 0x00000400;
        public const int PROC_THREAD_ATTRIBUTE_HANDLE_LIST = 0x00020002;
        public const int PROC_THREAD_ATTRIBUTE_SECURITY_CAPABILITIES = 0x00020009;
        public const int SE_GROUP_ENABLED = 0x00000004;
        public const int JobObjectExtendedLimitInformation = 9;
        public const int JOB_OBJECT_LIMIT_ACTIVE_PROCESS = 0x00000008;
        public const int JOB_OBJECT_LIMIT_JOB_MEMORY = 0x00000200;
        public const int JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x00002000;
        public const uint WAIT_TIMEOUT = 0x102;

        [StructLayout(LayoutKind.Sequential)]
        public struct SECURITY_ATTRIBUTES
        {
            public int nLength;
            public IntPtr lpSecurityDescriptor;
            public int bInheritHandle;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct STARTUPINFO
        {
            public int cb;
            public IntPtr lpReserved;
            public IntPtr lpDesktop;
            public IntPtr lpTitle;
            public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
            public short wShowWindow, cbReserved2;
            public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct STARTUPINFOEX
        {
            public STARTUPINFO StartupInfo;
            public IntPtr lpAttributeList;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct PROCESS_INFORMATION
        {
            public IntPtr hProcess, hThread;
            public int dwProcessId, dwThreadId;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SID_AND_ATTRIBUTES
        {
            public IntPtr Sid;
            public int Attributes;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SECURITY_CAPABILITIES
        {
            public IntPtr AppContainerSid;
            public IntPtr Capabilities;
            public int CapabilityCount;
            public int Reserved;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct JOBOBJECT_BASIC_LIMIT_INFORMATION
        {
            public long PerProcessUserTimeLimit, PerJobUserTimeLimit;
            public int LimitFlags;
            public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize;
            public int ActiveProcessLimit;
            public UIntPtr Affinity;
            public int PriorityClass, SchedulingClass;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct IO_COUNTERS
        {
            public ulong ReadOperationCount, WriteOperationCount, OtherOperationCount, ReadTransferCount, WriteTransferCount, OtherTransferCount;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        {
            public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
            public IO_COUNTERS IoInfo;
            public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed;
        }

        [DllImport("userenv.dll", CharSet = CharSet.Unicode)]
        public static extern int CreateAppContainerProfile(string name, string displayName, string description, IntPtr capabilities, int capabilityCount, out IntPtr sid);

        [DllImport("userenv.dll", CharSet = CharSet.Unicode)]
        public static extern int DeriveAppContainerSidFromAppContainerName(string name, out IntPtr sid);

        [DllImport("advapi32.dll")]
        public static extern IntPtr FreeSid(IntPtr sid);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool ConvertStringSidToSid(string stringSid, out IntPtr sid);

        [DllImport("kernel32.dll")]
        public static extern IntPtr LocalFree(IntPtr mem);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool CreatePipe(out SafeFileHandle read, out SafeFileHandle write, ref SECURITY_ATTRIBUTES sa, int size);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool SetHandleInformation(SafeHandle handle, int mask, int flags);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool InitializeProcThreadAttributeList(IntPtr list, int count, int flags, ref IntPtr size);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool UpdateProcThreadAttribute(IntPtr list, int flags, IntPtr attribute, IntPtr value, IntPtr size, IntPtr previous, IntPtr returnSize);

        [DllImport("kernel32.dll")]
        public static extern void DeleteProcThreadAttributeList(IntPtr list);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool CreateProcessW(string application, StringBuilder commandLine, IntPtr processAttributes, IntPtr threadAttributes,
            bool inheritHandles, int creationFlags, IntPtr environment, string currentDirectory, ref STARTUPINFOEX startupInfo, out PROCESS_INFORMATION processInformation);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr CreateJobObjectW(IntPtr attributes, string? name);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool SetInformationJobObject(IntPtr job, int infoClass, ref JOBOBJECT_EXTENDED_LIMIT_INFORMATION info, int length);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool TerminateJobObject(IntPtr job, uint exitCode);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool TerminateProcess(IntPtr process, uint exitCode);

        [DllImport("kernel32.dll")]
        public static extern int ResumeThread(IntPtr thread);

        [DllImport("kernel32.dll")]
        public static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);

        [DllImport("kernel32.dll")]
        public static extern bool GetExitCodeProcess(IntPtr process, out uint exitCode);

        [DllImport("kernel32.dll")]
        public static extern bool CloseHandle(IntPtr handle);
    }
}
