using System.Runtime.InteropServices;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// AI scripts run on Office's UI thread (COM objects live there), so Word/Excel/PowerPoint process no window
/// messages until the script returns. After 5 s without the thread looking at its message queue Windows marks the
/// window "Not Responding", greys it out and may offer to close the program — losing the user's unsaved work.
/// <para>
/// <see cref="Pulse"/> peeks at the queue (PM_NOREMOVE) at most every 250 ms: Windows then knows the thread is
/// alive, and nothing is dispatched, so the script is never interrupted by the user's clicks (no re-entrancy).
/// The clicks and key presses queued meanwhile would be replayed into the changed document once the script ends;
/// <see cref="DiscardQueuedUserInput"/> drops them instead.
/// </para>
/// </summary>
public static class ScriptKeepAlive
{
    private const uint PmNoRemove = 0x0000;
    private const uint PmRemove = 0x0001;
    private const uint PmNoYield = 0x0002;
    private const int PulseIntervalMs = 250;

    /// <summary>Scripts shorter than this keep the user's input (it lands right after the edit, as with any short wait).</summary>
    public static readonly TimeSpan DiscardAfter = TimeSpan.FromSeconds(1);

    [ThreadStatic]
    private static long _lastPulse;

    /// <summary>Tells Windows the current (UI) thread is alive; cheap enough to call on every COM call.</summary>
    public static void Pulse()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var now = Environment.TickCount64;
        if (now - _lastPulse < PulseIntervalMs)
        {
            return;
        }

        _lastPulse = now;
        try
        {
            PeekMessage(out _, IntPtr.Zero, 0, 0, PmNoRemove | PmNoYield);
        }
        catch
        {
            // Best effort only.
        }
    }

    /// <summary>
    /// Removes the keyboard and mouse messages (client area and title bar/close button) queued for the current
    /// thread. Returns how many button presses / key presses were dropped (moves and releases are not counted).
    /// </summary>
    public static int DiscardQueuedUserInput()
    {
        if (!OperatingSystem.IsWindows())
        {
            return 0;
        }

        var dropped = 0;
        try
        {
            foreach (var (first, last) in new (uint, uint)[]
                     {
                         (0x0100, 0x0109), // WM_KEYFIRST..WM_KEYLAST (keys, chars, sys keys)
                         (0x0200, 0x020E), // WM_MOUSEFIRST..WM_MOUSELAST (client clicks, wheel)
                         (0x00A0, 0x00AD)  // WM_NCMOUSEMOVE..WM_NCMBUTTONDBLCLK (title bar, close/minimise buttons)
                     })
            {
                for (var guard = 0; guard < 10_000 && PeekMessage(out var msg, IntPtr.Zero, first, last, PmRemove | PmNoYield); guard++)
                {
                    if (IsPress(msg.message))
                    {
                        dropped++;
                    }
                }
            }
        }
        catch
        {
            // Best effort only.
        }

        return dropped;
    }

    /// <summary>
    /// Wraps a script run (executed on the UI thread): when it took long enough for the user to have clicked or typed
    /// into the frozen window, that queued input is dropped and counted in the result.
    /// </summary>
    public static Func<OfficeAiChat.Core.Abstractions.ScriptExecutionResult> GuardUserInput(
        Func<OfficeAiChat.Core.Abstractions.ScriptExecutionResult> run)
    {
        ArgumentNullException.ThrowIfNull(run);
        return () =>
        {
            var started = Environment.TickCount64;
            var result = run();
            if (Environment.TickCount64 - started >= (long)DiscardAfter.TotalMilliseconds)
            {
                var dropped = DiscardQueuedUserInput();
                if (dropped > 0)
                {
                    result = result with { DiscardedUserInput = dropped };
                }
            }

            return result;
        };
    }

    private static bool IsPress(uint message) => message is
        0x0100 or 0x0104 or // WM_KEYDOWN, WM_SYSKEYDOWN
        0x0201 or 0x0203 or 0x0204 or 0x0206 or 0x0207 or 0x0209 or 0x020B or 0x020A or // client button downs/dblclks, wheel
        0x00A1 or 0x00A3 or 0x00A4 or 0x00A6 or 0x00A7 or 0x00A9;                        // non-client button downs/dblclks

    [StructLayout(LayoutKind.Sequential)]
    private struct Msg
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public int ptX;
        public int ptY;
    }

    [DllImport("user32.dll", EntryPoint = "PeekMessageW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PeekMessage(out Msg msg, IntPtr hwnd, uint filterMin, uint filterMax, uint remove);
}
