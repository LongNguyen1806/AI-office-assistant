using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// An AI script keeps Office's UI thread busy; after 5 s Windows calls the window "Not Responding". The keep-alive
/// pulse must prevent that without dispatching anything, and input queued meanwhile must be dropped.
/// </summary>
public sealed class ScriptKeepAliveTests
{
    [DllImport("user32.dll")]
    private static extern bool IsHungAppWindow(IntPtr hwnd);

    [DllImport("user32.dll", EntryPoint = "PostMessageW")]
    private static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr wParam, IntPtr lParam);

    /// <summary>Busy UI thread for 6.5 s; reports whether Windows saw the window as hung at 6 s.</summary>
    private static (bool Hung, int Dropped, int Clicks) BusyWindow(bool pulse, bool postClicks = false)
    {
        IntPtr hwnd = IntPtr.Zero;
        var ready = new ManualResetEventSlim();
        var dropped = 0;
        var clicks = 0;
        var thread = new Thread(() =>
        {
            using var form = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new System.Drawing.Point(-3000, -3000), Size = new System.Drawing.Size(200, 100) };
            form.MouseDown += (_, _) => clicks++;
            form.Show();
            Application.DoEvents();
            hwnd = form.Handle;
            ready.Set();

            var guarded = ScriptKeepAlive.GuardUserInput(() =>
            {
                var sw = Stopwatch.StartNew();
                while (sw.Elapsed < TimeSpan.FromSeconds(6.5))
                {
                    if (pulse) ScriptKeepAlive.Pulse();
                    Thread.SpinWait(2000);
                }

                return new OfficeAiChat.Core.Abstractions.ScriptExecutionResult(true);
            });
            dropped = guarded().DiscardedUserInput;
            Application.DoEvents(); // whatever was not dropped is handled here
            form.Close();
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        ready.Wait();

        if (postClicks)
        {
            Thread.Sleep(500);
            PostMessage(hwnd, 0x0201, (IntPtr)1, IntPtr.Zero); // WM_LBUTTONDOWN
            PostMessage(hwnd, 0x0202, IntPtr.Zero, IntPtr.Zero); // WM_LBUTTONUP
            PostMessage(hwnd, 0x0100, (IntPtr)0x41, IntPtr.Zero); // WM_KEYDOWN 'A'
        }

        Thread.Sleep(TimeSpan.FromSeconds(6));
        var hung = IsHungAppWindow(hwnd);
        thread.Join();
        return (hung, dropped, clicks);
    }

    [Fact]
    public void Busy_UI_thread_is_hung_without_the_pulse_and_alive_with_it()
    {
        var without = BusyWindow(pulse: false);
        var with = BusyWindow(pulse: true, postClicks: true);

        Assert.True(without.Hung, "control: a busy thread that never looks at its queue must be reported hung");
        Assert.False(with.Hung, "the keep-alive pulse did not stop Windows from marking the window Not Responding");
        Assert.Equal(2, with.Dropped); // the click and the key press
        Assert.Equal(0, with.Clicks);  // never replayed into the window
    }

    [Fact]
    public void Short_runs_keep_the_users_input()
    {
        var result = ScriptKeepAlive.GuardUserInput(() => new OfficeAiChat.Core.Abstractions.ScriptExecutionResult(true))();
        Assert.Equal(0, result.DiscardedUserInput);
    }
}
