using System.Diagnostics;

namespace OfficeAiChat.Core.Performance;

/// <summary>
/// A wall-clock allowance for work that runs on the Office UI thread (see DOC/large-document-performance-process.md,
/// rule R3). Loops check <see cref="Expired"/> and stop cleanly instead of reading on: a large document then costs the
/// same as a medium one, and the caller notes what was left unread.
/// </summary>
public sealed class TimeBudget
{
    private readonly long _start;
    private readonly long _deadline;

    private TimeBudget(int milliseconds)
    {
        Milliseconds = milliseconds;
        _start = Stopwatch.GetTimestamp();
        _deadline = _start + (long)(milliseconds / 1000.0 * Stopwatch.Frequency);
    }

    public static TimeBudget Start(int milliseconds) => new(Math.Max(0, milliseconds));

    /// <summary>The allowance this budget started with.</summary>
    public int Milliseconds { get; }

    /// <summary>True once the allowance is used up; also remembers that some work was cut short.</summary>
    public bool Expired
    {
        get
        {
            if (Stopwatch.GetTimestamp() < _deadline)
            {
                return false;
            }

            WasHit = true;
            return true;
        }
    }

    /// <summary>True when a caller saw <see cref="Expired"/> (work was skipped because of the budget).</summary>
    public bool WasHit { get; private set; }

    public long ElapsedMs => (long)((Stopwatch.GetTimestamp() - _start) * 1000.0 / Stopwatch.Frequency);

    public int RemainingMs => (int)Math.Max(0, Milliseconds - ElapsedMs);

    /// <summary>A child allowance: at most <paramref name="milliseconds"/>, never past this budget's end.</summary>
    public TimeBudget Slice(int milliseconds) => Start(Math.Min(milliseconds, RemainingMs));
}
