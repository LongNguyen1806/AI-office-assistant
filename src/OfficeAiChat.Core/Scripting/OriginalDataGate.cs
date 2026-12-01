namespace OfficeAiChat.Core.Scripting;

/// <summary>What the AI tried to change in the document's original data (shown to the user for approval).</summary>
/// <param name="App">Excel / Word / PowerPoint.</param>
/// <param name="Where">Sheet, range, slide... e.g. "Sheet1".</param>
/// <param name="Action">What was attempted, e.g. "sửa ô / định dạng", "xóa sheet", "đổi tên sheet".</param>
/// <param name="Detail">The script line that hit the original data, when known.</param>
public sealed record OriginalDataFinding(string App, string Where, string Action, string? Detail);

/// <summary>Thrown inside a script when it touches original data without approval; the run is rolled back.</summary>
public sealed class OriginalDataApprovalRequiredException(OriginalDataFinding finding)
    : InvalidOperationException($"Cần người dùng duyệt trước khi {finding.Action} ({finding.Where}).")
{
    public OriginalDataFinding Finding { get; } = finding;
}

/// <summary>
/// User rule: the AI adds new data freely, but changing ORIGINAL data (values, formulas, formatting, deleting or
/// renaming sheets...) needs the user's approval first. The adapter guards a script run unless a grant is active;
/// when the script hits original data it records the finding here and the run is rolled back, the chat asks the
/// user, and on approval the script runs again inside <see cref="Grant"/>. Same shape as <see cref="ActiveContentGate"/>.
/// </summary>
public static class OriginalDataGate
{
    private static readonly object Lock = new();
    private static OriginalDataFinding? _pending;
    private static int _grants;

    /// <summary>True while the user's approval is active: scripts may change original data.</summary>
    public static bool IsGranted
    {
        get
        {
            lock (Lock)
            {
                return _grants > 0;
            }
        }
    }

    public static void ClearPending()
    {
        lock (Lock)
        {
            _pending = null;
        }
    }

    public static void SetPending(OriginalDataFinding finding)
    {
        lock (Lock)
        {
            _pending = finding;
        }
    }

    /// <summary>The finding the last run stopped on (removed), or null.</summary>
    public static OriginalDataFinding? TakePending()
    {
        lock (Lock)
        {
            var pending = _pending;
            _pending = null;
            return pending;
        }
    }

    /// <summary>Approval: original data may be changed until the returned scope is disposed.</summary>
    public static IDisposable Grant()
    {
        lock (Lock)
        {
            _grants++;
        }

        return new GrantScope();
    }

    private sealed class GrantScope : IDisposable
    {
        private int _disposed;

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) == 0)
            {
                lock (Lock)
                {
                    _grants--;
                }
            }
        }
    }
}
