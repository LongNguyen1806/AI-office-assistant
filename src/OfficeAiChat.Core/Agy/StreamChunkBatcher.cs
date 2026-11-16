using System.Text;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Batches small streaming text deltas over a short window to reduce cross-thread UI invokes.
/// </summary>
public sealed class StreamChunkBatcher : IAsyncDisposable
{
    private readonly StringBuilder _buffer = new();
    private readonly object _gate = new();
    private readonly object _flushGate = new();
    private readonly TimeSpan _flushInterval;
    private readonly int _maxBufferChars;
    private readonly Action<string> _onFlush;
    private Timer? _timer;
    private bool _disposed;

    public StreamChunkBatcher(
        Action<string> onFlush,
        TimeSpan? flushInterval = null,
        int maxBufferChars = 256)
    {
        _onFlush = onFlush ?? throw new ArgumentNullException(nameof(onFlush));
        _flushInterval = flushInterval ?? TimeSpan.FromMilliseconds(35);
        _maxBufferChars = Math.Max(16, maxBufferChars);
    }

    public void Add(string? delta)
    {
        if (string.IsNullOrEmpty(delta))
        {
            return;
        }

        var shouldFlush = false;
        lock (_gate)
        {
            if (_disposed)
            {
                return;
            }

            _buffer.Append(delta);
            if (_buffer.Length >= _maxBufferChars)
            {
                shouldFlush = true;
            }
            else if (_timer is null)
            {
                _timer = new Timer(_ => FlushFromTimer(), null, _flushInterval, Timeout.InfiniteTimeSpan);
            }
        }

        if (shouldFlush)
        {
            Flush();
        }
    }

    public void Flush()
    {
        lock (_flushGate)
        {
            string? payload;
            lock (_gate)
            {
                _timer?.Dispose();
                _timer = null;
                payload = DrainLocked();
            }

            if (payload is not null)
            {
                _onFlush(payload);
            }
        }
    }

    public ValueTask DisposeAsync()
    {
        lock (_flushGate)
        {
            string? payload;
            lock (_gate)
            {
                if (_disposed)
                {
                    return ValueTask.CompletedTask;
                }

                _disposed = true;
                _timer?.Dispose();
                _timer = null;
                payload = DrainLocked();
            }

            if (payload is not null)
            {
                _onFlush(payload);
            }
        }

        return ValueTask.CompletedTask;
    }

    private void FlushFromTimer()
    {
        lock (_flushGate)
        {
            string? payload;
            lock (_gate)
            {
                if (_disposed)
                {
                    return;
                }

                _timer?.Dispose();
                _timer = null;
                payload = DrainLocked();
            }

            if (payload is not null)
            {
                try
                {
                    _onFlush(payload);
                }
                catch
                {
                    // Avoid crashing ThreadPool when UI consumer is tearing down.
                }
            }
        }
    }

    private string? DrainLocked()
    {
        if (_buffer.Length == 0)
        {
            return null;
        }

        var text = _buffer.ToString();
        _buffer.Clear();
        return text;
    }
}
