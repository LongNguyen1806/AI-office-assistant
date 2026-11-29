using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class StreamChunkBatcherTests
{
    [Fact]
    public async Task Add_CombinesSmallDeltasAndFlushesOnce()
    {
        var flushed = new List<string>();
        await using var batcher = new StreamChunkBatcher(
            s => flushed.Add(s),
            flushInterval: TimeSpan.FromMilliseconds(25),
            maxBufferChars: 256);

        batcher.Add("Xin ");
        batcher.Add("chào ");
        batcher.Add("bạn");

        // Wait for the timer flush instead of a fixed delay: under a busy test run the 25 ms timer can fire late.
        var deadline = DateTime.UtcNow.AddSeconds(3);
        while (flushed.Count == 0 && DateTime.UtcNow < deadline)
        {
            await Task.Delay(10);
        }

        await Task.Delay(60); // no second flush may follow
        Assert.Single(flushed);
        Assert.Equal("Xin chào bạn", flushed[0]);
    }

    [Fact]
    public async Task Add_ExceedingMaxBuffer_FlushesImmediately()
    {
        var flushed = new List<string>();
        await using var batcher = new StreamChunkBatcher(
            s => flushed.Add(s),
            flushInterval: TimeSpan.FromSeconds(10),
            maxBufferChars: 16);

        batcher.Add("0123456789ABCDEF");

        Assert.Single(flushed);
        Assert.Equal("0123456789ABCDEF", flushed[0]);
    }
}
