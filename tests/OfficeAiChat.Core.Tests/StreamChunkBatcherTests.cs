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

        await Task.Delay(80);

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
