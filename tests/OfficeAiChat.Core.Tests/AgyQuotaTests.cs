using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>agy answers `-p "/quota"` and `-p "/credits"` with tab-separated records (output captured from agy).</summary>
public sealed class AgyQuotaTests
{
    [Fact]
    public void ParseLimits_ReadsGroupsWindowsPercentsAndResetTimes()
    {
        const string output =
            "Gemini Models\tWeekly Limit Remaining\t41%\t2026-12-03T11:51:07Z\n" +
            "Gemini Models\tFive Hour Limit Remaining\t100%\t2026-11-30T14:55:41Z\r\n" +
            "Claude and GPT models\tWeekly Limit Remaining\t100%\t1970-01-01T00:00:00Z\n" +
            "Claude and GPT models\tFive Hour Limit Remaining\t7.6%\t1970-01-01T00:00:00Z\n" +
            "some banner line without tabs\n";

        var limits = AgyQuotaParser.ParseLimits(output);

        Assert.Equal(4, limits.Count);
        Assert.Equal(new AgyQuotaLimit("Gemini Models", "weekly", 41, new DateTimeOffset(2026, 12, 3, 11, 51, 7, TimeSpan.Zero)), limits[0]);
        Assert.Equal("5h", limits[1].Window);
        Assert.Null(limits[2].ResetsAt); // 1970 = the window has not started
        Assert.Equal(8, limits[3].PercentRemaining);
    }

    [Fact]
    public void ParseLimits_IgnoresAnythingElse()
    {
        Assert.Empty(AgyQuotaParser.ParseLimits(null));
        Assert.Empty(AgyQuotaParser.ParseLimits("Error: not signed in"));
        Assert.Empty(AgyQuotaParser.ParseLimits("a\tb\tnot-a-number\t2026-01-01"));
    }

    [Fact]
    public void ParseCredits_ReadsRemainingAndOnlyAnHttpsUpgradeLink()
    {
        var (credits, upgrade) = AgyQuotaParser.ParseCredits("Remaining credits\t0\nUpgrade\thttps://antigravity.google/g1-upgrade\n");
        Assert.Equal("0", credits);
        Assert.Equal("https://antigravity.google/g1-upgrade", upgrade);

        var (_, unsafeLink) = AgyQuotaParser.ParseCredits("Upgrade\tjavascript:alert(1)\n");
        Assert.Null(unsafeLink);
    }
}
