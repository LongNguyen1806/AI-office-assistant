using System.ComponentModel;
using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class AgySetupTests
{
    [Fact]
    public void Resolve_prefers_the_configured_file_then_the_default_install_then_PATH()
    {
        var configured = @"D:\Tools\agy\agy.exe";
        var onPath = @"C:\bin\agy.exe";

        Assert.Equal(configured, AgySetup.ResolveExecutable(configured, p => p == configured || p == onPath, @"C:\bin"));
        Assert.Equal(AgySetup.DefaultInstallPath,
            AgySetup.ResolveExecutable("agy", p => p == AgySetup.DefaultInstallPath || p == onPath, @"C:\bin"));
        Assert.Equal(onPath, AgySetup.ResolveExecutable(@"D:\gone\agy.exe", p => p == onPath, @"C:\nothing;C:\bin"));
        Assert.Null(AgySetup.ResolveExecutable("agy", _ => false, @"C:\bin"));
    }

    [Theory]
    [InlineData("E1119 errorreport.go:285] error getting token source: You are not logged into Antigravity.", true)]
    [InlineData("Authentication required", true)]
    [InlineData("UNAVAILABLE (code 503): No capacity available", false)]
    [InlineData("", false)]
    public void Login_errors_are_recognised(string text, bool expected) =>
        Assert.Equal(expected, AgySetup.IsLoginError(text));

    [Fact]
    public void Missing_executable_is_recognised_from_the_exception()
    {
        Assert.True(AgySetup.IsMissingAgyError(new InvalidOperationException("wrap", new Win32Exception(2))));
        Assert.False(AgySetup.IsMissingAgyError(new InvalidOperationException("other")));
        Assert.True(AgySetup.IsMissingAgyError("The system cannot find the file specified."));
    }

    [Theory]
    [InlineData(0, "m1\tModel 1", "", 1, AgySetupState.Ready)]
    [InlineData(1, "", "error getting token source: You are not logged into Antigravity.", 0, AgySetupState.LoginRequired)]
    [InlineData(1, "", "dial tcp: no such host", 0, AgySetupState.Offline)]
    [InlineData(0, "", "", 0, AgySetupState.Unknown)]
    public void Probe_output_is_classified(int exit, string stdout, string stderr, int models, AgySetupState expected) =>
        Assert.Equal(expected, AgySetup.Classify(exit, stdout, stderr, models));

    [Fact]
    public async Task Probe_reports_a_missing_agy_instead_of_failing_silently()
    {
        var client = new AgyCliClient(() => Path.Combine(Path.GetTempPath(), "khong-co-" + Guid.NewGuid().ToString("N"), "agy.exe"));
        var result = await client.ProbeAsync();
        Assert.Equal(AgySetupState.AgyMissing, result.State);
        Assert.Empty(result.Models);
    }
}
