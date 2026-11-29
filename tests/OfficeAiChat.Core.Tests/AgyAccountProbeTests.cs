using OfficeAiChat.Core.Agy;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// Signed out, `agy models` prints only "Fetching available models..." and lists nothing; agy's own log (written
/// with --log-file) says why. The lines below are taken from real runs on this machine (e-mail replaced).
/// </summary>
public sealed class AgyAccountProbeTests
{
    // Every run logs "not logged into" before it reads the stored sign-in from the Windows credential store.
    private const string StartupLines = """
        I1130 13:38:51.669835      68 model_configs.go:234] Auth mode is unspecified, skipping fetchAvailableModels and returning empty response
        W1130 13:38:51.669835      82 cache.go:169] Cache(loadCodeAssistResponse): Singleflight refresh failed: error getting token source: You are not logged into Antigravity.
        E1130 13:38:51.700492      93 errorreport.go:282] error getting token source: You are not logged into Antigravity.
        I1130 13:38:51.749188     178 server.go:5243] Auth succeeded, refreshing features and managers
        """;

    private const string SignedInLog = StartupLines + """
        I1130 13:38:52.151403     105 keyring.go:64] keyringAuth: loaded token, expiry=2026-11-30 13:52:53.6893927 +0700 +07 expired=false
        I1130 13:38:52.151403       1 auth.go:157] ChainedAuth: authenticated via keyring (effective: keyring)
        I1130 13:38:52.151403       1 server_oauth.go:226] OAuth: authenticated successfully as user@example.com
        I1130 13:38:52.760658     341 http_helpers.go:787] URL: https://daily-cloudcode-pa.googleapis.com/v1internal:fetchAvailableModels Trace: 0x4d0b76acdbda4561
        """;

    private const string SignedOutLog = StartupLines + """
        W1130 11:02:46.699552     152 rpcs_plugin_auth.go:110] Not reloading plugin MCP servers: cannot get the signed-in user: error getting token source: You are not logged into Antigravity.
        I1130 11:02:46.699552      70 server.go:6470] [RemoteControl] Session toggle is off, staying disconnected
        I1130 11:02:46.751366     309 server.go:4894] Waiting for migrations to complete to prevent partial migration state...
        """;

    private const string OfflineLog = StartupLines + """
        I1130 13:38:54.362238       1 server_oauth.go:226] OAuth: authenticated successfully as user@example.com
        W1130 13:38:54.363107     333 cache.go:169] Cache(peopleInfo): Singleflight refresh failed: Get "https://www.googleapis.com/oauth2/v2/userinfo": proxyconnect tcp: dial tcp 127.0.0.1:9: connectex: No connection could be made because the target machine actively refused it.
        """;

    private const string ModelsOutput = "gemini-4-hydrogen-high\tGemini 4 Hydrogen (High)\ngemini-3.8-flash-low\tGemini 3.8 Flash (Low)\n";

    [Fact]
    public void Signed_in_lists_models_and_names_the_account()
    {
        var state = AgySetup.Classify(0, ModelsOutput, "Fetching available models...", 2, SignedInLog, out var account);
        Assert.Equal(AgySetupState.Ready, state);
        Assert.Equal("user@example.com", account);
    }

    [Fact]
    public void Signed_out_is_recognised_from_the_log_although_the_output_says_nothing()
    {
        // Before: classified Unknown, so no sign-in card until the first message failed.
        Assert.Equal(AgySetupState.Unknown, AgySetup.Classify(0, string.Empty, "Fetching available models...", 0));

        var state = AgySetup.Classify(0, string.Empty, "Fetching available models...", 0, SignedOutLog, out var account);
        Assert.Equal(AgySetupState.LoginRequired, state);
        Assert.Null(account);
    }

    [Fact]
    public void No_network_is_offline_not_signed_out()
    {
        var state = AgySetup.Classify(1, string.Empty, "Fetching available models...\nError: timed out waiting for available models", 0, OfflineLog, out var account);
        Assert.Equal(AgySetupState.Offline, state);
        Assert.Equal("user@example.com", account); // signed in from the credential store, just no connection
    }

    [Fact]
    public void Offline_is_recognised_from_the_output_alone_too()
    {
        Assert.Equal(AgySetupState.Offline,
            AgySetup.Classify(1, string.Empty, "Error: timed out waiting for available models", 0, agyLog: null, out _));
    }

    [Fact]
    public void Without_a_log_the_old_rules_still_apply()
    {
        Assert.Equal(AgySetupState.LoginRequired,
            AgySetup.Classify(1, string.Empty, "You are not logged into Antigravity.", 0, agyLog: null, out _));
        Assert.Equal(AgySetupState.Unknown, AgySetup.Classify(1, string.Empty, "something else", 0, agyLog: null, out _));
    }

    [Theory]
    [InlineData("OAuth: authenticated successfully as a.b-c@gmail.com\n", "a.b-c@gmail.com")]
    [InlineData("authenticated successfully as first@x.com\n...\nauthenticated successfully as second@y.org\n", "second@y.org")]
    [InlineData("You are not logged into Antigravity.", null)]
    [InlineData(null, null)]
    public void Signed_in_account_is_the_last_one_logged(string? log, string? expected) =>
        Assert.Equal(expected, AgySetup.SignedInAccount(log));
}
