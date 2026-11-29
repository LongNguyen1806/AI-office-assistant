using OfficeAiChat.Core.Config;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class AppSettingsMigrationTests
{
    private static string TempConfig(string json)
    {
        var dir = Path.Combine(Path.GetTempPath(), "officeai-settings-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "config.json");
        File.WriteAllText(path, json);
        return path;
    }

    [Fact]
    public void NewSettings_UseNewDefaults()
    {
        var s = new AppSettings();
        Assert.True(s.SandboxAllowNetwork);
        Assert.Equal(300_000, s.AgentContextCompactTokens);
        Assert.Equal(AppSettings.CurrentSettingsVersion, s.SettingsVersion);
    }

    [Fact]
    public void OldFileWithoutNewKeys_GetsNewDefaultsAndIsSaved()
    {
        var path = TempConfig("""{ "TimeoutSeconds": 1000, "UseAgentTools": true }""");
        var s = AppSettings.Load(path);
        Assert.True(s.SandboxAllowNetwork);
        Assert.Equal(300_000, s.AgentContextCompactTokens);
        Assert.Equal(1000, s.TimeoutSeconds);
        Assert.Contains("\"SettingsVersion\": 2", File.ReadAllText(path));
    }

    [Fact]
    public void V1FileWithOldDefaults_IsMigrated_ButCustomThresholdIsKept()
    {
        var oldDefaults = AppSettings.Load(TempConfig("""{ "SandboxAllowNetwork": false, "AgentContextCompactTokens": 50000 }"""));
        Assert.True(oldDefaults.SandboxAllowNetwork);
        Assert.Equal(300_000, oldDefaults.AgentContextCompactTokens);

        var custom = AppSettings.Load(TempConfig("""{ "AgentContextCompactTokens": 120000 }"""));
        Assert.Equal(120_000, custom.AgentContextCompactTokens);
    }

    [Fact]
    public void V2File_KeepsUserChoices()
    {
        var path = TempConfig("""{ "SettingsVersion": 2, "SandboxAllowNetwork": false, "AgentContextCompactTokens": 50000 }""");
        var s = AppSettings.Load(path);
        Assert.False(s.SandboxAllowNetwork);
        Assert.Equal(50_000, s.AgentContextCompactTokens);
    }
}
