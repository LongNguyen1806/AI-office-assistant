using System.Text.Json;

namespace OfficeAiChat.Core.Config;

/// <summary>
/// User-configurable settings persisted under %APPDATA%\OfficeAiChat\config.json.
/// </summary>
public sealed class AppSettings
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true
    };

    public string AgyExecutablePath { get; set; } = ResolveDefaultAgyPath();
    public string DefaultModel { get; set; } = "gemini-4-hydrogen-medium";
    public string DefaultEffort { get; set; } = string.Empty;
    public int TimeoutSeconds { get; set; } = 300;
    public int RetentionMaxDays { get; set; } = 30;
    public int RetentionMaxSessions { get; set; } = 20;
    public int MaxUiMessages { get; set; } = 50;
    public int MaxStoredMessagesPerSession { get; set; } = 200;

    /// <summary>
    /// Runs agy with --sandbox (terminal restrictions) so a prompt-injected document cannot make the agent
    /// run unrestricted shell commands. Can be turned off in Settings if the local agy build lacks sandbox support.
    /// </summary>
    public bool AgySandbox { get; set; } = true;

    public static string DefaultConfigFilePath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "OfficeAiChat",
        "config.json");

    public static AppSettings Load(string? path = null)
    {
        var filePath = path ?? DefaultConfigFilePath;
        if (!File.Exists(filePath))
        {
            return new AppSettings();
        }

        try
        {
            var json = File.ReadAllText(filePath);
            var loaded = JsonSerializer.Deserialize<AppSettings>(json, JsonOptions);
            if (loaded is null)
            {
                return new AppSettings();
            }

            if (loaded.TimeoutSeconds <= 0)
            {
                loaded.TimeoutSeconds = 300;
                try { loaded.Save(filePath); } catch { }
            }
            else if (loaded.TimeoutSeconds is < 10 or > 1800)
            {
                loaded.TimeoutSeconds = Math.Clamp(loaded.TimeoutSeconds, 10, 1800);
            }

            return loaded;
        }
        catch
        {
            return new AppSettings();
        }
    }

    public void Save(string? path = null)
    {
        var filePath = path ?? DefaultConfigFilePath;
        var dir = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        File.WriteAllText(filePath, JsonSerializer.Serialize(this, JsonOptions));
    }

    private static string ResolveDefaultAgyPath()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var candidate = Path.Combine(localAppData, "agy", "bin", "agy.exe");
        return File.Exists(candidate) ? candidate : "agy";
    }
}
