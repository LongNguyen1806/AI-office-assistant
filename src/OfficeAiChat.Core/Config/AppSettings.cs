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
    /// Runs agy with --sandbox (terminal restrictions). Off by default so the agent has full tool access
    /// (run commands, create and run scripts); can be turned on in Settings.
    /// </summary>
    public bool AgySandbox { get; set; }

    /// <summary>
    /// One request = one agent turn: agy runs as a long-lived ACP agent and edits the open document through the
    /// add-in's MCP tools. When false (or when agy ACP cannot start) the older tag flow is used.
    /// </summary>
    public bool UseAgentTools { get; set; } = true;

    /// <summary>Copies every setting from <paramref name="other"/> (used to pick up changes saved by another Office app).</summary>
    public void CopyFrom(AppSettings other)
    {
        ArgumentNullException.ThrowIfNull(other);
        AgyExecutablePath = other.AgyExecutablePath;
        DefaultModel = other.DefaultModel;
        DefaultEffort = other.DefaultEffort;
        TimeoutSeconds = other.TimeoutSeconds;
        RetentionMaxDays = other.RetentionMaxDays;
        RetentionMaxSessions = other.RetentionMaxSessions;
        MaxUiMessages = other.MaxUiMessages;
        MaxStoredMessagesPerSession = other.MaxStoredMessagesPerSession;
        AgySandbox = other.AgySandbox;
        UseAgentTools = other.UseAgentTools;
    }

    /// <summary>
    /// Applies a change on top of the latest settings on disk (so a change made in Word does not wipe one
    /// just made in Excel), saves, and refreshes this in-memory instance with the merged result.
    /// </summary>
    public void UpdateAndSave(Action<AppSettings> change, string? path = null)
    {
        ArgumentNullException.ThrowIfNull(change);
        var latest = Load(path);
        change(latest);
        latest.Save(path);
        CopyFrom(latest);
    }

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
