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

    /// <summary>
    /// History compaction: when the agent's context per model call (estimated from the last turn's token usage)
    /// passes this many tokens, the next request starts a fresh agy conversation with a short recap of the chat.
    /// Every tool step re-sends the whole conversation, so without this a session's cost grows with the square of
    /// its length. Set high on purpose: durable knowledge (sources, user rules, decisions) lives in the session
    /// notes, which every fresh conversation re-reads, so compaction only needs to cap runaway sessions. 0 = off.
    /// </summary>
    public int AgentContextCompactTokens { get; set; } = DefaultAgentContextCompactTokens;

    public const int DefaultAgentContextCompactTokens = 300_000;

    /// <summary>
    /// Lets code in the Python/shell sandbox use the internet (pip install, downloads). On by default; the sandbox
    /// still has no loopback (cannot reach the add-in's MCP server) and no access outside its folders.
    /// </summary>
    public bool SandboxAllowNetwork { get; set; } = true;

    /// <summary>Task pane theme: "dark" (default) or "light". Shared by Word, Excel and PowerPoint.</summary>
    public string UiTheme { get; set; } = "dark";

    /// <summary>Schema version of the saved file; older files get their defaults migrated on load.</summary>
    public int SettingsVersion { get; set; } = CurrentSettingsVersion;

    public const int CurrentSettingsVersion = 2;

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
        AgentContextCompactTokens = other.AgentContextCompactTokens;
        SandboxAllowNetwork = other.SandboxAllowNetwork;
        SettingsVersion = other.SettingsVersion;
        UiTheme = other.UiTheme;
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

            var needsSave = false;
            if (!json.Contains("\"SettingsVersion\"", StringComparison.Ordinal) || loaded.SettingsVersion < 2)
            {
                // v2: sandbox network on by default; the compaction threshold moved from 50k to 300k
                // (a file still carrying the old default gets the new one, a user-chosen value is kept).
                loaded.SandboxAllowNetwork = true;
                if (loaded.AgentContextCompactTokens == 50_000)
                {
                    loaded.AgentContextCompactTokens = DefaultAgentContextCompactTokens;
                }

                loaded.SettingsVersion = CurrentSettingsVersion;
                needsSave = true;
            }

            if (loaded.TimeoutSeconds <= 0)
            {
                loaded.TimeoutSeconds = 300;
                needsSave = true;
            }
            else if (loaded.TimeoutSeconds is < 10 or > 1800)
            {
                loaded.TimeoutSeconds = Math.Clamp(loaded.TimeoutSeconds, 10, 1800);
            }

            if (needsSave)
            {
                try { loaded.Save(filePath); } catch { }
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
        // Temp file + rename: Office crashing mid-write never leaves a truncated settings.json behind.
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(path ?? DefaultConfigFilePath, JsonSerializer.Serialize(this, JsonOptions));
    }

    private static string ResolveDefaultAgyPath()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var candidate = Path.Combine(localAppData, "agy", "bin", "agy.exe");
        return File.Exists(candidate) ? candidate : "agy";
    }
}
