using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Sessions;

/// <summary>
/// Persists per-document chat sessions under %LOCALAPPDATA%\OfficeAiChat\sessions\
/// using a lightweight index.json for O(1) metadata lookups and retention enforcement.
/// Also synchronizes deletion of matching Office AI conversations from agy CLI storage.
/// </summary>
public sealed partial class SessionManager : ISessionStore
{
    // First words of an Office AI chat message as agy stores them in a conversation's preview/title:
    // the per-turn marker (rules live in GEMINI.md) and the opening line of the older all-in-one prompt.
    private static readonly string[] OfficeAiPromptPrefixes =
    [
        OfficeAiChat.Core.Prompts.PromptBuilder.OfficePromptMarker,
        OfficeAiChat.Core.Prompts.PromptBuilder.LegacyPromptPrefix
    ];

    private static bool IsOfficeAiText(string text)
    {
        var trimmed = text.TrimStart();
        return OfficeAiPromptPrefixes.Any(p => trimmed.StartsWith(p, StringComparison.OrdinalIgnoreCase));
    }

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true
    };

    private readonly string _sessionsDirectory;
    private readonly string _indexFilePath;
    private readonly string _ledgerFilePath;

    /// <summary>
    /// agy conversations created through THIS session store (one id per line). Cleanup only ever deletes
    /// conversations listed here, never any other agy conversation on the machine, even one that looks like an
    /// Office AI conversation but belongs to another store (e.g. a test run with its own sessions folder).
    /// </summary>
    public const string LedgerFileName = "agy-conversations.txt";
    private readonly int _maxMessagesPerSession;
    private readonly IReadOnlyList<string> _agyRootDirectories;
    private readonly object _indexGate = new();
    private readonly Mutex _crossProcessGate;

    /// <summary>Empty sessions (opened pane, never chatted) older than this are removed by retention.</summary>
    private static readonly TimeSpan EmptySessionMaxAge = TimeSpan.FromDays(1);

    /// <summary>
    /// The notes are the agent's working memory for the whole chat (distilled sources, user rules, a turn log),
    /// re-read by every fresh agy conversation after compaction, so they are sent whole (no prompt cut).
    /// </summary>
    public const int MaxSessionNotesChars = 16_000;
    public const int MaxPromptSessionNotesChars = MaxSessionNotesChars;

    /// <summary>Turn log entries kept in section 4; older ones are dropped first.</summary>
    public const int MaxChangelogEntries = 40;

    private const string UnsavedPrefix = "unsaved://";

    public SessionManager(
        string? sessionsDirectory = null,
        int maxMessagesPerSession = 200,
        IEnumerable<string>? agyRootDirectories = null)
    {
        _sessionsDirectory = sessionsDirectory ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OfficeAiChat",
            "sessions");
        _indexFilePath = Path.Combine(_sessionsDirectory, "index.json");
        _ledgerFilePath = Path.Combine(_sessionsDirectory, LedgerFileName);
        _maxMessagesPerSession = Math.Max(10, maxMessagesPerSession);

        if (agyRootDirectories is not null)
        {
            _agyRootDirectories = agyRootDirectories
                .Where(d => !string.IsNullOrWhiteSpace(d))
                .Select(NormalizePath)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
        else
        {
            var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            _agyRootDirectories =
            [
                Path.Combine(userProfile, ".gemini", OfficeAiChat.Core.Acp.AgyAcpRunner.AgentAppDataDirName),
                Path.Combine(userProfile, ".gemini", "antigravity-cli"),
                Path.Combine(userProfile, ".gemini", "antigravity")
            ];
        }

        Directory.CreateDirectory(_sessionsDirectory);

        // Word, Excel and PowerPoint each load the add-in in their own process but share index.json,
        // so the read-modify-write of the index is serialized across processes too.
        var dirHash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(
            Path.GetFullPath(_sessionsDirectory).ToUpperInvariant())))[..16];
        _crossProcessGate = new Mutex(initiallyOwned: false, $"OfficeAiChat.Sessions.{dirHash}");
    }

    /// <summary>Holds the in-process lock and the cross-process mutex for one index operation.</summary>
    private readonly struct IndexLock : IDisposable
    {
        private readonly SessionManager _owner;
        private readonly bool _hasMutex;

        public IndexLock(SessionManager owner)
        {
            _owner = owner;
            Monitor.Enter(owner._indexGate);
            try
            {
                // Index writes take milliseconds; a long wait only happens when another Office process is busy
                // (large history, slow disk). Waiting longer avoids two processes overwriting each other's index.
                _hasMutex = owner._crossProcessGate.WaitOne(TimeSpan.FromSeconds(30));
            }
            catch (AbandonedMutexException)
            {
                _hasMutex = true; // previous owner crashed; we now own it
            }
        }

        public void Dispose()
        {
            if (_hasMutex)
            {
                try { _owner._crossProcessGate.ReleaseMutex(); } catch { }
            }

            Monitor.Exit(_owner._indexGate);
        }
    }

    private IndexLock EnterIndexLock() => new(this);

    public ChatSession GetOrCreateForDocument(string documentPath, OfficeAppType appType)
    {
        var normalized = NormalizePath(documentPath);
        if (!string.IsNullOrEmpty(normalized))
        {
            SessionSummary? match;
            using (EnterIndexLock())
            {
                match = LoadOrRebuildIndexLocked()
                    .Where(s => s.AppType == appType
                        && string.Equals(s.DocumentPath, normalized, StringComparison.OrdinalIgnoreCase))
                    .OrderByDescending(s => s.LastUpdatedAt)
                    .FirstOrDefault();
            }

            if (match is not null)
            {
                var loaded = LoadSession(match.Id);
                if (loaded is not null)
                {
                    return loaded;
                }

                using (EnterIndexLock())
                {
                    var idx = LoadOrRebuildIndexLocked();
                    if (idx.RemoveAll(s => string.Equals(s.Id, match.Id, StringComparison.Ordinal)) > 0)
                    {
                        SaveIndexLocked(idx);
                    }
                }
            }
        }

        return CreateNewSession(documentPath, appType);
    }

    public ChatSession CreateNewSession(string documentPath, OfficeAppType appType)
    {
        var session = new ChatSession
        {
            Id = GenerateSessionId(documentPath),
            DocumentPath = NormalizePath(documentPath),
            AppType = appType,
            CreatedAt = DateTimeOffset.UtcNow,
            LastUpdatedAt = DateTimeOffset.UtcNow
        };
        SaveSession(session);
        return session;
    }

    public ChatSession? LoadSession(string sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return null;
        }

        using (EnterIndexLock())
        {
            var filePath = GetSessionFilePath(sessionId);
            if (!File.Exists(filePath))
            {
                return null;
            }

            try
            {
                var json = File.ReadAllText(filePath, Encoding.UTF8);
                var session = JsonSerializer.Deserialize<ChatSession>(json, JsonOptions);
                if (session is not null)
                {
                    session.Messages ??= [];
                }

                return session;
            }
            catch
            {
                return null;
            }
        }
    }

    public void SaveSession(ChatSession session)
    {
        ArgumentNullException.ThrowIfNull(session);
        session.Messages ??= [];

        using (EnterIndexLock())
        {
            Directory.CreateDirectory(_sessionsDirectory);
            session.LastUpdatedAt = DateTimeOffset.UtcNow;

            if (session.Messages.Count > _maxMessagesPerSession)
            {
                session.Messages = session.Messages
                    .TakeLast(_maxMessagesPerSession)
                    .ToList();
            }

            var filePath = GetSessionFilePath(session.Id);
            var json = JsonSerializer.Serialize(session, JsonOptions);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(filePath, json);
            var fileSize = new FileInfo(filePath).Length;

            var index = LoadOrRebuildIndexLocked();
            index.RemoveAll(s => string.Equals(s.Id, session.Id, StringComparison.Ordinal));
            index.Add(new SessionSummary(
                session.Id,
                session.DocumentPath,
                session.AppType,
                session.LastUpdatedAt,
                session.Messages.Count,
                fileSize));
            SaveIndexLocked(index);
        }
    }

    public bool DeleteSession(string sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return false;
        }

        string? agyConversationId;
        bool existed;
        int removed;
        using (EnterIndexLock())
        {
            var filePath = GetSessionFilePath(sessionId);
            agyConversationId = TryReadAgyConversationIdFromFile(filePath);
            existed = File.Exists(filePath);
            if (existed)
            {
                File.Delete(filePath);
            }

            TryDeleteNotesFile(sessionId);

            var index = LoadOrRebuildIndexLocked();
            removed = index.RemoveAll(s => string.Equals(s.Id, sessionId, StringComparison.Ordinal));
            if (removed > 0)
            {
                SaveIndexLocked(index);
            }
        }

        DeleteOwnedConversation(agyConversationId);
        PurgeOrphanOfficeConversations();
        return existed || removed > 0;
    }

    /// <summary>Conversations touched more recently than this are never treated as orphans (a turn may be running).</summary>
    private static readonly TimeSpan OrphanMinAge = TimeSpan.FromMinutes(10);

    public IReadOnlyList<SessionSummary> ListSessions()
    {
        using (EnterIndexLock())
        {
            return LoadOrRebuildIndexLocked()
                .OrderByDescending(s => s.LastUpdatedAt)
                .ToList();
        }
    }

    public long GetTotalStorageBytes()
    {
        using (EnterIndexLock())
        {
            return LoadOrRebuildIndexLocked().Sum(s => s.SizeBytes);
        }
    }

    private List<SessionSummary> LoadOrRebuildIndexLocked()
    {
        if (File.Exists(_indexFilePath))
        {
            try
            {
                var json = File.ReadAllText(_indexFilePath, Encoding.UTF8);
                var parsed = JsonSerializer.Deserialize<List<SessionSummary>>(json, JsonOptions);
                if (parsed is not null)
                {
                    return parsed;
                }
            }
            catch
            {
                // Rebuild index if corrupted.
            }
        }

        var rebuilt = RebuildIndexFromDisk();
        SaveIndexLocked(rebuilt);
        return rebuilt;
    }

    private List<SessionSummary> RebuildIndexFromDisk()
    {
        var result = new List<SessionSummary>();
        foreach (var file in GetSessionFiles())
        {
            try
            {
                var json = File.ReadAllText(file, Encoding.UTF8);
                var session = JsonSerializer.Deserialize<ChatSession>(json, JsonOptions);
                if (session is not null)
                {
                    session.Messages ??= [];
                    result.Add(new SessionSummary(
                        session.Id,
                        session.DocumentPath,
                        session.AppType,
                        session.LastUpdatedAt,
                        session.Messages.Count,
                        new FileInfo(file).Length));
                }
            }
            catch
            {
                // Skip corrupted session files.
            }
        }

        return result;
    }

    private void SaveIndexLocked(List<SessionSummary> index)
    {
        Directory.CreateDirectory(_sessionsDirectory);
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(_indexFilePath, JsonSerializer.Serialize(index, JsonOptions));
    }

    private IEnumerable<string> GetSessionFiles()
    {
        if (!Directory.Exists(_sessionsDirectory))
        {
            return [];
        }

        return Directory.EnumerateFiles(_sessionsDirectory, "*.json")
            .Where(f => !string.Equals(Path.GetFileName(f), "index.json", StringComparison.OrdinalIgnoreCase));
    }

    private string GetSessionFilePath(string sessionId)
    {
        var safeId = SanitizeSessionId(sessionId);
        return Path.Combine(_sessionsDirectory, $"{safeId}.json");
    }

    private string GetSessionNotesFilePath(string sessionId)
    {
        var safeId = SanitizeSessionId(sessionId);
        return Path.Combine(_sessionsDirectory, $"{safeId}.notes.md");
    }

    private static string SanitizeSessionId(string sessionId)
    {
        var safeId = string.Concat((sessionId ?? string.Empty).Where(c => char.IsLetterOrDigit(c) || c == '-' || c == '_'));
        if (string.IsNullOrEmpty(safeId) || string.Equals(safeId, "index", StringComparison.OrdinalIgnoreCase))
        {
            safeId = $"session_{safeId}";
        }

        return safeId;
    }

    private static string NormalizePath(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return string.Empty;
        }

        // "unsaved://Word/Document1/<id>" is an identifier, not a file path; GetFullPath would mangle it.
        if (path.StartsWith(UnsavedPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return path.Trim();
        }

        try
        {
            return Path.GetFullPath(path.Trim());
        }
        catch
        {
            return path.Trim();
        }
    }

    private static string GenerateSessionId(string documentPath)
    {
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(documentPath ?? string.Empty)))[..8];
        return $"{hash.ToLowerInvariant()}_{DateTimeOffset.UtcNow:yyyyMMddHHmmss}_{Guid.NewGuid().ToString("N")[..6]}";
    }
}
