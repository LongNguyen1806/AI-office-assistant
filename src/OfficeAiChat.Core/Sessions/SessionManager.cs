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
public sealed class SessionManager : ISessionStore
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

    public void RecordCreatedAgyConversation(string agyConversationId)
    {
        using (EnterIndexLock())
        {
            AddToLedgerLocked(agyConversationId);
        }
    }

    /// <summary>
    /// Deletes the agy conversation of a session that was just removed: through the ledger when the add-in recorded
    /// creating it (retried later if agy still holds it), otherwise only if it carries the Office AI signature.
    /// </summary>
    private void DeleteOwnedConversation(string? agyConversationId)
    {
        if (string.IsNullOrWhiteSpace(agyConversationId))
        {
            return;
        }

        bool inLedger;
        using (EnterIndexLock())
        {
            inLedger = ReadLedgerLocked().Contains(agyConversationId.Trim(), StringComparer.OrdinalIgnoreCase);
        }

        if (inLedger)
        {
            PurgeOrphanOfficeConversations(minAge: TimeSpan.Zero, onlyId: agyConversationId);
        }
        else
        {
            TryDeleteAgyConversation(agyConversationId);
        }
    }

    /// <summary>Conversations touched more recently than this are never treated as orphans (a turn may be running).</summary>
    private static readonly TimeSpan OrphanMinAge = TimeSpan.FromMinutes(10);

    /// <summary>
    /// Deletes agy conversations that this session store created (listed in its ledger) but that no saved session
    /// references any more — e.g. the conversation of a deleted session, or one left by a stopped first turn.
    /// Conversations not in the ledger are never touched. Each deletion still verifies the Office AI signature.
    /// </summary>
    /// <param name="minAge">Skip conversations agy touched more recently than this (a turn may still be running).</param>
    /// <param name="onlyId">Limit the cleanup to this conversation.</param>
    public int PurgeOrphanOfficeConversations(TimeSpan? minAge = null, string? onlyId = null)
    {
        HashSet<string> referenced;
        List<string> candidates;
        using (EnterIndexLock())
        {
            referenced = new HashSet<string>(
                GetSessionFiles()
                    .Select(TryReadAgyConversationIdFromFile)
                    .Where(id => !string.IsNullOrWhiteSpace(id))
                    .Select(id => id!.Trim()),
                StringComparer.OrdinalIgnoreCase);
            candidates = ReadLedgerLocked()
                .Where(id => !referenced.Contains(id))
                .Where(id => onlyId is null || string.Equals(id, onlyId.Trim(), StringComparison.OrdinalIgnoreCase))
                .ToList();
        }

        if (candidates.Count == 0)
        {
            return 0;
        }

        var purged = 0;
        var cutoff = DateTimeOffset.UtcNow - (minAge ?? OrphanMinAge);
        var gone = new List<string>();
        foreach (var id in candidates)
        {
            var known = false;
            var tooRecent = false;
            foreach (var rootDir in _agyRootDirectories)
            {
                var dbPath = Path.Combine(rootDir, "conversation_summaries.db");
                if (!File.Exists(dbPath))
                {
                    continue;
                }

                var match = ListOfficeConversations(dbPath, officeOnly: false)
                    .FirstOrDefault(c => string.Equals(c.Id, id, StringComparison.OrdinalIgnoreCase));
                if (match.Id is not null)
                {
                    known = true;
                    tooRecent |= match.LastModified > cutoff;
                }
            }

            if (tooRecent)
            {
                continue;
            }

            // Listed in this store's ledger = created by agy for this add-in, so ownership is proven.
            if (TryDeleteAgyConversation(id, requireOfficeSignature: false))
            {
                purged++;
                gone.Add(id);
            }
            else if (!known && !AgyConversationFilesExist(id))
            {
                gone.Add(id); // already removed from agy: nothing left to clean
            }
        }

        if (gone.Count > 0)
        {
            using (EnterIndexLock())
            {
                RemoveFromLedgerLocked(gone);
            }
        }

        return purged;
    }

    private bool AgyConversationFilesExist(string id)
    {
        return _agyRootDirectories.Any(root =>
            File.Exists(Path.Combine(root, "conversations", $"{id}.db")) ||
            Directory.Exists(Path.Combine(root, "brain", id)));
    }

    private List<string> ReadLedgerLocked()
    {
        try
        {
            return File.Exists(_ledgerFilePath)
                ? File.ReadAllLines(_ledgerFilePath)
                    .Select(l => l.Trim())
                    .Where(l => Guid.TryParseExact(l, "D", out _))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList()
                : [];
        }
        catch
        {
            return [];
        }
    }

    private void AddToLedgerLocked(string? agyConversationId)
    {
        if (string.IsNullOrWhiteSpace(agyConversationId) || !Guid.TryParseExact(agyConversationId.Trim(), "D", out var guid))
        {
            return;
        }

        var id = guid.ToString("D");
        var ledger = ReadLedgerLocked();
        if (ledger.Contains(id, StringComparer.OrdinalIgnoreCase))
        {
            return;
        }

        ledger.Add(id);
        Directory.CreateDirectory(_sessionsDirectory);
        OfficeAiChat.Core.IO.AtomicFile.WriteAllText(_ledgerFilePath, string.Join("\n", ledger) + "\n");
    }

    private void RemoveFromLedgerLocked(IEnumerable<string> ids)
    {
        var drop = new HashSet<string>(ids, StringComparer.OrdinalIgnoreCase);
        var ledger = ReadLedgerLocked();
        if (ledger.RemoveAll(drop.Contains) > 0)
        {
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(_ledgerFilePath, ledger.Count == 0 ? string.Empty : string.Join("\n", ledger) + "\n");
        }
    }

    private static List<(string Id, DateTimeOffset LastModified)> ListOfficeConversations(string dbPath, bool officeOnly = true)
    {
        var result = new List<(string, DateTimeOffset)>();
        var db = IntPtr.Zero;
        try
        {
            if (NativeSqlite.Open(ToUtf8Null(dbPath), out db) != NativeSqlite.SqliteOk || db == IntPtr.Zero)
            {
                return result;
            }

            _ = NativeSqlite.BusyTimeout(db, 5000);
            const string sql = "SELECT conversation_id, preview, title, last_modified_time FROM conversation_summaries;";
            if (NativeSqlite.PrepareV2(db, ToUtf8Null(sql), -1, out var stmt, IntPtr.Zero) != NativeSqlite.SqliteOk)
            {
                return result;
            }

            try
            {
                while (NativeSqlite.Step(stmt) == NativeSqlite.SqliteRow)
                {
                    var id = ReadColumnUtf8(stmt, 0);
                    var preview = ReadColumnUtf8(stmt, 1);
                    var title = ReadColumnUtf8(stmt, 2);
                    var isOffice = IsOfficeAiText(preview) || IsOfficeAiText(title);
                    if ((officeOnly && !isOffice) || !Guid.TryParseExact(id.Trim(), "D", out _))
                    {
                        continue;
                    }

                    var lastModified = DateTimeOffset.TryParse(
                        ReadColumnUtf8(stmt, 3),
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.AssumeUniversal,
                        out var parsed)
                        ? parsed
                        : DateTimeOffset.MaxValue; // unknown age: treat as recent, never purge
                    result.Add((id.Trim(), lastModified));
                }
            }
            finally
            {
                _ = NativeSqlite.Finalize(stmt);
            }
        }
        catch
        {
            // Best-effort cleanup only.
        }
        finally
        {
            if (db != IntPtr.Zero)
            {
                _ = NativeSqlite.Close(db);
            }
        }

        return result;
    }

    public int ClearAllSessions()
    {
        if (!Directory.Exists(_sessionsDirectory))
        {
            return 0;
        }

        var agyIdsToDelete = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var count = 0;

        using (EnterIndexLock())
        {
            foreach (var file in GetSessionFiles().ToList())
            {
                var agyId = TryReadAgyConversationIdFromFile(file);
                try
                {
                    File.Delete(file);
                    count++;
                    if (!string.IsNullOrWhiteSpace(agyId))
                    {
                        agyIdsToDelete.Add(agyId);
                    }
                }
                catch
                {
                    // Skip locked session file without aborting cleanup of remaining files.
                }
            }

            foreach (var noteFile in Directory.EnumerateFiles(_sessionsDirectory, "*.notes.md").ToList())
            {
                try { File.Delete(noteFile); } catch { }
            }

            var remaining = RebuildIndexFromDisk();
            SaveIndexLocked(remaining);
        }

        foreach (var agyId in agyIdsToDelete)
        {
            DeleteOwnedConversation(agyId);
        }

        PurgeOrphanOfficeConversations();
        return count;
    }

    public int ApplyRetentionPolicy(int maxAgeDays, int maxSessionCount)
    {
        var agyIdsToDelete = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int deleted;

        using (EnterIndexLock())
        {
            var ordered = LoadOrRebuildIndexLocked()
                .OrderByDescending(s => s.LastUpdatedAt)
                .ToList();

            var kept = new List<SessionSummary>(ordered.Count);
            deleted = 0;
            var now = DateTimeOffset.UtcNow;
            var cutoff = now.AddDays(-Math.Max(1, maxAgeDays));
            var nonEmptyRank = 0;

            for (var i = 0; i < ordered.Count; i++)
            {
                var item = ordered[i];
                var isEmpty = item.MessageCount == 0;
                var isExpired = maxAgeDays > 0 && item.LastUpdatedAt < cutoff;

                // Sessions created just by opening the pane must not push real chat history out of the cap.
                var exceedsCap = !isEmpty && maxSessionCount > 0 && nonEmptyRank >= maxSessionCount;
                var isStaleEmpty = isEmpty && item.LastUpdatedAt < now - EmptySessionMaxAge;
                if (!isEmpty)
                {
                    nonEmptyRank++;
                }

                if (isExpired || exceedsCap || isStaleEmpty)
                {
                    var filePath = GetSessionFilePath(item.Id);
                    var agyId = TryReadAgyConversationIdFromFile(filePath);
                    var fileRemoved = !File.Exists(filePath);
                    if (!fileRemoved)
                    {
                        try
                        {
                            File.Delete(filePath);
                            fileRemoved = true;
                        }
                        catch
                        {
                            // Keep summary entry if file is locked.
                        }
                    }

                    if (fileRemoved)
                    {
                        TryDeleteNotesFile(item.Id);
                        if (!string.IsNullOrWhiteSpace(agyId))
                        {
                            agyIdsToDelete.Add(agyId);
                        }

                        deleted++;
                    }
                    else
                    {
                        kept.Add(item);
                    }
                }
                else
                {
                    kept.Add(item);
                }
            }

            if (deleted > 0)
            {
                SaveIndexLocked(kept);
            }
        }

        foreach (var agyId in agyIdsToDelete)
        {
            DeleteOwnedConversation(agyId);
        }

        return deleted;
    }

    /// <summary>
    /// Deletes an Office AI conversation from agy CLI storage using 3 guardrails:
    /// (1) exact UUID v4 format validation, (2) session ownership ID only, and
    /// (3) Office AI prompt signature verification inside conversation_summaries.db.
    /// </summary>
    public bool TryDeleteAgyConversation(string? agyConversationId) =>
        TryDeleteAgyConversation(agyConversationId, requireOfficeSignature: true);

    /// <param name="requireOfficeSignature">
    /// False only for conversations listed in this store's ledger: the add-in recorded them when agy created them
    /// for it, which proves ownership even when agy titles the conversation itself (ACP sessions get an AI-written
    /// title instead of the first prompt line).
    /// </param>
    private bool TryDeleteAgyConversation(string? agyConversationId, bool requireOfficeSignature)
    {
        if (string.IsNullOrWhiteSpace(agyConversationId)
            || !Guid.TryParseExact(agyConversationId.Trim(), "D", out var guid))
        {
            return false;
        }

        var normalizedId = guid.ToString("D").ToLowerInvariant();
        var deletedAny = false;

        foreach (var rootDir in _agyRootDirectories)
        {
            if (!Directory.Exists(rootDir))
            {
                continue;
            }

            var dbPath = Path.Combine(rootDir, "conversation_summaries.db");
            if (!File.Exists(dbPath))
            {
                continue;
            }

            var (aborted, deletedRow) = TryDeleteFromSummariesDb(dbPath, normalizedId, requireOfficeSignature);
            if (aborted)
            {
                continue;
            }

            if (deletedRow)
            {
                deletedAny = true;
            }

            string[] fileCandidates =
            [
                Path.Combine(rootDir, "conversations", $"{normalizedId}.db"),
                Path.Combine(rootDir, "conversations", $"{normalizedId}.db-wal"),
                Path.Combine(rootDir, "conversations", $"{normalizedId}.db-shm"),
                Path.Combine(rootDir, "annotations", $"{normalizedId}.pbtxt"),
                Path.Combine(rootDir, "presence", $"{normalizedId}.lock")
            ];

            foreach (var candidate in fileCandidates)
            {
                try
                {
                    if (File.Exists(candidate))
                    {
                        File.Delete(candidate);
                        deletedAny = true;
                    }
                }
                catch
                {
                    // Ignore locked or inaccessible artifacts.
                }
            }

            var brainDir = Path.Combine(rootDir, "brain", normalizedId);
            try
            {
                if (Directory.Exists(brainDir))
                {
                    Directory.Delete(brainDir, recursive: true);
                    deletedAny = true;
                }
            }
            catch
            {
                // Ignore locked brain directory.
            }
        }

        return deletedAny;
    }

    private static (bool Aborted, bool DeletedRow) TryDeleteFromSummariesDb(string dbPath, string normalizedId, bool requireOfficeSignature)
    {
        var db = IntPtr.Zero;
        try
        {
            if (NativeSqlite.Open(ToUtf8Null(dbPath), out db) != NativeSqlite.SqliteOk || db == IntPtr.Zero)
            {
                return (true, false);
            }

            _ = NativeSqlite.BusyTimeout(db, 5000);
            var idBytes = Encoding.UTF8.GetBytes(normalizedId);

            const string checkSql = "SELECT preview, title FROM conversation_summaries WHERE conversation_id = ?1;";
            if (NativeSqlite.PrepareV2(db, ToUtf8Null(checkSql), -1, out var checkStmt, IntPtr.Zero) != NativeSqlite.SqliteOk)
            {
                return (true, false);
            }

            try
            {
                _ = NativeSqlite.BindText(checkStmt, 1, idBytes, idBytes.Length, NativeSqlite.TransientDestructor);
                var stepRc = NativeSqlite.Step(checkStmt);
                if (stepRc != NativeSqlite.SqliteRow)
                {
                    // No summary row yet: an owned conversation still has files to remove.
                    return requireOfficeSignature ? (true, false) : (false, false);
                }

                var preview = ReadColumnUtf8(checkStmt, 0);
                var title = ReadColumnUtf8(checkStmt, 1);
                var isOfficeConversation = IsOfficeAiText(preview) || IsOfficeAiText(title);

                if (requireOfficeSignature && !isOfficeConversation)
                {
                    return (true, false);
                }
            }
            finally
            {
                if (checkStmt != IntPtr.Zero)
                {
                    _ = NativeSqlite.Finalize(checkStmt);
                }
            }

            // All-or-nothing: never leave agy's database half-updated (e.g. summary gone but FTS row kept).
            if (!ExecuteSimple(db, "BEGIN IMMEDIATE;"))
            {
                return (true, false);
            }

            var deletedSummary = ExecuteIdDelete(
                db,
                "DELETE FROM conversation_summaries WHERE conversation_id = ?1;",
                idBytes);

            // Optional tables may not exist in every agy version; their absence is not an error.
            _ = ExecuteIdDelete(db, "DELETE FROM conversations_fts WHERE conversation_id = ?1;", idBytes);
            _ = ExecuteIdDelete(db, "DELETE FROM conversation_parents WHERE conversation_id = ?1 OR parent_id = ?1;", idBytes);

            if (deletedSummary <= 0 || !ExecuteSimple(db, "COMMIT;"))
            {
                _ = ExecuteSimple(db, "ROLLBACK;");
                return (true, false);
            }

            return (false, true);
        }
        catch
        {
            return (true, false);
        }
        finally
        {
            if (db != IntPtr.Zero)
            {
                _ = NativeSqlite.Close(db);
            }
        }
    }

    private static bool ExecuteSimple(IntPtr db, string sql)
    {
        if (NativeSqlite.PrepareV2(db, ToUtf8Null(sql), -1, out var stmt, IntPtr.Zero) != NativeSqlite.SqliteOk)
        {
            return false;
        }

        try
        {
            return NativeSqlite.Step(stmt) == NativeSqlite.SqliteDone;
        }
        finally
        {
            if (stmt != IntPtr.Zero)
            {
                _ = NativeSqlite.Finalize(stmt);
            }
        }
    }

    private static int ExecuteIdDelete(IntPtr db, string sql, byte[] idBytes)
    {
        if (NativeSqlite.PrepareV2(db, ToUtf8Null(sql), -1, out var stmt, IntPtr.Zero) != NativeSqlite.SqliteOk)
        {
            return 0;
        }

        try
        {
            _ = NativeSqlite.BindText(stmt, 1, idBytes, idBytes.Length, NativeSqlite.TransientDestructor);
            if (NativeSqlite.Step(stmt) != NativeSqlite.SqliteDone)
            {
                return 0;
            }

            return NativeSqlite.Changes(db);
        }
        finally
        {
            if (stmt != IntPtr.Zero)
            {
                _ = NativeSqlite.Finalize(stmt);
            }
        }
    }

    private static byte[] ToUtf8Null(string value) => Encoding.UTF8.GetBytes(value + "\0");

    private static string ReadColumnUtf8(IntPtr stmt, int colIndex)
    {
        var ptr = NativeSqlite.ColumnText(stmt, colIndex);
        return ptr == IntPtr.Zero ? string.Empty : Marshal.PtrToStringUTF8(ptr) ?? string.Empty;
    }

    private static string? TryReadAgyConversationIdFromFile(string filePath)
    {
        try
        {
            if (!File.Exists(filePath))
            {
                return null;
            }

            var json = File.ReadAllText(filePath, Encoding.UTF8);
            return JsonSerializer.Deserialize<ChatSession>(json, JsonOptions)?.AgyConversationId;
        }
        catch
        {
            return null;
        }
    }

    private static class NativeSqlite
    {
        internal const int SqliteOk = 0;
        internal const int SqliteRow = 100;
        internal const int SqliteDone = 101;
        internal static readonly IntPtr TransientDestructor = new(-1);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_open", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Open(byte[] filename, out IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_close", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Close(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_busy_timeout", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BusyTimeout(IntPtr db, int ms);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_prepare_v2", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int PrepareV2(IntPtr db, byte[] sql, int nByte, out IntPtr stmt, IntPtr pzTail);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindText(IntPtr stmt, int index, byte[] val, int n, IntPtr destructor);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_step", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Step(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ColumnText(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_changes", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Changes(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_finalize", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Finalize(IntPtr stmt);
    }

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

    private void TryDeleteNotesFile(string sessionId)
    {
        try
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (File.Exists(notesPath))
            {
                File.Delete(notesPath);
            }
        }
        catch
        {
            // Ignore locked note file.
        }
    }

    public bool HasSessionNotes(string sessionId) => !string.IsNullOrWhiteSpace(ReadSessionNotes(sessionId));

    public string ReadSessionNotes(string sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return string.Empty;
        }

        using (EnterIndexLock())
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (!File.Exists(notesPath))
            {
                return string.Empty;
            }

            try
            {
                return File.ReadAllText(notesPath, Encoding.UTF8);
            }
            catch
            {
                return string.Empty;
            }
        }
    }

    public string WriteSessionNotes(string sessionId, string content, string? section = null) =>
        WriteSessionNotes(sessionId, content, section, replaceSection: true);

    /// <summary>
    /// Writes one section of the notes. <paramref name="replaceSection"/> = false appends the content as new lines
    /// (the safe default for the agent: it cannot wipe what an earlier turn recorded). The changelog always appends.
    /// </summary>
    public string WriteSessionNotes(string sessionId, string content, string? section, bool replaceSection)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            return string.Empty;
        }

        var normalizedSection = (section ?? "full").Trim().ToLowerInvariant();
        using (EnterIndexLock())
        {
            var notesPath = GetSessionNotesFilePath(sessionId);
            if (string.IsNullOrEmpty(normalizedSection) || normalizedSection == "full")
            {
                var trimmed = (content ?? string.Empty).Replace("\r\n", "\n").Trim();
                if (trimmed.Length == 0)
                {
                    TryDeleteNotesFile(sessionId);
                    return string.Empty;
                }

                trimmed = FitNotes(trimmed);
                Directory.CreateDirectory(_sessionsDirectory);
                OfficeAiChat.Core.IO.AtomicFile.WriteAllText(notesPath, trimmed);
                return trimmed;
            }

            var current = File.Exists(notesPath) ? File.ReadAllText(notesPath, Encoding.UTF8) : string.Empty;
            if (string.IsNullOrWhiteSpace(current))
            {
                current = BuildDefaultNotesTemplate();
            }

            var updated = ApplySectionUpdate(current, normalizedSection, content ?? string.Empty, append: !replaceSection);
            updated = FitNotes(updated);

            Directory.CreateDirectory(_sessionsDirectory);
            OfficeAiChat.Core.IO.AtomicFile.WriteAllText(notesPath, updated);
            return updated;
        }
    }

    public static string BuildDefaultNotesTemplate() =>
        "## 1. Nguồn tài liệu & Mục tiêu\n" +
        "- (Chưa ghi)\n\n" +
        "## 2. Quy tắc & Chuẩn định dạng áp dụng\n" +
        "- (Chưa ghi)\n\n" +
        "## 3. Ràng buộc / Vùng không được sửa\n" +
        "- (Chưa ghi)\n\n" +
        "## 4. Tiến độ & Nhật ký điều chỉnh\n" +
        "- (Chưa ghi)";

    private static string ResolveNotesSectionHeader(string normalizedSection) => normalizedSection switch
    {
        "sources" => "## 1. Nguồn tài liệu & Mục tiêu",
        "rules" => "## 2. Quy tắc & Chuẩn định dạng áp dụng",
        "constraints" => "## 3. Ràng buộc / Vùng không được sửa",
        "changelog" or "append_changelog" => "## 4. Tiến độ & Nhật ký điều chỉnh",
        _ => throw new ArgumentException($"Mục ghi chú không hợp lệ: '{normalizedSection}'. Chọn full, sources, rules, constraints hoặc changelog.")
    };

    private const string ChangelogHeader = "## 4. Tiến độ & Nhật ký điều chỉnh";

    /// <summary>
    /// Keeps the notes within <see cref="MaxSessionNotesChars"/> without losing the newest facts: the turn log is
    /// capped to its latest entries and, when still too long, its oldest entries go first. Only then is the end cut.
    /// </summary>
    internal static string FitNotes(string markdown)
    {
        var lines = markdown.Replace("\r\n", "\n").Split('\n').ToList();
        var start = lines.FindIndex(l => l.Trim().Equals(ChangelogHeader, StringComparison.OrdinalIgnoreCase));
        if (start >= 0)
        {
            var end = lines.FindIndex(start + 1, l => l.TrimStart().StartsWith("## ", StringComparison.Ordinal));
            if (end < 0) end = lines.Count;
            var entries = Enumerable.Range(start + 1, end - start - 1)
                .Where(i => lines[i].TrimStart().StartsWith("- ", StringComparison.Ordinal) &&
                            !lines[i].Trim().Equals("- (Chưa ghi)", StringComparison.Ordinal))
                .ToList();
            var drop = new HashSet<int>(entries.Take(Math.Max(0, entries.Count - MaxChangelogEntries)));
            var length = lines.Where((_, i) => !drop.Contains(i)).Sum(l => l.Length + 1);
            foreach (var i in entries.Skip(drop.Count))
            {
                if (length <= MaxSessionNotesChars || i == entries[^1]) break;
                drop.Add(i);
                length -= lines[i].Length + 1;
            }

            if (drop.Count > 0)
            {
                lines = lines.Where((_, i) => !drop.Contains(i)).ToList();
            }
        }

        var result = string.Join('\n', lines).Trim();
        return result.Length > MaxSessionNotesChars ? result[..MaxSessionNotesChars].TrimEnd() : result;
    }

    private static string ApplySectionUpdate(string existingMarkdown, string normalizedSection, string bodyContent, bool append = false)
    {
        var header = ResolveNotesSectionHeader(normalizedSection);
        var cleanBody = bodyContent.Replace("\r\n", "\n").Trim();
        var isAppendLog = normalizedSection is "changelog" or "append_changelog";
        var isAppend = isAppendLog || append;
        if (isAppendLog && !string.IsNullOrEmpty(cleanBody))
        {
            var stamp = DateTimeOffset.Now.ToString("HH:mm dd/MM");
            cleanBody = cleanBody.StartsWith("- ", StringComparison.Ordinal)
                ? cleanBody
                : $"- [{stamp}] {cleanBody}";
        }

        var lines = existingMarkdown.Replace("\r\n", "\n").Split('\n').ToList();
        var startIdx = lines.FindIndex(l => l.Trim().Equals(header, StringComparison.OrdinalIgnoreCase));
        if (startIdx < 0)
        {
            var sb = new StringBuilder(existingMarkdown.TrimEnd());
            if (sb.Length > 0)
            {
                sb.AppendLine();
                sb.AppendLine();
            }

            sb.AppendLine(header);
            sb.Append(string.IsNullOrEmpty(cleanBody) ? "- (Chưa ghi)" : cleanBody);
            return sb.ToString();
        }

        var endIdx = lines.Count;
        for (var i = startIdx + 1; i < lines.Count; i++)
        {
            if (lines[i].TrimStart().StartsWith("## ", StringComparison.Ordinal))
            {
                endIdx = i;
                break;
            }
        }

        var existingBodyLines = lines
            .Skip(startIdx + 1)
            .Take(endIdx - startIdx - 1)
            .Where(l => !string.IsNullOrWhiteSpace(l) && !l.Trim().Equals("- (Chưa ghi)", StringComparison.Ordinal))
            .ToList();

        var newSectionLines = new List<string>();
        if (isAppend)
        {
            newSectionLines.AddRange(existingBodyLines);
            if (!string.IsNullOrEmpty(cleanBody))
            {
                newSectionLines.Add(cleanBody);
            }

            if (newSectionLines.Count == 0)
            {
                newSectionLines.Add("- (Chưa ghi)");
            }
        }
        else
        {
            newSectionLines.Add(string.IsNullOrEmpty(cleanBody) ? "- (Chưa ghi)" : cleanBody);
        }

        if (endIdx < lines.Count)
        {
            newSectionLines.Add(string.Empty);
        }

        lines.RemoveRange(startIdx + 1, endIdx - startIdx - 1);
        lines.InsertRange(startIdx + 1, newSectionLines);
        return string.Join('\n', lines).Trim();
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
