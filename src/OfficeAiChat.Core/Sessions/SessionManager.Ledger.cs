using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Sessions;

public sealed partial class SessionManager
{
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
}
