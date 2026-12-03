using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Sessions;

public sealed partial class SessionManager
{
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
}
