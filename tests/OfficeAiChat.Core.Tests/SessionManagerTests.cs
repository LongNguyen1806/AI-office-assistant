using System.Runtime.InteropServices;
using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class SessionManagerTests : IDisposable
{
    private readonly string _tempDir;
    private readonly SessionManager _manager;

    public SessionManagerTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatTests_" + Guid.NewGuid().ToString("N"));
        _manager = new SessionManager(_tempDir, maxMessagesPerSession: 10);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    [Fact]
    public void GetOrCreateForDocument_ReusesExistingSessionForSameDocument()
    {
        var docPath = @"D:\Study\Test\Doc1.docx";
        var first = _manager.GetOrCreateForDocument(docPath, OfficeAppType.Word);
        first.AgyConversationId = "conv_001";
        first.Messages.Add(new ChatMessage("user", "Sửa đoạn 1", DateTimeOffset.UtcNow));
        _manager.SaveSession(first);

        var reloaded = _manager.GetOrCreateForDocument(docPath, OfficeAppType.Word);

        Assert.Equal(first.Id, reloaded.Id);
        Assert.Equal("conv_001", reloaded.AgyConversationId);
        Assert.Single(reloaded.Messages);
    }

    [Fact]
    public void DeleteSession_RemovesFileAndUpdatesIndex()
    {
        var session = _manager.CreateNewSession(@"D:\DocA.docx", OfficeAppType.Word);
        Assert.Single(_manager.ListSessions());

        var deleted = _manager.DeleteSession(session.Id);

        Assert.True(deleted);
        Assert.Empty(_manager.ListSessions());
        Assert.Equal(0, _manager.GetTotalStorageBytes());
    }

    [Fact]
    public void IndexCorruptedOrMissing_RebuildsAutomaticallyFromSessionFiles()
    {
        var s1 = _manager.CreateNewSession(@"D:\DocRebuild.docx", OfficeAppType.Word);
        s1.Messages.Add(new ChatMessage("user", "Test", DateTimeOffset.UtcNow));
        _manager.SaveSession(s1);

        var indexPath = Path.Combine(_tempDir, "index.json");
        File.Delete(indexPath);

        var listed = _manager.ListSessions();
        Assert.Single(listed);
        Assert.Equal(s1.Id, listed[0].Id);
        Assert.True(File.Exists(indexPath));
    }

    [Fact]
    public void SaveSession_CapsStoredMessagesToMaxLimit()
    {
        var session = _manager.CreateNewSession(@"D:\DocCap.docx", OfficeAppType.Word);
        for (var i = 0; i < 15; i++)
        {
            session.Messages.Add(new ChatMessage("user", $"Msg {i}", DateTimeOffset.UtcNow));
        }

        _manager.SaveSession(session);
        var loaded = _manager.LoadSession(session.Id);

        Assert.NotNull(loaded);
        Assert.Equal(10, loaded.Messages.Count);
        Assert.Equal("Msg 5", loaded.Messages[0].Content);
        Assert.Equal("Msg 14", loaded.Messages[^1].Content);
    }

    [Fact]
    public void ApplyRetentionPolicy_DeletesOldAndExcessSessions()
    {
        var s1 = _manager.CreateNewSession(@"D:\1.docx", OfficeAppType.Word);
        var s2 = _manager.CreateNewSession(@"D:\2.docx", OfficeAppType.Word);
        var s3 = _manager.CreateNewSession(@"D:\3.docx", OfficeAppType.Word);
        foreach (var s in new[] { s1, s2, s3 })
        {
            s.Messages.Add(new ChatMessage("user", "Xin chào", DateTimeOffset.UtcNow));
            _manager.SaveSession(s);
        }

        // Expire s1 in both session file and index by writing directly and rebuilding index
        var s1File = Path.Combine(_tempDir, $"{s1.Id}.json");
        var expiredTs = DateTimeOffset.UtcNow.AddDays(-40).ToString("O");
        var json = File.ReadAllText(s1File).Replace(s1.LastUpdatedAt.ToString("O"), expiredTs);
        File.WriteAllText(s1File, json);
        File.Delete(Path.Combine(_tempDir, "index.json"));

        var removed = _manager.ApplyRetentionPolicy(maxAgeDays: 30, maxSessionCount: 1);

        Assert.Equal(2, removed);
        Assert.Single(_manager.ListSessions());
    }

    [Fact]
    public void ApplyRetentionPolicy_EmptySessionsDoNotEvictRealHistory()
    {
        var real = _manager.CreateNewSession(@"D:\Real.docx", OfficeAppType.Word);
        real.Messages.Add(new ChatMessage("user", "Lịch sử thật", DateTimeOffset.UtcNow));
        _manager.SaveSession(real);

        // Opening the pane on many other files creates empty sessions afterwards (newer than the real one).
        for (var i = 0; i < 5; i++)
        {
            _manager.CreateNewSession($@"D:\Opened{i}.docx", OfficeAppType.Word);
        }

        var removed = _manager.ApplyRetentionPolicy(maxAgeDays: 30, maxSessionCount: 1);

        Assert.Equal(0, removed);
        Assert.NotNull(_manager.LoadSession(real.Id));
    }

    [Fact]
    public void GetOrCreateForDocument_UnsavedDocumentsWithDifferentIds_DoNotShareHistory()
    {
        var a = _manager.GetOrCreateForDocument("unsaved://Word/Document1/aaaa1111", OfficeAppType.Word);
        a.Messages.Add(new ChatMessage("user", "Bí mật của tài liệu A", DateTimeOffset.UtcNow));
        _manager.SaveSession(a);

        var b = _manager.GetOrCreateForDocument("unsaved://Word/Document1/bbbb2222", OfficeAppType.Word);

        Assert.NotEqual(a.Id, b.Id);
        Assert.Empty(b.Messages);
        Assert.Equal("unsaved://Word/Document1/aaaa1111", a.DocumentPath);
    }

    [Fact]
    public void SaveSession_LeavesNoTempFilesBehind()
    {
        var s = _manager.CreateNewSession(@"D:\Atomic.docx", OfficeAppType.Word);
        s.Messages.Add(new ChatMessage("user", "x", DateTimeOffset.UtcNow));
        _manager.SaveSession(s);

        Assert.Empty(Directory.GetFiles(_tempDir, "*.tmp"));
    }

    [Fact]
    public void DeleteSession_WithValidOfficeAgyConversationId_DeletesAgyFilesAndSqliteSummaryRow()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions_agy_del");
        var mockAgyRoot = Path.Combine(_tempDir, "mock_agy_del");
        Directory.CreateDirectory(mockAgyRoot);

        var officeConvId = Guid.NewGuid().ToString("D");
        var otherConvId = Guid.NewGuid().ToString("D");

        var dbPath = CreateMockSummariesDb(mockAgyRoot, [
            (officeConvId, string.Empty, "Bạn là trợ lý soạn thảo và tự động hóa Microsoft Office chuyên nghiệp (tiếng Việt)."),
            (otherConvId, "DemoBank Case Study", "Code Review For DemoBank Project")
        ]);

        var convDb = CreateMockConversationArtifacts(mockAgyRoot, officeConvId);
        var otherDb = CreateMockConversationArtifacts(mockAgyRoot, otherConvId);

        var manager = new SessionManager(sessionsDir, maxMessagesPerSession: 10, agyRootDirectories: [mockAgyRoot]);
        var session = manager.CreateNewSession(@"D:\OfficeDoc.docx", OfficeAppType.Word);
        session.AgyConversationId = officeConvId;
        manager.SaveSession(session);

        var deleted = manager.DeleteSession(session.Id);

        Assert.True(deleted);
        Assert.False(File.Exists(convDb.DbPath));
        Assert.False(Directory.Exists(convDb.BrainDir));
        Assert.False(File.Exists(convDb.AnnotationPath));
        Assert.False(File.Exists(convDb.LockPath));

        Assert.False(SummaryRowExists(dbPath, officeConvId));
        Assert.True(SummaryRowExists(dbPath, otherConvId));
        Assert.True(File.Exists(otherDb.DbPath));
        Assert.True(Directory.Exists(otherDb.BrainDir));
    }

    [Fact]
    public void DeleteSession_WithNonOfficeConversationInSqlite_RefusesToDeleteAgyData()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions_agy_guard");
        var mockAgyRoot = Path.Combine(_tempDir, "mock_agy_guard");
        Directory.CreateDirectory(mockAgyRoot);

        var otherConvId = Guid.NewGuid().ToString("D");
        var dbPath = CreateMockSummariesDb(mockAgyRoot, [
            (otherConvId, "DemoBank", "Code Review For DemoBank Project")
        ]);
        var otherArtifacts = CreateMockConversationArtifacts(mockAgyRoot, otherConvId);

        var manager = new SessionManager(sessionsDir, maxMessagesPerSession: 10, agyRootDirectories: [mockAgyRoot]);
        var session = manager.CreateNewSession(@"D:\DocGuard.docx", OfficeAppType.Word);
        session.AgyConversationId = otherConvId;
        manager.SaveSession(session);

        var deleted = manager.DeleteSession(session.Id);

        Assert.True(deleted);
        Assert.Empty(manager.ListSessions());
        Assert.True(SummaryRowExists(dbPath, otherConvId));
        Assert.True(File.Exists(otherArtifacts.DbPath));
        Assert.True(Directory.Exists(otherArtifacts.BrainDir));
        Assert.True(File.Exists(otherArtifacts.AnnotationPath));
        Assert.True(File.Exists(otherArtifacts.LockPath));
    }

    [Fact]
    public void DeleteSession_IdNamedIndex_DoesNotDeleteIndexJson()
    {
        var session = _manager.CreateNewSession(@"D:\DocIndex.docx", OfficeAppType.Word);
        var indexPath = Path.Combine(_tempDir, "index.json");
        Assert.True(File.Exists(indexPath));

        var deleted = _manager.DeleteSession("index");

        Assert.False(deleted);
        Assert.True(File.Exists(indexPath));
        Assert.Single(_manager.ListSessions());
        Assert.NotNull(_manager.LoadSession(session.Id));
    }

    [Fact]
    public void LoadSession_NullMessagesInJson_NormalizesToEmptyList()
    {
        var session = _manager.CreateNewSession(@"D:\DocNullMsg.docx", OfficeAppType.Word);
        var filePath = Path.Combine(_tempDir, $"{session.Id}.json");
        File.WriteAllText(filePath, """{"Id":"abc","DocumentPath":"D:\\DocNullMsg.docx","AppType":0,"Messages":null}""", Encoding.UTF8);

        var loaded = _manager.LoadSession(session.Id);

        Assert.NotNull(loaded);
        Assert.NotNull(loaded.Messages);
        Assert.Empty(loaded.Messages);
    }

    [Fact]
    public void DeleteSession_MissingSummaryRowInDb_RefusesToDeleteAgyArtifacts()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions_agy_missing");
        var mockAgyRoot = Path.Combine(_tempDir, "mock_agy_missing");
        Directory.CreateDirectory(mockAgyRoot);

        var unknownConvId = Guid.NewGuid().ToString("D");
        _ = CreateMockSummariesDb(mockAgyRoot, []);
        var artifacts = CreateMockConversationArtifacts(mockAgyRoot, unknownConvId);

        var manager = new SessionManager(sessionsDir, maxMessagesPerSession: 10, agyRootDirectories: [mockAgyRoot]);
        var session = manager.CreateNewSession(@"D:\DocMissing.docx", OfficeAppType.Word);
        session.AgyConversationId = unknownConvId;
        manager.SaveSession(session);

        var deleted = manager.DeleteSession(session.Id);

        Assert.True(deleted);
        Assert.True(File.Exists(artifacts.DbPath));
        Assert.True(Directory.Exists(artifacts.BrainDir));
    }

    private static (string DbPath, string BrainDir, string AnnotationPath, string LockPath) CreateMockConversationArtifacts(
        string agyRoot,
        string conversationId)
    {
        var conversationsDir = Path.Combine(agyRoot, "conversations");
        var brainDir = Path.Combine(agyRoot, "brain", conversationId);
        var annotationsDir = Path.Combine(agyRoot, "annotations");
        var presenceDir = Path.Combine(agyRoot, "presence");

        Directory.CreateDirectory(conversationsDir);
        Directory.CreateDirectory(brainDir);
        Directory.CreateDirectory(annotationsDir);
        Directory.CreateDirectory(presenceDir);

        var dbPath = Path.Combine(conversationsDir, $"{conversationId}.db");
        var annotationPath = Path.Combine(annotationsDir, $"{conversationId}.pbtxt");
        var lockPath = Path.Combine(presenceDir, $"{conversationId}.lock");

        File.WriteAllText(dbPath, "mock-db");
        File.WriteAllText(Path.Combine(brainDir, "log.txt"), "mock-log");
        File.WriteAllText(annotationPath, "mock-ann");
        File.WriteAllText(lockPath, string.Empty);

        return (dbPath, brainDir, annotationPath, lockPath);
    }

    [Fact]
    public void DeleteSession_PurgesOnlyOrphansThisStoreCreated_NeverOtherStoresUserOrRecentOnes()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions_orphans");
        var agyRoot = Path.Combine(_tempDir, "mock_agy_orphans");
        Directory.CreateDirectory(agyRoot);

        var orphanOld = Guid.NewGuid().ToString("D");     // add-in conversation nobody references -> purge
        var orphanNewMarker = Guid.NewGuid().ToString("D"); // same, started after rules moved to GEMINI.md -> purge
        var referenced = Guid.NewGuid().ToString("D");    // still used by a remaining session -> keep
        var orphanRecent = Guid.NewGuid().ToString("D");  // touched 1 min ago (turn may be running) -> keep
        var userOwn = Guid.NewGuid().ToString("D");       // user's own CLI chat -> never touched
        var otherStore = Guid.NewGuid().ToString("D");    // Office AI conversation of ANOTHER session store -> never touched
        var deletedSessionConv = Guid.NewGuid().ToString("D");

        const string officePrompt = "Bạn là trợ lý soạn thảo và tự động hóa Microsoft Office chuyên nghiệp (tiếng Việt).";
        const string markerPrompt = "[Office AI · Word] [YÊU CẦU NGƯỜI DÙNG] Tóm tắt";
        var old = DateTimeOffset.UtcNow.AddHours(-3).ToString("yyyy-MM-dd HH:mm:ss.fffffffzzz");
        var recent = DateTimeOffset.UtcNow.AddMinutes(-1).ToString("yyyy-MM-dd HH:mm:ss.fffffffzzz");
        var dbPath = Path.Combine(agyRoot, "conversation_summaries.db");
        Assert.Equal(0, TestSqlite.Open(Encoding.UTF8.GetBytes(dbPath + "\0"), out var db));
        try
        {
            TestSqlite.ExecSimple(db, "CREATE TABLE conversation_summaries (conversation_id TEXT PRIMARY KEY, title TEXT NOT NULL DEFAULT '', preview TEXT NOT NULL DEFAULT '', last_modified_time DATETIME NOT NULL);");
            TestSqlite.ExecSimple(db, "CREATE TABLE conversations_fts (conversation_id TEXT, title TEXT);");
            TestSqlite.ExecSimple(db, "CREATE TABLE conversation_parents (conversation_id TEXT PRIMARY KEY, parent_id TEXT NOT NULL);");
            foreach (var (id, preview, time) in new[]
                     {
                         (orphanOld, officePrompt, old), (orphanNewMarker, markerPrompt, old), (referenced, officePrompt, old), (orphanRecent, officePrompt, recent),
                         (userOwn, "Code review for my project", old), (deletedSessionConv, officePrompt, old),
                         (otherStore, markerPrompt, old)
                     })
            {
                TestSqlite.ExecSimple(db, $"INSERT INTO conversation_summaries VALUES ('{id}', '', '{preview}', '{time}');");
            }
        }
        finally
        {
            _ = TestSqlite.Close(db);
        }

        // Conversations this store created earlier but no session references any more (e.g. a stopped first turn).
        Directory.CreateDirectory(sessionsDir);
        File.WriteAllLines(Path.Combine(sessionsDir, SessionManager.LedgerFileName), [orphanOld, orphanNewMarker, orphanRecent]);

        var manager = new SessionManager(sessionsDir, maxMessagesPerSession: 10, agyRootDirectories: [agyRoot]);
        var keep = manager.CreateNewSession(@"D:\Keep.docx", OfficeAppType.Word);
        keep.AgyConversationId = referenced;
        manager.SaveSession(keep);
        var toDelete = manager.CreateNewSession(@"D:\Delete.docx", OfficeAppType.Word);
        toDelete.AgyConversationId = deletedSessionConv;
        manager.SaveSession(toDelete);

        manager.DeleteSession(toDelete.Id);

        Assert.False(SummaryRowExists(dbPath, deletedSessionConv));
        Assert.False(SummaryRowExists(dbPath, orphanOld));
        Assert.False(SummaryRowExists(dbPath, orphanNewMarker));
        Assert.True(SummaryRowExists(dbPath, referenced));
        Assert.True(SummaryRowExists(dbPath, orphanRecent));
        Assert.True(SummaryRowExists(dbPath, userOwn));
        Assert.True(SummaryRowExists(dbPath, otherStore));

        var ledger = File.ReadAllLines(Path.Combine(sessionsDir, SessionManager.LedgerFileName));
        Assert.DoesNotContain(deletedSessionConv, ledger);
        Assert.DoesNotContain(orphanOld, ledger);
        Assert.Contains(orphanRecent, ledger); // retried by a later cleanup
    }

    [Fact]
    public void DeleteSession_RemovesAcpConversationWithAiWrittenTitle_ButNeverAnUnlistedLookalike()
    {
        var sessionsDir = Path.Combine(_tempDir, "sessions_acp");
        var agyRoot = Path.Combine(_tempDir, "mock_agy_acp");
        Directory.CreateDirectory(agyRoot);
        var ours = Guid.NewGuid().ToString("D");
        var notOurs = Guid.NewGuid().ToString("D");
        var dbPath = CreateMockSummariesDb(agyRoot, [
            (ours, "Excel Cell Value Update", "Excel Cell Value Update"),     // ACP: agy writes its own title
            (notOurs, "Excel Cell Value Update", "Excel Cell Value Update")   // same look, but never created for this store
        ]);
        var oursFiles = CreateMockConversationArtifacts(agyRoot, ours);
        var otherFiles = CreateMockConversationArtifacts(agyRoot, notOurs);

        var manager = new SessionManager(sessionsDir, maxMessagesPerSession: 10, agyRootDirectories: [agyRoot]);
        var session = manager.CreateNewSession(@"D:\Book.xlsx", OfficeAppType.Excel);
        session.AgyConversationId = ours;
        manager.RecordCreatedAgyConversation(ours); // agy created it for this add-in
        manager.SaveSession(session);

        manager.DeleteSession(session.Id);

        Assert.False(SummaryRowExists(dbPath, ours));
        Assert.False(File.Exists(oursFiles.DbPath));
        Assert.True(SummaryRowExists(dbPath, notOurs));
        Assert.True(File.Exists(otherFiles.DbPath));
        Assert.False(manager.TryDeleteAgyConversation(notOurs), "direct delete still requires the Office AI signature");
    }

    private static string CreateMockSummariesDb(
        string agyRoot,
        IEnumerable<(string Id, string Title, string Preview)> rows)
    {
        var dbPath = Path.Combine(agyRoot, "conversation_summaries.db");
        Assert.Equal(0, TestSqlite.Open(Encoding.UTF8.GetBytes(dbPath + "\0"), out var db));
        try
        {
            TestSqlite.ExecSimple(db, "CREATE TABLE conversation_summaries (conversation_id TEXT PRIMARY KEY, title TEXT NOT NULL DEFAULT '', preview TEXT NOT NULL DEFAULT '');");
            TestSqlite.ExecSimple(db, "CREATE TABLE conversations_fts (conversation_id TEXT, title TEXT);");
            TestSqlite.ExecSimple(db, "CREATE TABLE conversation_parents (conversation_id TEXT PRIMARY KEY, parent_id TEXT NOT NULL);");

            foreach (var (id, title, preview) in rows)
            {
                TestSqlite.InsertSummary(db, id, title, preview);
                TestSqlite.InsertFtsAndParent(db, id, title);
            }
        }
        finally
        {
            _ = TestSqlite.Close(db);
        }

        return dbPath;
    }

    private static bool SummaryRowExists(string dbPath, string conversationId)
    {
        Assert.Equal(0, TestSqlite.Open(Encoding.UTF8.GetBytes(dbPath + "\0"), out var db));
        try
        {
            return TestSqlite.RowExists(db, conversationId);
        }
        finally
        {
            _ = TestSqlite.Close(db);
        }
    }

    private static class TestSqlite
    {
        private static readonly IntPtr Transient = new(-1);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_open", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Open(byte[] filename, out IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_close", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Close(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_prepare_v2", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        private static extern int PrepareV2(IntPtr db, byte[] sql, int nByte, out IntPtr stmt, IntPtr pzTail);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        private static extern int BindText(IntPtr stmt, int index, byte[] val, int n, IntPtr destructor);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_step", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        private static extern int Step(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_finalize", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        private static extern int Finalize(IntPtr stmt);

        internal static void ExecSimple(IntPtr db, string sql)
        {
            Assert.Equal(0, PrepareV2(db, Encoding.UTF8.GetBytes(sql + "\0"), -1, out var stmt, IntPtr.Zero));
            try
            {
                Assert.Equal(101, Step(stmt));
            }
            finally
            {
                _ = Finalize(stmt);
            }
        }

        internal static void InsertSummary(IntPtr db, string id, string title, string preview)
        {
            const string sql = "INSERT INTO conversation_summaries (conversation_id, title, preview) VALUES (?1, ?2, ?3);";
            Assert.Equal(0, PrepareV2(db, Encoding.UTF8.GetBytes(sql + "\0"), -1, out var stmt, IntPtr.Zero));
            try
            {
                var idB = Encoding.UTF8.GetBytes(id);
                var titleB = Encoding.UTF8.GetBytes(title);
                var prevB = Encoding.UTF8.GetBytes(preview);
                _ = BindText(stmt, 1, idB, idB.Length, Transient);
                _ = BindText(stmt, 2, titleB, titleB.Length, Transient);
                _ = BindText(stmt, 3, prevB, prevB.Length, Transient);
                Assert.Equal(101, Step(stmt));
            }
            finally
            {
                _ = Finalize(stmt);
            }
        }

        internal static void InsertFtsAndParent(IntPtr db, string id, string title)
        {
            var idB = Encoding.UTF8.GetBytes(id);
            var titleB = Encoding.UTF8.GetBytes(title);

            Assert.Equal(0, PrepareV2(db, Encoding.UTF8.GetBytes("INSERT INTO conversations_fts (conversation_id, title) VALUES (?1, ?2);\0"), -1, out var ftsStmt, IntPtr.Zero));
            try
            {
                _ = BindText(ftsStmt, 1, idB, idB.Length, Transient);
                _ = BindText(ftsStmt, 2, titleB, titleB.Length, Transient);
                Assert.Equal(101, Step(ftsStmt));
            }
            finally
            {
                _ = Finalize(ftsStmt);
            }

            Assert.Equal(0, PrepareV2(db, Encoding.UTF8.GetBytes("INSERT INTO conversation_parents (conversation_id, parent_id) VALUES (?1, ?1);\0"), -1, out var parStmt, IntPtr.Zero));
            try
            {
                _ = BindText(parStmt, 1, idB, idB.Length, Transient);
                Assert.Equal(101, Step(parStmt));
            }
            finally
            {
                _ = Finalize(parStmt);
            }
        }

        internal static bool RowExists(IntPtr db, string id)
        {
            const string sql = "SELECT 1 FROM conversation_summaries WHERE conversation_id = ?1;";
            Assert.Equal(0, PrepareV2(db, Encoding.UTF8.GetBytes(sql + "\0"), -1, out var stmt, IntPtr.Zero));
            try
            {
                var idB = Encoding.UTF8.GetBytes(id);
                _ = BindText(stmt, 1, idB, idB.Length, Transient);
                return Step(stmt) == 100;
            }
            finally
            {
                _ = Finalize(stmt);
            }
        }
    }
}
