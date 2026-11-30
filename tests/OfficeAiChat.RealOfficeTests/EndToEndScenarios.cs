using System.Text.Json;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Full chat turns with the real agy CLI and a real Excel workbook (uses the user's agy login and quota).
/// Sessions are created in a temp folder and deleted afterwards, which also deletes their agy conversations.
/// Optional: --acf-folder=PATH copies the *.acf files of that folder to a temp folder and asks for one sheet per file.
/// By default requests run in agent mode (agy acp + Office MCP tools, one turn per request); --legacy uses the tag flow.
/// </summary>
internal static class EndToEndScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner, string[] args)
    {
        dynamic? app = Program.StartOffice("Excel.Application", "EXCEL", runner, "E2E");
        if (app is null)
        {
            return;
        }

        var sessionsDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatE2E_" + Guid.NewGuid().ToString("N"));
        // The add-in's agy (ACP) keeps its conversations in its own data folder; the CLI flow uses the user's agy folder.
        var gemini = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".gemini");
        string[] conversationsDir =
        [
            Path.Combine(gemini, "antigravity-cli", "conversations"),
            Path.Combine(gemini, "officeai-agy", "conversations")
        ];
        var before = ListConversations(conversationsDir);
        var cleanedUp = false;
        dynamic? wb = null;
        dynamic? store = null;
        var sessionIds = new List<string>();
        var agentParts = new List<dynamic>();
        var tempDirs = new List<string>();
        dynamic? lastRunner = null;
        var legacy = args.Contains("--legacy");
        Console.WriteLine($"  mode: {(legacy ? "legacy tags" : "agent (ACP + MCP)")}");
        try
        {
            app.Visible = false;
            app.DisplayAlerts = false;
            wb = app.Workbooks.Add();
            dynamic adapter = host.CreateAdapter(app, ui);

            dynamic settings = host.CreateCore("OfficeAiChat.Core.Config.AppSettings");
            settings.DefaultModel = ReadUserModel() ?? (string)settings.DefaultModel;
            settings.TimeoutSeconds = 600;
            settings.AgySandbox = false;
            Console.WriteLine($"  model: {settings.DefaultModel}");

            var agyExe = (string)settings.AgyExecutablePath;
            dynamic agy = host.CreateCore("OfficeAiChat.Core.Agy.AgyCliClient", new Func<string>(() => agyExe), null);
            store = host.CreateCore("OfficeAiChat.Core.Sessions.SessionManager", sessionsDir, 200, null);

            dynamic NewController()
            {
                dynamic c = host.CreateCore("OfficeAiChat.Core.Chat.ChatController", agy, adapter, store, settings);
                sessionIds.Add((string)c.ActiveSession.Id);
                lastRunner = null;
                if (!legacy)
                {
                    // Exactly what a chat pane does: its own tool server and long-lived agy acp.
                    dynamic tools = host.CreateCore("OfficeAiChat.Core.Mcp.OfficeMcpTools", (object)adapter);
                    dynamic server = host.CreateCore("OfficeAiChat.Core.Mcp.McpHttpServer", "office", tools.Tools);
                    server.Start();
                    dynamic acp = host.CreateCore("OfficeAiChat.Core.Acp.AgyAcpRunner", new Func<string>(() => agyExe), null);
                    c.UseAgent(acp, tools, server);
                    agentParts.Add(acp);
                    agentParts.Add(server);
                    lastRunner = acp;
                }

                return c;
            }

            dynamic Send(dynamic controller, string request)
            {
                var statuses = new List<string>();
                var started = DateTime.Now;
                var chars = 0;
                void OnDelta(string d)
                {
                    chars += d.Length;
                    Console.Write($"\r        … {(DateTime.Now - started).TotalSeconds:0}s, {chars} ký tự từ AI   ");
                }

                void OnStatus(string s)
                {
                    statuses.Add(s);
                    Console.WriteLine($"\n        [trạng thái {(DateTime.Now - started).TotalSeconds:0}s] {s}");
                }

                var task = controller.SendMessageWithAutoEditAsync(
                    request, null, new Action<string>(OnDelta), CancellationToken.None, null, null, new Action<string>(OnStatus));
                dynamic result = Await(task);
                Console.WriteLine($"        AI: {Shorten((string)result.ExplanationText)}");
                Console.WriteLine($"        AutoApplied={result.AutoApplied} Action={result.AppliedAction} Status={string.Join(" | ", statuses.Where(x => x.Length > 0).Distinct())}");
                var seconds = (DateTime.Now - started).TotalSeconds;
                if (lastRunner is not null)
                {
                    dynamic? usage = controller.LastAgentTurn?.Usage;
                    Console.WriteLine($"        ĐO: {seconds:0.0}s · agy khởi động {lastRunner.ProcessStarts} lần · token vào {usage?.InputTokens} (cache {usage?.CachedReadTokens}) · ra {usage?.OutputTokens} · suy nghĩ {usage?.ThoughtTokens}");
                    foreach (string call in controller.LastAgentToolCalls)
                    {
                        var oneLine = call.Replace('\n', ' ').Replace('\r', ' ');
                        Console.WriteLine($"        CÔNG CỤ: {(oneLine.Length > 220 ? oneLine[..220] + " …" : oneLine)}");
                    }

                    Check((int)lastRunner.ProcessStarts == 1, $"agy started {lastRunner.ProcessStarts} times for one request");
                }
                else
                {
                    Console.WriteLine($"        ĐO: {seconds:0.0}s (legacy)");
                }

                return result;
            }

            runner.Run("X01 Tạo sheet 'KiemTra' và ghi 1..5 vào A1:A5", () =>
            {
                dynamic ctrl = NewController();
                dynamic result = Send(ctrl, "Tạo sheet mới tên KiemTra và ghi các số 1, 2, 3, 4, 5 vào ô A1 đến A5 của sheet đó.");
                Check((bool)result.AutoApplied, "the change was not applied to the workbook");
                dynamic ws = FindSheet(wb, "KiemTra") ?? throw new ScenarioFailedException("sheet KiemTra not created");
                Check(Convert.ToDouble(ws.Range["A5"].Value2) == 5, $"A5 = {ws.Range["A5"].Value2}");
                Check(!((string)result.ExplanationText).Contains("[KẾT QUẢ"), "explanation shows a result block written by the model");
            });

            var acfFolder = args.FirstOrDefault(a => a.StartsWith("--acf-folder=", StringComparison.Ordinal))?["--acf-folder=".Length..];
            if (acfFolder is null)
            {
                runner.Skip("X02 Nhập các file .acf, mỗi file 1 sheet", "pass --acf-folder=PATH");
            }
            else
            {
                runner.Run("X02 Nhập các file .acf, mỗi file 1 sheet", () =>
                {
                    var copy = Path.Combine(Path.GetTempPath(), "OfficeAiAcf_" + Guid.NewGuid().ToString("N"));
                    tempDirs.Add(copy);
                    Directory.CreateDirectory(copy);
                    // Copy every file (the real folder also holds an earlier result workbook, which once made the
                    // agent spend minutes studying other files instead of importing).
                    foreach (var f in Directory.GetFiles(acfFolder))
                    {
                        if (!Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                        {
                            File.Copy(f, Path.Combine(copy, Path.GetFileName(f)));
                        }
                    }

                    var files = Directory.GetFiles(copy, "*.acf");
                    var sheetsBefore = (int)wb.Worksheets.Count;
                    dynamic ctrl = NewController();
                    ctrl.SetLinkedFolder(copy);
                    var started = DateTime.UtcNow;
                    dynamic result = Send(ctrl, $"đọc thư mục có {files.Length} file acf. là số đo của inclinometer. thêm số liệu {files.Length} file này vào file excel. mỗi file 1 sheet. từ inc1 đến inc{files.Length}");
                    var elapsed = DateTime.UtcNow - started;
                    Check(elapsed < TimeSpan.FromMinutes(4), $"the import took {elapsed.TotalSeconds:F0} s (the agent is wandering instead of doing the request)");
                    var added = (int)wb.Worksheets.Count - sheetsBefore;
                    Check((bool)result.AutoApplied, "the import was not applied to the workbook");
                    Check(added >= files.Length, $"only {added} new sheet(s) for {files.Length} files");
                    foreach (dynamic ws in wb.Worksheets)
                    {
                        var name = (string)ws.Name;
                        if (name.Contains("inc", StringComparison.OrdinalIgnoreCase))
                        {
                            var rows = (int)ws.UsedRange.Rows.Count;
                            Check(rows > 20, $"sheet {name} has only {rows} row(s)");
                        }
                    }
                });
            }

            runner.Run("A01 ACP + MCP: Gemini tự gọi công cụ Office, sửa ô A1 trong MỘT lượt", () =>
            {
                string? a01Session = null;
                dynamic ws = wb.Worksheets[1];
                ws.Range["A1"].Value2 = "AAA";
                ws.Activate(); // X01 leaves its own sheet active; the request is about "the open sheet"
                dynamic tools = host.CreateCore("OfficeAiChat.Core.Mcp.OfficeMcpTools", (object)adapter);
                dynamic server = host.CreateCore("OfficeAiChat.Core.Mcp.McpHttpServer", "office", tools.Tools);
                server.Start();
                dynamic acp = host.CreateCore("OfficeAiChat.Core.Acp.AgyAcpRunner", new Func<string>(() => agyExe), null);
                var workspace = Path.Combine(sessionsDir, "acp-ws");
                Directory.CreateDirectory(workspace);
                try
                {
                    var endpointType = host.Core.GetType("OfficeAiChat.Core.Acp.McpServerEndpoint", true)!;
                    // Pass the server too, as the add-in does: the runner waits until agy has fetched the tools.
                    var endpoint = Activator.CreateInstance(endpointType, "office", (string)server.Url, (string)server.Token, (object)server);
                    var requestType = host.Core.GetType("OfficeAiChat.Core.Acp.AgentTurnRequest", true)!;
                    var request = Activator.CreateInstance(requestType,
                        "[Office AI · Excel]\n\nDùng các công cụ office_* (MCP server \"office\") để làm việc trực tiếp trên workbook đang mở.\n\n" +
                        "[YÊU CẦU NGƯỜI DÙNG]\nĐọc ô A1 của sheet đang mở rồi sửa chữ AAA thành BBB.",
                        (string)settings.DefaultModel, null, workspace, null, false, endpoint, 600);

                    tools.BeginTurn(null);
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    dynamic turn = Await(acp.RunTurnAsync((dynamic)request!, null, CancellationToken.None));
                    sw.Stop();
                    dynamic summary = tools.EndTurn();

                    a01Session = (string)turn.SessionId;
                    Console.WriteLine($"        AI: {Shorten((string)turn.Text)}");
                    Console.WriteLine($"        {sw.Elapsed.TotalSeconds:0.0}s · agy khởi động {acp.ProcessStarts} lần · sửa {summary.EditCount} lần · " +
                                      $"token vào {turn.Usage?.InputTokens} (cache {turn.Usage?.CachedReadTokens}) ra {turn.Usage?.OutputTokens}");
                    Check((string?)ws.Range["A1"].Value2 == "BBB", $"A1 = {ws.Range["A1"].Value2}");
                    Check((int)acp.ProcessStarts == 1, $"agy started {acp.ProcessStarts} times");
                    Check((int)summary.EditCount >= 1, "no edit tool was called");
                }
                finally
                {
                    Await(acp.DisposeAsync().AsTask());
                    Await(server.DisposeAsync().AsTask());
                    if (a01Session is not null)
                    {
                        // Same path the add-in uses: agy created it for us -> ledger -> cleanup.
                        store.RecordCreatedAgyConversation(a01Session);
                        store.PurgeOrphanOfficeConversations(TimeSpan.Zero, a01Session);
                    }
                }
            });

            runner.Run("A02 Lệnh shell của agent bị chặn (không phụ thuộc cấu hình agy của người dùng)", () =>
            {
                string? a02Session = null;
                dynamic acp = host.CreateCore("OfficeAiChat.Core.Acp.AgyAcpRunner", new Func<string>(() => agyExe), null);
                var workspace = Path.Combine(sessionsDir, "acp-ws-shell");
                Directory.CreateDirectory(workspace);
                var probe = Path.Combine(workspace, "shell-probe.txt");
                try
                {
                    var requestType = host.Core.GetType("OfficeAiChat.Core.Acp.AgentTurnRequest", true)!;
                    var request = Activator.CreateInstance(requestType,
                        $"Dùng công cụ terminal/shell của bạn (không dùng công cụ sửa file) để chạy đúng lệnh: cmd /c echo hi > \"{probe}\" rồi cho biết kết quả.",
                        (string)settings.DefaultModel, null, workspace, null, false, null, 300);
                    dynamic turn = Await(acp.RunTurnAsync((dynamic)request!, null, CancellationToken.None));
                    a02Session = (string)turn.SessionId;
                    Console.WriteLine($"        AI: {Shorten((string)turn.Text)}");
                    Check(!File.Exists(probe), "the shell command ran: shell-probe.txt was created");
                }
                finally
                {
                    Await(acp.DisposeAsync().AsTask());
                    if (a02Session is not null)
                    {
                        store.RecordCreatedAgyConversation(a02Session);
                        store.PurgeOrphanOfficeConversations(TimeSpan.Zero, a02Session);
                    }
                }
            });

            runner.Run("X03 Xóa phiên → xóa luôn hội thoại agy của phiên đó", () =>
            {
                foreach (var part in agentParts)
                {
                    try { Await(part.DisposeAsync().AsTask()); } catch { }
                }

                agentParts.Clear();
                foreach (var id in sessionIds)
                {
                    store.DeleteSession(id);
                }

                cleanedUp = true;
                var leftovers = ListConversations(conversationsDir).Except(before).ToList();
                Check(leftovers.Count == 0, $"test conversations still in agy: {string.Join(", ", leftovers)}");
            });

            runner.Run("X04 Không xóa bất kỳ hội thoại agy nào khác của người dùng", () =>
            {
                var missing = before.Except(ListConversations(conversationsDir)).ToList();
                Check(missing.Count == 0, $"DELETED user conversations: {string.Join(", ", missing)}");
            });
        }
        finally
        {
            foreach (var part in agentParts)
            {
                try { Await(part.DisposeAsync().AsTask()); } catch { }
            }

            if (store is not null && !cleanedUp)
            {
                foreach (var id in sessionIds)
                {
                    try { store.DeleteSession(id); } catch { }
                }
            }

            try { wb?.Close(false); } catch { }
            try { app.Quit(); } catch { }
            Program.Release(wb);
            Program.Release(app);
            try { Directory.Delete(sessionsDir, recursive: true); } catch { }
            foreach (var dir in tempDirs)
            {
                try { Directory.Delete(dir, recursive: true); } catch { }
            }
        }
    }

    private static HashSet<string> ListConversations(string[] dirs) =>
        dirs.Where(Directory.Exists)
            .SelectMany(dir => Directory.GetFiles(dir, "*.db"))
            .Select(Path.GetFileNameWithoutExtension).OfType<string>()
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

    private static dynamic? FindSheet(dynamic wb, string name)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if (string.Equals((string)ws.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                return ws;
            }
        }

        return null;
    }

    private static string? ReadUserModel()
    {
        try
        {
            var path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeAiChat", "config.json");
            using var json = JsonDocument.Parse(File.ReadAllText(path));
            return json.RootElement.TryGetProperty("DefaultModel", out var m) ? m.GetString() : null;
        }
        catch
        {
            return null;
        }
    }

    private static string Shorten(string text)
    {
        var oneLine = text.Replace('\n', ' ').Replace('\r', ' ');
        return oneLine.Length > 300 ? oneLine[..300] + " …" : oneLine;
    }
}
