using System.Text.Json;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Full chat turns with the real agy CLI and a real Excel workbook (uses the user's agy login and quota).
/// Sessions are created in a temp folder and deleted afterwards, which also deletes their agy conversations.
/// Optional: --acf-folder=PATH copies the *.acf files of that folder to a temp folder and asks for one sheet per file.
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
        var conversationsDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".gemini", "antigravity-cli", "conversations");
        var before = ListConversations(conversationsDir);
        var cleanedUp = false;
        dynamic? wb = null;
        dynamic? store = null;
        var sessionIds = new List<string>();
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
                Console.WriteLine($"        AutoApplied={result.AutoApplied} Action={result.AppliedAction} Status={string.Join(" | ", statuses)}");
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
                    var copy = Path.Combine(sessionsDir, "acf");
                    Directory.CreateDirectory(copy);
                    var files = Directory.GetFiles(acfFolder, "*.acf");
                    foreach (var f in files)
                    {
                        File.Copy(f, Path.Combine(copy, Path.GetFileName(f)));
                    }

                    var sheetsBefore = (int)wb.Worksheets.Count;
                    dynamic ctrl = NewController();
                    ctrl.SetLinkedFolder(copy);
                    dynamic result = Send(ctrl, $"Thêm số liệu của {files.Length} file acf trong thư mục liên kết vào Excel. Mỗi file 1 sheet, tên sheet là tên file.");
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

            runner.Run("X03 Xóa phiên → xóa luôn hội thoại agy của phiên đó", () =>
            {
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
        }
    }

    private static HashSet<string> ListConversations(string dir) =>
        Directory.Exists(dir)
            ? Directory.GetFiles(dir, "*.db").Select(Path.GetFileNameWithoutExtension).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase)
            : [];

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
