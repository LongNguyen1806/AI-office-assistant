using System.Diagnostics;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

internal static class ExcelScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Excel.Application", "EXCEL", runner, "Excel");
        if (app is null)
        {
            return;
        }

        dynamic? wb = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = false;
            wb = app.Workbooks.Add();
            dynamic sheet = wb.Worksheets[1];
            dynamic adapter = host.CreateAdapter(app, ui);

            runner.Run("E01 Đọc ngữ cảnh workbook", () =>
            {
                string ctx = Await(adapter.GetDocumentContextAsync(null));
                Check(ctx.Contains((string)sheet.Name), $"context does not mention the sheet: {ctx}");
            });

            runner.Run("E02 Query đơn giản (không vòng lặp)", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeQueryAsync("Print(doc.Name);", null)), "query");
                Check(output.Contains((string)wb.Name), $"unexpected output: {output}");
            });

            runner.Run("E03 Query có vòng lặp foreach (lớp bảo vệ __ai_guard)", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeQueryAsync(
                    "var names = new List<string>(); foreach (dynamic ws in doc.Worksheets) { names.Add((string)ws.Name); } Print(string.Join(\",\", names));",
                    null)), "query with loop");
                Check(output.Contains((string)sheet.Name), $"unexpected output: {output}");
            });

            runner.Run("E04 Script ghi 10 ô bằng vòng lặp + định dạng", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic sh = doc.ActiveSheet; for (int r = 1; r <= 10; r++) { sh.Cells[r, 1].Value2 = r * 2; } sh.Range[\"A1:A10\"].Font.Bold = true; Highlight(sh.Range[\"A1:A10\"]);",
                    null)), "script");
                Check(Convert.ToDouble(sheet.Cells[10, 1].Value2) == 20, $"A10 = {sheet.Cells[10, 1].Value2}");
                Check((bool)sheet.Range["A1"].Font.Bold, "A1 not bold");
            });

            runner.Run("E05 Hoàn tác script E04", () =>
            {
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone, "UndoLastActionAsync returned false");
                Check(sheet.Cells[10, 1].Value2 is null, $"A10 still = {sheet.Cells[10, 1].Value2}");
                Check(!(bool)sheet.Range["A1"].Font.Bold, "A1 still bold");
            });

            runner.Run("E06 Script tạo sheet mới + ghi mảng 2D + Table", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"DuLieu\", true);" +
                    "var data = new object[4, 3] { { \"Depth\", \"A0\", \"B0\" }, { 0.5, -9.86, -9.55 }, { 1.0, -10.07, -9.60 }, { 1.5, -10.62, -9.60 } };" +
                    "xl.WriteValues(ws.Range[\"A1\"], data);" +
                    "dynamic lo = ws.ListObjects.Add(1, ws.Range[\"A1:C4\"], Type.Missing, 1); lo.Name = \"tblDuLieu\";",
                    null)), "script");
                dynamic ws = wb.Worksheets["DuLieu"];
                Check(Convert.ToDouble(ws.Range["B3"].Value2) == -10.07, $"B3 = {ws.Range["B3"].Value2}");
                Check((int)ws.ListObjects.Count == 1, "table not created");
            });

            runner.Run("E07 Hoàn tác E06 xóa sheet mới", () =>
            {
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone, "UndoLastActionAsync returned false");
                var names = new List<string>();
                foreach (dynamic ws in wb.Worksheets) { names.Add((string)ws.Name); }
                Check(!names.Contains("DuLieu"), $"sheet DuLieu still exists: {string.Join(",", names)}");
            });

            runner.Run("E08 Script lỗi giữa chừng → báo lỗi, không để lại thay đổi", () =>
            {
                var error = Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic sh = doc.ActiveSheet; sh.Range[\"B1\"].Value2 = \"tam\"; throw new Exception(\"loi co y\");",
                    null)), "failing script");
                Check(error.Contains("loi co y"), $"error does not carry the cause: {error}");
                Check(sheet.Range["B1"].Value2 is null, $"B1 left changed: {sheet.Range["B1"].Value2}");
            });

            runner.Run("E09 Chặn công thức nguy hiểm (WEBSERVICE)", () =>
            {
                Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic sh = doc.ActiveSheet; sh.Range[\"C1\"].Formula = \"=WEBSERVICE(\\\"http://example.com\\\")\";",
                    null)), "dangerous formula");
                Check(string.IsNullOrEmpty(Convert.ToString(sheet.Range["C1"].Formula)), $"C1 = {sheet.Range["C1"].Formula}");
            });

            runner.Run("E10 Query không được phép ghi (chỉ đọc)", () =>
            {
                Rejected(Await(adapter.ExecuteOfficeQueryAsync("dynamic sh = doc.ActiveSheet; sh.Range[\"D1\"].Value2 = 5;", null)), "writing query");
                Check(sheet.Range["D1"].Value2 is null, "D1 was written by a query");
            });

            runner.Run("E11 xl.QuerySql đọc dữ liệu", () =>
            {
                sheet.Range["F1:G4"].Value2 = new object[,] { { "Ten", "Diem" }, { "An", 7 }, { "Binh", 9 }, { "Chi", 5 } };
                var output = Ok(Await(adapter.ExecuteOfficeQueryAsync(
                    "Print(xl.QuerySql(\"SELECT COUNT(*) AS n, MAX(Diem) AS m FROM data\", doc.ActiveSheet.Range[\"F1:G4\"]));", null)), "QuerySql");
                Check(output.Contains('3') && output.Contains('9'), $"unexpected QuerySql output: {output}");
                sheet.Range["F1:G4"].ClearContents();
            });

            runner.Run("E12 Ghim vùng chọn → thay thế → hoàn tác", () =>
            {
                sheet.Range["H1"].Value2 = "cu";
                sheet.Activate();
                sheet.Range["H1"].Select();
                dynamic pin = Await(adapter.CaptureCurrentSelectionAsync());
                Check(pin is not null, "nothing pinned");
                bool replaced = Await(adapter.ReplacePinnedSelectionAsync((string)pin!.PinId, "moi"));
                Check(replaced, "replace returned false");
                Check((string)sheet.Range["H1"].Value2 == "moi", $"H1 = {sheet.Range["H1"].Value2}");
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone && (string)sheet.Range["H1"].Value2 == "cu", $"after undo H1 = {sheet.Range["H1"].Value2}");
                Await(adapter.ReleasePinAsync((string)pin.PinId));
            });

            runner.Run("E14 Hai workbook mở cùng lúc: pane gắn workbook A chỉ sửa A", () =>
            {
                dynamic wbB = app.Workbooks.Add();
                try
                {
                    dynamic boundAdapter = host.CreateAdapter(app, ui, wb.Windows[1]);
                    wbB.Activate(); // the user is now looking at B
                    Ok(Await(boundAdapter.ExecuteOfficeScriptAsync("doc.ActiveSheet.Range[\"J1\"].Value2 = \"cua A\";", null)), "script on bound window");
                    Check((string?)wb.ActiveSheet.Range["J1"].Value2 == "cua A", "workbook A was not edited");
                    Check(wbB.ActiveSheet.Range["J1"].Value2 is null, "workbook B was edited");
                    bool undone = Await(boundAdapter.UndoLastActionAsync());
                    Check(undone && wb.ActiveSheet.Range["J1"].Value2 is null, "undo on A failed");
                }
                finally
                {
                    wbB.Close(false);
                }
            });

            runner.Run("E15 Workbook ẩn của Hoàn tác không thành workbook đang mở, không lộ trong ngữ cảnh", () =>
            {
                wb.Activate();
                Ok(Await(adapter.ExecuteOfficeScriptAsync("doc.ActiveSheet.Range[\"K1\"].Value2 = 1;", null)), "script");
                Check((string)app.ActiveWorkbook.Name == (string)wb.Name, $"active workbook became {app.ActiveWorkbook.Name}");
                string ctx = Await(adapter.GetDocumentContextAsync(null));
                foreach (dynamic other in app.Workbooks)
                {
                    if ((string)other.Name != (string)wb.Name)
                    {
                        Check(!(bool)other.Windows[1].Visible, $"extra workbook {other.Name} is visible");
                        Check(!ctx.Contains((string)other.Name), $"context mentions hidden workbook {other.Name}");
                    }
                }

                Await(adapter.UndoLastActionAsync());
            });

            runner.Run("E16 Chặn kết nối dữ liệu Internet lưu trong file (QueryTables URL;)", () =>
            {
                Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic sh = doc.ActiveSheet; sh.QueryTables.Add(\"URL;https://example.com\", sh.Range[\"M1\"]);", null)), "web query");
                Check((int)sheet.QueryTables.Count == 0, "a web query table was added");
            });

            runner.Run("E17 Cho phép nhập file văn bản cục bộ (QueryTables TEXT;)", () =>
            {
                var csv = Path.Combine(Path.GetTempPath(), "officeai_" + Guid.NewGuid().ToString("N") + ".acf");
                File.WriteAllText(csv, "Depth,A0,B0\r\n0.5,-9.86,-9.55\r\n1.0,-10.07,-9.60\r\n");
                try
                {
                    Ok(Await(adapter.ExecuteOfficeScriptAsync(
                        "dynamic ws = xl.GetOrCreateSheet(\"NhapFile\", true);" +
                        $"dynamic qt = ws.QueryTables.Add(\"TEXT;{csv.Replace("\\", "\\\\")}\", ws.Range[\"A1\"]);" +
                        "qt.TextFileParseType = 1; qt.TextFileCommaDelimiter = true; qt.Refresh(false); qt.Delete();",
                        null)), "local text import");
                    dynamic ws = wb.Worksheets["NhapFile"];
                    Check(Convert.ToDouble(ws.Range["B3"].Value2) == -10.07, $"B3 = {ws.Range["B3"].Value2}");
                    Await(adapter.UndoLastActionAsync());
                }
                finally
                {
                    File.Delete(csv);
                }
            });

            runner.Run("E18 Script nhập file từ thư mục liên kết bằng ReadLinkedFile, chặn file ngoài thư mục", () =>
            {
                var linked = Path.Combine(Path.GetTempPath(), "officeai_linked_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(linked);
                File.WriteAllText(Path.Combine(linked, "inc01.acf"), "Depth,A0,B0\r\n0.5,-9.86,-9.55\r\n1.0,-10.07,-9.60\r\n");
                try
                {
                    adapter.LinkedFolder = linked;
                    Ok(Await(adapter.ExecuteOfficeScriptAsync(
                        "dynamic ws = xl.GetOrCreateSheet(\"inc01\", true);" +
                        "var lines = ReadLinkedFile(\"inc01.acf\").Split(new[] { \"\\r\\n\", \"\\n\" }, StringSplitOptions.RemoveEmptyEntries);" +
                        "var data = new object[lines.Length, 3];" +
                        "for (int r = 0; r < lines.Length; r++) { var p = lines[r].Split(','); for (int c = 0; c < 3; c++) { data[r, c] = double.TryParse(p[c], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var d) ? d : p[c]; } }" +
                        "xl.WriteValues(ws.Range[\"A1\"], data); Print(lines.Length + \" dòng\");",
                        null)), "import via ReadLinkedFile");
                    dynamic ws = wb.Worksheets["inc01"];
                    Check(Convert.ToDouble(ws.Range["B3"].Value2) == -10.07, $"B3 = {ws.Range["B3"].Value2}");
                    Rejected(Await(adapter.ExecuteOfficeScriptAsync("Print(ReadLinkedFile(@\"C:\\Windows\\win.ini\"));", null)), "read outside linked folder");
                    Await(adapter.UndoLastActionAsync());
                }
                finally
                {
                    adapter.LinkedFolder = null;
                    Directory.Delete(linked, recursive: true);
                }
            });

            runner.Run("E13 Vòng lặp vô hạn trong query bị dừng theo thời hạn", () =>
            {
                var sw = Stopwatch.StartNew();
                var error = Rejected(Await(adapter.ExecuteOfficeQueryAsync("int i = 0; while (true) { i++; }", null)), "infinite loop");
                Check(sw.Elapsed < TimeSpan.FromSeconds(45), $"took {sw.Elapsed}");
                Check(error.Contains("thời gian", StringComparison.OrdinalIgnoreCase) || error.Contains("Timeout", StringComparison.OrdinalIgnoreCase), $"unexpected error: {error}");
            });
        }
        finally
        {
            try { wb?.Close(false); } catch { }
            try { app.Quit(); } catch { }
            Program.Release(wb);
            Program.Release(app);
        }
    }
}
