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

            runner.Run("E01b xl.WriteFormulas nhiều ô: ô phải là công thức đã tính, không phải chữ", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"FormulaProbe\", true);" +
                    "object[,] data = new object[,] { { \"Mua\", \"Ban\" }, { 25650.00, 26030.00 }, { 27912.39, 29090.88 }, { 157.83, 167.01 } };" +
                    "xl.WriteValues(ws.Range[\"E4\"], data);" +
                    "ws.Range[\"G4\"].Value2 = \"Chenh lech\";" +
                    "string[,] f = new string[3, 1]; for (int i = 0; i < 3; i++) { int r = 5 + i; f[i, 0] = $\"=F{r}-E{r}\"; }" +
                    "xl.WriteFormulas(ws.Range[\"G5\"], f);" +
                    "ws.Range[\"E5:G7\"].NumberFormat = \"#,##0.00\";" +
                    "dynamic g = ws.Range[\"G5\"];" +
                    "Print($\"HasFormula={g.HasFormula} Formula={g.Formula} Value2={g.Value2} NumberFormat={g.NumberFormat} Text={g.Text}\");",
                    null)), "script");
                dynamic probe = wb.Worksheets["FormulaProbe"];
                dynamic g5 = probe.Range["G5"];
                object? v = g5.Value2;
                Check(v is double, $"G5 is not a calculated number: {output}");
                Check(Math.Abs(Convert.ToDouble(v) - 380.0) < 0.001, $"G5 = {v}: {output}");
                Check((bool)g5.HasFormula, $"G5 has no formula: {output}");
                app.DisplayAlerts = false;
                probe.Delete();
                sheet.Activate(); // later scenarios use the active sheet
            });

            runner.Run("E01c Một cửa sổ = một khung chat: cùng cửa sổ hỏi nhiều lần vẫn là một; workbook khác là cửa sổ khác", () =>
            {
                // Excel returns a new COM object for the same window on every call: COM identity said "different"
                // and every ribbon click opened another pane. The add-in matches windows by handle.
                // (Application.Windows[1] is the first window in Excel's list, e.g. the hidden Undo workbook: not compared.)
                object a = app.ActiveWindow, b = app.ActiveWindow, c = wb.Windows[1];
                Check(host.IsSameWindow(a, b) && host.IsSameWindow(a, c),
                    $"same Excel window not recognised: handles {host.WindowHandle(a)}/{host.WindowHandle(b)}/{host.WindowHandle(c)}");
                dynamic other = app.Workbooks.Add();
                try
                {
                    Check(!host.IsSameWindow(c, (object)other.Windows[1]), "two workbooks taken for one window");
                }
                finally
                {
                    other.Close(false);
                    wb.Activate();
                }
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

            // ---- Toolkit audit regressions (each was a confirmed bug) ----
            void Cleanup(params string[] names)
            {
                app.DisplayAlerts = false;
                foreach (var n in names)
                {
                    try { wb.Worksheets[n].Delete(); } catch { }
                }

                sheet.Activate();
            }

            runner.Run("E20 xl.WriteValues mảng string[,]: công thức thành công thức, số thành số", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"T20\", true);" +
                    "string[,] s = new string[,] { { \"=1+1\", \"12.5\", \"USD\" } };" +
                    "xl.WriteValues(ws.Range[\"A1\"], s);", null)), "script");
                dynamic ws = wb.Worksheets["T20"];
                Check((bool)ws.Range["A1"].HasFormula && Convert.ToDouble(ws.Range["A1"].Value2) == 2, $"A1 = {ws.Range["A1"].Value2}");
                Check(ws.Range["B1"].Value2 is double, $"B1 is text: {ws.Range["B1"].Value2}");
                Check((string)ws.Range["C1"].Value2 == "USD", "C1");
                Cleanup("T20");
            });

            runner.Run("E21 QuerySql/InspectSchema: bảng có tiêu đề lớn, dòng nguồn và ghi chú cuối", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"T21\", true);" +
                    "ws.Range[\"A1\"].Value2 = \"BANG TY GIA\"; ws.Range[\"A1:D1\"].Merge();" +
                    "ws.Range[\"A2\"].Value2 = \"Nguon: VCB | Ngay 29/11\"; ws.Range[\"A2:D2\"].Merge();" +
                    "object[,] d = new object[,] { { \"STT\", \"Ma\", \"Mua\", \"Ban\" }, { 1, \"USD\", 25650.0, 26030.0 }, { 2, \"EUR\", 27912.39, 29090.88 }, { 3, \"JPY\", 157.83, 167.01 } };" +
                    "xl.WriteValues(ws.Range[\"A4\"], d);" +
                    "ws.Range[\"A9\"].Value2 = \"Luu y: ty gia tham khao\";" +
                    "Print(xl.QuerySql(\"SELECT COUNT(*) AS n, ROUND(SUM(Mua), 2) AS s FROM data\", ws));" +
                    "Print(xl.InspectSchema(ws));", null)), "script");
                Check(output.Contains("3 | 53720.22"), $"wrong count/sum: {output}");
                Check(output.Contains("Dòng tiêu đề cột: hàng 4"), $"header row not reported: {output}");
                Cleanup("T21");
            });

            runner.Run("E22 QuerySql: bảng toàn chữ không mất dòng dữ liệu nào", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"T22\", true);" +
                    "object[,] d = new object[,] { { \"Ho ten\", \"Lop\", \"Ghi chu\" }, { \"Nguyen A\", \"10A\", \"tot\" }, { \"Tran B\", \"10B\", \"kha\" }, { \"Le C\", \"10C\", \"tb\" }, { \"Pham D\", \"10D\", \"yeu\" } };" +
                    "xl.WriteValues(ws.Range[\"A1\"], d);" +
                    "Print(xl.QuerySql(\"SELECT COUNT(*) AS n, MIN(ho_ten) AS first FROM data\", ws));", null)), "script");
                Check(output.Contains("4 | Le C"), $"rows lost or wrong header: {output}");
                Cleanup("T22");
            });

            runner.Run("E23 Sheet lớn: không cắt im lặng; FindFormulaErrors thấy lỗi ở dòng 11.500, cột 70 và công thức dạng chữ", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"T23\", true);" +
                    "object[,] d = new object[12001, 2]; d[0,0] = \"Id\"; d[0,1] = \"Val\"; for (int i = 1; i <= 12000; i++) { d[i,0] = i; d[i,1] = 1.0; }" +
                    "xl.WriteValues(ws.Range[\"A1\"], d);" +
                    "Print(xl.QuerySql(\"SELECT COUNT(*) AS n, SUM(Val) AS s FROM data\", ws));" +
                    "ws.Range[\"A11500\"].Formula = \"=1/0\"; ws.Cells[2, 70].Formula = \"=1/0\";" +
                    "ws.Range[\"C3\"].NumberFormat = \"@\"; ws.Range[\"C3\"].Value2 = \"=A3+B3\";" +
                    "Print(xl.FindFormulaErrors(ws));", null)), "script");
                Check(output.Contains("12000 | 12000"), $"rows were cut: {output}");
                Check(output.Contains("A11500") && output.Contains("BR2"), $"errors missed: {output}");
                Check(output.Contains("C3") && output.Contains("DẠNG CHỮ"), $"text formula missed: {output}");
                Cleanup("T23");
            });

            runner.Run("E24 QuerySql cho phép hàm replace()", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic ws = xl.GetOrCreateSheet(\"T24\", true);" +
                    "xl.WriteValues(ws.Range[\"A1\"], new object[,] { { \"Ma\" }, { \"USD\" } });" +
                    "Print(xl.QuerySql(\"SELECT replace(Ma, 'U', 'X') AS m FROM data\", ws));", null)), "script");
                Check(output.Contains("XSD"), $"replace() failed: {output}");
                Cleanup("T24");
            });

            runner.Run("E13 Vòng lặp vô hạn trong query bị dừng theo thời hạn", () =>
            {
                var sw = Stopwatch.StartNew();
                var error = Rejected(Await(adapter.ExecuteOfficeQueryAsync("int i = 0; while (true) { i++; }", null)), "infinite loop");
                Check(sw.Elapsed < TimeSpan.FromSeconds(45), $"took {sw.Elapsed}");
                Check(error.Contains("thời gian", StringComparison.OrdinalIgnoreCase) || error.Contains("Timeout", StringComparison.OrdinalIgnoreCase), $"unexpected error: {error}");
            });

            runner.Run("E25 'Xong' trên 2000 ô: bỏ vàng một lần cho cả vùng, ô người dùng tô màu được trả lại đúng màu", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync("""
                    dynamic ws = xl.GetOrCreateSheet("T25", true);
                    ws.Range["B2"].Interior.Color = 255;
                    ws.Range["J50"].Interior.Color = 65280;
                    """, null)), "setup");
                Ok(Await(adapter.ExecuteOfficeScriptAsync("""
                    dynamic ws = doc.Worksheets["T25"];
                    dynamic r = ws.Range["A1:T100"];
                    object[,] v = new object[100, 20];
                    for (int i = 0; i < 100; i++) for (int j = 0; j < 20; j++) v[i, j] = i * 20 + j;
                    r.Value2 = v;
                    Highlight(r);
                    """, null)), "script");
                dynamic ws = wb.Worksheets["T25"];
                Check((int)ws.Range["A1"].Interior.Color == (int)ws.Range["T100"].Interior.Color && (int)ws.Range["A1"].Interior.ColorIndex != -4142, "range not marked yellow");

                var sw = Stopwatch.StartNew();
                Check(Await(adapter.ClearLastHighlightAsync()), "clear reported nothing cleared");
                sw.Stop();
                Console.WriteLine($"        ĐO: 'Xong' trên 2000 ô: {sw.Elapsed.TotalMilliseconds:0} ms");
                Check((int)ws.Range["A1"].Interior.ColorIndex == -4142 && (int)ws.Range["T100"].Interior.ColorIndex == -4142, "yellow left");
                Check((int)ws.Range["B2"].Interior.Color == 255 && (int)ws.Range["J50"].Interior.Color == 65280, "the user's own fills were not restored");
                Check(sw.Elapsed < TimeSpan.FromSeconds(2), $"clear took {sw.Elapsed.TotalSeconds:0.00}s");

                // A range without any fill of its own: cleared in one call, no per-cell snapshot.
                Ok(Await(adapter.ExecuteOfficeScriptAsync("""Highlight(doc.Worksheets["T25"].Range["V1:Z50"]);""", null)), "script");
                Check(Await(adapter.ClearLastHighlightAsync()) && (int)ws.Range["V1:Z50"].Interior.ColorIndex == -4142, "unfilled range not cleared");
                Cleanup("T25");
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
