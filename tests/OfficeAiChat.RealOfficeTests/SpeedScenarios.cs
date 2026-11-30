using System.Diagnostics;
using System.Text;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Speed of the built-in helpers that used to write or read cell by cell (QA list "hàm có sẵn chưa tối ưu"):
/// each scenario checks the result is right and that it stays within its time budget. Run: --speed [--app=word|powerpoint|excel].
/// </summary>
internal static class SpeedScenarios
{
    private static long Timed(Action action, string label)
    {
        var sw = Stopwatch.StartNew();
        action();
        Console.WriteLine($"      ⏱ {label}: {sw.ElapsedMilliseconds} ms");
        return sw.ElapsedMilliseconds;
    }

    private static void Budget(long ms, long budgetMs, string label) =>
        Check(ms <= budgetMs, $"{label} took {ms} ms, budget {budgetMs} ms");

    public static void RunWord(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Word.Application", "WINWORD", runner, "Word speed");
        if (app is null) return;
        dynamic? doc = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = 0;
            doc = app.Documents.Add();
            dynamic adapter = host.CreateAdapter(app, ui);
            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            S("Print(1);"); // warm up the script engine once (first script of a session compiles ~1-2 s)

            runner.Run("SW1 wd.CreateStyledTable 300×6: đúng chữ, màu tiêu đề, sọc, ô nhiều dòng; ≤ 3 s (trước: 20 s)", () =>
            {
                doc.Content.Delete();
                doc.Content.Text = "Truoc bang";
                string o = "";
                var ms = Timed(() => o = S("""
                    var headers = Enumerable.Range(1, 6).Select(c => "H" + c).ToArray();
                    var rows = Enumerable.Range(1, 300).Select(r => Enumerable.Range(1, 6).Select(c => r == 5 && c == 2 ? "dong1\ndong2" : $"r{r}c{c}").ToArray()).ToArray();
                    rows[9] = new[] { "ngan" };
                    var t = wd.CreateStyledTable(doc.Paragraphs[1].Range, headers, rows, fontName: "Arial", fontSize: 10f);
                    Print($"rows={t.Rows.Count} cols={t.Columns.Count}");
                    """), "CreateStyledTable 300×6");
                Check(o.Contains("rows=301 cols=6"), o);
                dynamic t = doc.Tables[1];
                string Cell(int r, int c) => ((string)t.Cell(r, c).Range.Text).TrimEnd('\r', '\a');
                Check(((string)doc.Paragraphs[1].Range.Text).StartsWith("Truoc bang"), "text before the table was lost");
                Check(Cell(1, 1) == "H1" && Cell(301, 6) == "r300c6" && Cell(2, 1) == "r1c1", $"cells: {Cell(1, 1)} {Cell(301, 6)} {Cell(2, 1)}");
                Check(Cell(6, 2) == "dong1\vdong2" || Cell(6, 2) == "dong1\rdong2", $"multi-line cell: {Cell(6, 2).Replace("\v", "\\v").Replace("\r", "\\r")}");
                Check(Cell(11, 1) == "ngan" && Cell(11, 2) == "", $"short row: '{Cell(11, 1)}' '{Cell(11, 2)}'");
                Check((int)t.Cell(1, 1).Shading.BackgroundPatternColor == 0x794E1F, $"header bg {t.Cell(1, 1).Shading.BackgroundPatternColor}");
                Check((int)t.Cell(1, 1).Range.Font.Color == 0xFFFFFF && (int)t.Cell(1, 1).Range.Font.Bold == -1, "header text not white bold");
                Check((int)t.Cell(3, 1).Shading.BackgroundPatternColor == 0xFAF7F4, $"stripe row 3: {t.Cell(3, 1).Shading.BackgroundPatternColor}");
                Check((int)t.Cell(2, 1).Shading.BackgroundPatternColor != 0xFAF7F4, "row 2 should not be striped");
                Check((string)t.Cell(2, 1).Range.Font.Name == "Arial" && (float)t.Cell(2, 1).Range.Font.Size == 10f, "font not applied");
                Check((int)t.Rows[1].HeadingFormat == -1, "header row does not repeat");
                Check((int)t.Borders.Enable != 0, "no borders");
                Budget(ms, 3000, "CreateStyledTable");
            });

            runner.Run("SW2 wd.StyleTable trên bảng có sẵn 300×6: sọc đúng hàng; ≤ 6 s (trước: 15 s — mỗi thay đổi trên bảng 300 dòng Word tự dàn lại ~0,7 s)", () =>
            {
                doc.Content.Delete();
                var sb = new StringBuilder();
                for (var r = 1; r <= 301; r++) sb.Append(string.Join("\t", Enumerable.Range(1, 6).Select(c => $"{r}-{c}"))).Append('\r');
                doc.Content.Text = sb.ToString().TrimEnd('\r');
                doc.Content.ConvertToTable(1, 301, 6);
                var ms = Timed(() => S("wd.StyleTable(doc.Tables[1]);"), "StyleTable 301 rows");
                dynamic t = doc.Tables[1];
                Check((int)t.Cell(3, 2).Shading.BackgroundPatternColor == 0xFAF7F4 && (int)t.Cell(301, 6).Shading.BackgroundPatternColor == 0xFAF7F4, "stripes on rows 3 / 301 missing");
                Check((int)t.Cell(4, 2).Shading.BackgroundPatternColor != 0xFAF7F4 && (int)t.Cell(2, 2).Shading.BackgroundPatternColor != 0xFAF7F4, "rows 2 / 4 striped");
                Check((int)t.Cell(1, 1).Shading.BackgroundPatternColor == 0x794E1F, "header bg");
                Budget(ms, 6000, "StyleTable");
            });

            runner.Run("SW3 Ghim bảng 30×12 trong Word: nội dung cấu trúc đủ ô, ô gộp không lệch; ≤ 1 s (trước: 1,1 s)", () =>
            {
                doc.Content.Delete();
                var sb = new StringBuilder();
                for (var r = 1; r <= 40; r++) sb.Append(string.Join("\t", Enumerable.Range(1, 12).Select(c => $"v{r}.{c}"))).Append('\r');
                doc.Content.Text = sb.ToString().TrimEnd('\r');
                doc.Content.ConvertToTable(1, 40, 12);
                dynamic t = doc.Tables[1];
                t.Cell(2, 1).Merge(t.Cell(2, 2));
                t.Range.Select();
                dynamic? pin = null;
                var ms = Timed(() => pin = Await(adapter.CaptureCurrentSelectionAsync()), "pin 40×12 table");
                Check(pin is not null, "nothing pinned");
                string s = (string?)pin!.StructuredContent ?? "";
                Check(s.Contains("<td>v1.1</td>") && s.Contains("<td>v30.12</td>") && !s.Contains("v31.1"), $"structured: {s[..Math.Min(300, s.Length)]}");
                Check(s.Contains("<td>v2.3</td>"), "merged row lost its later cells");
                Await(adapter.ReleasePinAsync((string)pin.PinId));
                Budget(ms, 1000, "pin table");
            });
        }
        finally
        {
            try { if (doc is not null) { doc.Saved = -1; doc.Close(0); } } catch { }
            try { app.Quit(0); } catch { }
        }
    }

    public static void RunPowerPoint(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("PowerPoint.Application", "POWERPNT", runner, "PowerPoint speed");
        if (app is null) return;
        dynamic? pres = null;
        try
        {
            app.Visible = -1;
            pres = app.Presentations.Add(-1);
            pres.Slides.Add(1, 12);
            dynamic adapter = host.CreateAdapter(app, ui);
            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            S("Print(1);"); // warm up the script engine once (first script of a session compiles ~1-2 s)

            runner.Run("SP1 ppt.AddStyledTable 74×6: chữ, màu tiêu đề, nền, sọc, phông; ≤ 35 s (trước: 117 s, đo ngoài tiến trình)", () =>
            {
                var ms = Timed(() => S("""
                    var headers = Enumerable.Range(1, 6).Select(c => "H" + c).ToArray();
                    var rows = Enumerable.Range(1, 74).Select(r => Enumerable.Range(1, 6).Select(c => $"r{r}c{c}").ToArray()).ToArray();
                    rows[3] = new[] { "ngan" };
                    ppt.AddStyledTable(doc.Slides[1], 20, 20, 900, 500, headers, rows, fontName: "Arial", fontSize: 9f);
                    """), "AddStyledTable 75×6");
                dynamic t = pres.Slides[1].Shapes[1].Table;
                string Cell(int r, int c) => (string)t.Cell(r, c).Shape.TextFrame.TextRange.Text;
                Check(Cell(1, 1) == "H1" && Cell(75, 6) == "r74c6" && Cell(5, 1) == "ngan" && Cell(5, 2) == "", $"cells {Cell(1, 1)} {Cell(75, 6)} {Cell(5, 1)}");
                Check((int)t.Cell(1, 1).Shape.Fill.ForeColor.RGB == 0x794E1F, "header fill");
                Check((int)t.Cell(1, 2).Shape.TextFrame.TextRange.Font.Color.RGB == 0xFFFFFF && (int)t.Cell(1, 2).Shape.TextFrame.TextRange.Font.Bold == -1, "header text");
                Check((int)t.Cell(2, 1).Shape.Fill.ForeColor.RGB == 0xFFFFFF && (int)t.Cell(3, 1).Shape.Fill.ForeColor.RGB == 0xFAF7F4, "body / stripe fill");
                Check((int)t.Cell(2, 3).Shape.TextFrame.TextRange.Font.Bold == 0, "body bold");
                Check((string)t.Cell(40, 4).Shape.TextFrame.TextRange.Font.Name == "Arial" && (float)t.Cell(40, 4).Shape.TextFrame.TextRange.Font.Size == 9f, "body font");
                Budget(ms, 35000, "AddStyledTable");
            });

            runner.Run("SP1b ppt.AddStyledTable 12×6 (cỡ một slide đọc được): đúng chữ và màu; ≤ 4 s", () =>
            {
                dynamic sl = pres.Slides[1];
                while ((int)sl.Shapes.Count > 0) sl.Shapes[1].Delete();
                var ms = Timed(() => S("""
                    var rows = Enumerable.Range(1, 12).Select(r => Enumerable.Range(1, 6).Select(c => $"r{r}c{c}").ToArray()).ToArray();
                    ppt.AddStyledTable(doc.Slides[1], 20, 20, 900, 400, new[] { "A", "B", "C", "D", "E", "F" }, rows);
                    """), "AddStyledTable 13×6");
                dynamic t = pres.Slides[1].Shapes[1].Table;
                Check((string)t.Cell(13, 6).Shape.TextFrame.TextRange.Text == "r12c6" && (int)t.Cell(3, 1).Shape.Fill.ForeColor.RGB == 0xFAF7F4 && (int)t.Cell(4, 1).Shape.Fill.ForeColor.RGB == 0xFFFFFF, "cells / stripe");
                Check((int)pres.Slides[1].Shapes[1].Visible == -1, "table left hidden");
                Budget(ms, 4000, "AddStyledTable 12 rows");
            });

            runner.Run("SP2 Đọc ngữ cảnh slide có bảng 12×10: đủ ô; ≤ 1 s", () =>
            {
                dynamic s = pres.Slides[1];
                while ((int)s.Shapes.Count > 0) s.Shapes[1].Delete();
                dynamic t = s.Shapes.AddTable(12, 10, 20, 20, 900, 400).Table;
                for (var r = 1; r <= 12; r++)
                    for (var c = 1; c <= 10; c++)
                        t.Cell(r, c).Shape.TextFrame.TextRange.Text = $"p{r}.{c}";
                string ctx = "";
                var ms = Timed(() => ctx = Await(adapter.GetDocumentContextAsync(null)), "context with 12×10 table");
                Check(ctx.Contains("p1.1") && ctx.Contains("p12.10"), "table cells missing from the context");
                Budget(ms, 1000, "context");
            });
        }
        finally
        {
            try { if (pres is not null) { pres.Saved = -1; pres.Close(); } } catch { }
            try { app.Quit(); } catch { }
        }
    }

    public static void RunExcel(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Excel.Application", "EXCEL", runner, "Excel speed");
        if (app is null) return;
        dynamic? wb = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = false;
            wb = app.Workbooks.Add();
            dynamic ws = wb.Worksheets[1];
            dynamic adapter = host.CreateAdapter(app, ui);
            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            S("Print(1);"); // warm up the script engine once (first script of a session compiles ~1-2 s)

            runner.Run("SX1 Thay vùng ghim 1000×5 bằng bảng chữ (tab/xuống dòng): đúng giá trị; ≤ 1 s (trước: 13 s)", () =>
            {
                ws.Range["A1:E1000"].Value2 = "cu";
                ws.Activate();
                ws.Range["A1:E1000"].Select();
                dynamic pin = Await(adapter.CaptureCurrentSelectionAsync());
                Check(pin is not null, "nothing pinned");
                var text = string.Join("\n", Enumerable.Range(1, 1000).Select(r => string.Join("\t", Enumerable.Range(1, 5).Select(c => r == 7 && c == 2 ? "" : $"m{r}.{c}"))));
                bool ok = false;
                var ms = Timed(() => ok = Await(adapter.ReplacePinnedSelectionAsync((string)pin!.PinId, text)), "replace 1000×5");
                Check(ok, "replace returned false");
                Check((string)ws.Range["A1"].Value2 == "m1.1" && (string)ws.Range["E1000"].Value2 == "m1000.5", $"A1={ws.Range["A1"].Value2} E1000={ws.Range["E1000"].Value2}");
                Check(ws.Range["B7"].Value2 is null || (string)ws.Range["B7"].Value2 == "", $"B7 = {ws.Range["B7"].Value2}");
                Await(adapter.ReleasePinAsync((string)pin!.PinId));
                Budget(ms, 1000, "replace pinned");
            });

            runner.Run("SX2 xl.WriteValues 2000×5 vào vùng có một ô gộp: ghi đủ, bỏ qua phần bị gộp; ≤ 1,5 s", () =>
            {
                // A sheet the AI made in this chat: no approval needed.
                S("""xl.GetOrCreateSheet("SX2", true).Range["C1000:D1000"].Merge();""");
                ws = wb.Worksheets["SX2"];
                var ms = Timed(() => S("""
                    var data = new object[2000, 5];
                    for (int r = 0; r < 2000; r++) for (int c = 0; c < 5; c++) data[r, c] = (r + 1) * 10 + c;
                    Print(xl.WriteValues(doc.Worksheets["SX2"].Range["A1"], data));
                    """), "WriteValues 2000×5 with a merged cell");
                Check((double)ws.Range["A1"].Value2 == 10 && (double)ws.Range["E2000"].Value2 == 20004, "values");
                Check((double)ws.Range["C1000"].Value2 == 10002 && (bool)ws.Range["C1000"].MergeCells, "merged cell");
                Check((double)ws.Range["E1000"].Value2 == 10004, "cell after the merged one");
                Budget(ms, 1500, "WriteValues merged");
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
