using System.Diagnostics;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Every public xl.* helper, called through the same path the agent uses (ExecuteOfficeScriptAsync), with normal,
/// edge and wrong inputs. Each scenario asserts the result in the real workbook, not only that the call returned.
/// Run with: dotnet run -c Release --project tests\OfficeAiChat.RealOfficeTests -- --toolkit --app=excel
/// </summary>
internal static class ToolkitExcelScenarios
{
    /// <summary>Text between two markers printed by a script (to the end when <paramref name="to"/> is null).</summary>
    internal static string Between(string text, string from, string? to)
    {
        var a = text.IndexOf(from, StringComparison.Ordinal);
        if (a < 0) return string.Empty;
        a += from.Length;
        var b = to is null ? -1 : text.IndexOf(to, a, StringComparison.Ordinal);
        return b < 0 ? text[a..] : text[a..b];
    }

    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Excel.Application", "EXCEL", runner, "Excel toolkit");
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
            dynamic home = wb.Worksheets[1];
            dynamic adapter = host.CreateAdapter(app, ui);

            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            string Fail(string code) => Rejected(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            dynamic Sheet(string name) => wb.Worksheets[name];
            void Drop(params string[] names)
            {
                foreach (var n in names)
                {
                    try { wb.Worksheets[n].Delete(); } catch { }
                }

                try { home.Activate(); } catch { }
            }

            runner.Run("X00 StyleTable + AddTitle trên 5.000 dòng: một lệnh, nhanh, đúng màu", () =>
            {
                var sw = System.Diagnostics.Stopwatch.StartNew();
                S("""
                    dynamic ws = xl.GetOrCreateSheet("Style", true);
                    xl.AddTitle(ws.Range["A1"], "BÁO CÁO", "Ngày 16/11", 4);
                    var data = new object[5002, 4];
                    data[0, 0] = "STT"; data[0, 1] = "Tên"; data[0, 2] = "SL"; data[0, 3] = "Ghi chú";
                    for (int i = 1; i <= 5000; i++) { data[i, 0] = i; data[i, 1] = "Hạng mục " + i; data[i, 2] = i % 7; data[i, 3] = ""; }
                    data[5001, 1] = "TỔNG"; data[5001, 2] = 0;
                    xl.WriteValues(ws.Range["A4"], data);
                    xl.StyleTable(ws.Range["A4:D5005"], totalRow: true);
                    """);
                var ms = sw.ElapsedMilliseconds;
                dynamic st = Sheet("Style");
                Check(Convert.ToDouble(st.Range["A4"].Interior.Color) == 0x794E1F, $"header fill {st.Range["A4"].Interior.Color}");
                Check((bool)st.Range["A4"].Font.Bold, "header not bold");
                Check(Convert.ToDouble(st.Range["A6"].DisplayFormat.Interior.Color) == 0xFAF7F4, $"band fill {st.Range["A6"].DisplayFormat.Interior.Color}");
                Check((bool)st.Range["B5005"].Font.Bold, "total row not bold");
                Check((bool)st.Range["A1"].MergeCells && (string)st.Range["A1"].Value2 == "BÁO CÁO", "title not merged");
                Check(ms < 5000, $"took {ms} ms");
                Drop("Style");
            });

            runner.Run("X01 ColName / ColIndex (biên A, Z, AA, XFD; đầu vào sai)", () =>
            {
                var o = S("""
                    Print(string.Join(",", new[] { 1, 26, 27, 52, 53, 702, 703, 16384 }.Select(i => xl.ColName(i))));
                    Print(xl.ColIndex("XFD") + "," + xl.ColIndex("aa") + "," + xl.ColIndex(" ab "));
                    """);
                Check(o.Contains("A,Z,AA,AZ,BA,ZZ,AAA,XFD"), o);
                Check(o.Contains("16384,27,28"), o);
                Fail("xl.ColName(0);");
                Fail("""xl.ColIndex("A1");""");
            });

            runner.Run("X02 LastUsedRow (có khoảng trống, cột chỉ tiêu đề, cột trống)", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K02", true);
                    for (int r = 1; r <= 10; r++) ws.Cells[r, 1].Value2 = r;
                    ws.Range["A15"].Value2 = "cuoi";
                    ws.Range["B1"].Value2 = "Tieu de";
                    Print($"{xl.LastUsedRow(ws, 1)},{xl.LastUsedRow(ws, 2)},{xl.LastUsedRow(ws, 3)}");
                    """);
                Check(o.Contains("15,1,1"), o);
                Drop("K02");
            });

            runner.Run("X03 ReadValues / ReadFormulas (số, chữ, ngày, công thức, lỗi, bool, vùng lệch A1)", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K03", true);
                    ws.Range["B3"].Value2 = 5; ws.Range["B4"].Value2 = "abc"; ws.Range["B5"].Formula = "=DATE(2026,11,29)";
                    ws.Range["B6"].Formula = "=B3*2"; ws.Range["B7"].Formula = "=1/0"; ws.Range["B8"].Value2 = true;
                    var v = xl.ReadValues(ws.Range["B3:B8"]);
                    var f = xl.ReadFormulas(ws.Range["B3:B8"]);
                    var one = xl.ReadValues(ws.Range["B3"]);
                    Print($"v={v[0,0]}|{v[1,0]}|{v[2,0] is DateTime}|{v[3,0]}|{v[4,0]}|{v[5,0]} f3={f[3,0]} one={one[0,0]} dims={v.GetLength(0)}x{v.GetLength(1)}");
                    """);
                Check(o.Contains("v=5|abc|True|10|-2146826281|True"), o);
                Check(o.Contains("f3==B3*2") && o.Contains("one=5") && o.Contains("dims=6x1"), o);
                Drop("K03");
            });

            runner.Run("X04 WriteValues: mọi kiểu dữ liệu, ô gộp, chữ dài, giữ số 0 đầu", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K04", true);
                    int n1 = xl.WriteValues(ws.Range["A1"], new object[,] { { new DateTime(2026, 11, 29), true, null, 12.5m, 7, 7L, "Tiếng Việt có dấu", "'0123" } });
                    ws.Range["A3:B3"].Merge();
                    int n2 = xl.WriteValues(ws.Range["A3"], new object[,] { { "x", "y", "z" } });
                    xl.WriteValues(ws.Range["A5"], new object[,] { { new string('d', 5000) } });
                    Print($"n1={n1} n2={n2}");
                    """);
                dynamic ws = Sheet("K04");
                Check(o.Contains("n1=8") && o.Contains("n2=2"), o);
                Check(ws.Range["A1"].Value is DateTime d && d.Date == new DateTime(2026, 11, 29), $"A1={ws.Range["A1"].Value}");
                Check(ws.Range["B1"].Value2 is bool b && b, "B1");
                Check(ws.Range["C1"].Value2 is null, "C1");
                Check(Convert.ToDouble(ws.Range["D1"].Value2) == 12.5 && Convert.ToDouble(ws.Range["E1"].Value2) == 7 && Convert.ToDouble(ws.Range["F1"].Value2) == 7, "numbers");
                Check((string)ws.Range["G1"].Value2 == "Tiếng Việt có dấu", "unicode");
                Check((string)ws.Range["H1"].Value2 == "0123", $"H1={ws.Range["H1"].Value2}");
                Check((string)ws.Range["A3"].Value2 == "x" && (string)ws.Range["C3"].Value2 == "z", "merged write");
                Check(((string)ws.Range["A5"].Value2).Length == 5000, "long text");
                Drop("K04");
            });

            runner.Run("X05 WriteValues vào sheet đang khóa → báo lỗi dễ hiểu, không ghi", () =>
            {
                dynamic ws = wb.Worksheets.Add();
                ws.Name = "K05";
                ws.Protect();
                home.Activate();
                var err = Fail("""xl.WriteValues(doc.Worksheets["K05"].Range["A1"], new object[,] { { 1 } });""");
                Check(err.Contains("khóa", StringComparison.OrdinalIgnoreCase) || err.Contains("protect", StringComparison.OrdinalIgnoreCase), err);
                ws.Unprotect();
                Drop("K05");
            });

            runner.Run("X06 WriteFormulas: tham chiếu sheet có dấu cách/tiếng Việt, chuỗi tiếng Việt, IF, mảng 2x2, mảng động, không Formula2", () =>
            {
                var o = S("""
                    dynamic src = xl.GetOrCreateSheet("Số liệu A", true);
                    src.Range["A1"].Value2 = 10;
                    dynamic ws = xl.GetOrCreateSheet("K06", true);
                    ws.Range["A1"].Value2 = 7;
                    xl.WriteFormulas(ws.Range["B1"], new string[,] { { "='Số liệu A'!A1*2", "=\"Tổng: \"&A1", "=IF(A1>5,\"Lớn\",\"Nhỏ\")" } });
                    xl.WriteFormulas(ws.Range["B3"], new string[,] { { "=A1+1", "=A1+2" }, { "=B3*10", "=C3*10" } });
                    xl.WriteFormulas(ws.Range["F1"], new string[,] { { "=SEQUENCE(3)" } });
                    xl.WriteFormulas(ws.Range["G1"], new string[,] { { "=SEQUENCE(3)" } }, false);
                    xl.SetFormula2(ws.Range["H1"], "=SEQUENCE(2,2)");
                    """);
                dynamic ws = Sheet("K06");
                Check(Convert.ToDouble(ws.Range["B1"].Value2) == 20, $"B1={ws.Range["B1"].Value2}");
                Check((string)ws.Range["C1"].Value2 == "Tổng: 7", $"C1={ws.Range["C1"].Value2}");
                Check((string)ws.Range["D1"].Value2 == "Lớn", $"D1={ws.Range["D1"].Value2}");
                Check(Convert.ToDouble(ws.Range["C4"].Value2) == 90, $"C4={ws.Range["C4"].Value2}");
                Check(Convert.ToDouble(ws.Range["F3"].Value2) == 3, $"spill F3={ws.Range["F3"].Value2}");
                Check(Convert.ToDouble(ws.Range["G1"].Value2) == 1, $"G1={ws.Range["G1"].Value2}");
                Check(Convert.ToDouble(ws.Range["I2"].Value2) == 4, $"I2={ws.Range["I2"].Value2}");
                Drop("K06", "Số liệu A");
            });

            runner.Run("X07 Công thức nguy hiểm bị chặn (WEBSERVICE trong mảng)", () =>
            {
                var err = Fail("""xl.WriteFormulas(doc.ActiveSheet.Range["A1"], new string[,] { { "=1+1" }, { "=WEBSERVICE(\"http://x\")" } });""");
                Check(err.Contains("WEBSERVICE"), err);
            });

            runner.Run("X08 Máy đặt dấu thập phân kiểu Việt Nam (dấu phẩy): số và công thức vẫn đúng", () =>
            {
                bool oldUseSystem = (bool)app.UseSystemSeparators;
                string oldDec = (string)app.DecimalSeparator;
                string oldThou = (string)app.ThousandsSeparator;
                try
                {
                    app.UseSystemSeparators = false;
                    app.DecimalSeparator = ",";
                    app.ThousandsSeparator = ".";
                    var o = S("""
                        dynamic ws = xl.GetOrCreateSheet("K08", true);
                        xl.WriteValues(ws.Range["A1"], new object[,] { { 12.5, 1234.5 } });
                        xl.WriteFormulas(ws.Range["A2"], new string[,] { { "=A1*2", "=ROUND(B1/3,2)", "=IF(A1>1,\"a\",\"b\")" } });
                        xl.WriteValues(ws.Range["A3"], new string[,] { { "12.5", "12,5" } });
                        xl.WriteValues(ws.Range["D1"], new object[,] { { "Gia" }, { 12.5 }, { 1234.5 } });
                        Print(xl.QuerySql("SELECT SUM(gia) AS s FROM data", ws.Range["D1:D3"]));
                        """);
                    Check(o.Contains("1247"), $"SQL sum under comma locale: {o}");
                    dynamic ws = Sheet("K08");
                    Check(Convert.ToDouble(ws.Range["A1"].Value2) == 12.5 && Convert.ToDouble(ws.Range["B1"].Value2) == 1234.5, "doubles");
                    Check(Convert.ToDouble(ws.Range["A2"].Value2) == 25 && Convert.ToDouble(ws.Range["B2"].Value2) == 411.5, $"A2={ws.Range["A2"].Value2} B2={ws.Range["B2"].Value2}");
                    Check((string)ws.Range["C2"].Value2 == "a", "IF");
                    object? a3 = ws.Range["A3"].Value2;
                    Check(a3 is double v && v == 12.5 || a3 is string s && s == "12.5", $"\"12.5\" became {a3} ({a3?.GetType().Name})");
                    Console.WriteLine($"        (thông tin) dấu phẩy: \"12.5\" → {a3} [{a3?.GetType().Name}], \"12,5\" → {ws.Range["B3"].Value2} [{((object?)ws.Range["B3"].Value2)?.GetType().Name}]");
                }
                finally
                {
                    app.DecimalSeparator = oldDec;
                    app.ThousandsSeparator = oldThou;
                    app.UseSystemSeparators = oldUseSystem;
                    Drop("K08");
                }
            });

            runner.Run("X09 FindFormulaErrors: đủ 7 loại lỗi, vùng không bắt đầu từ A1, nhiều vùng, sheet sạch", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K09", true);
                    ws.Range["A1:A2"].Value2 = 1; ws.Range["B1:B2"].Value2 = 1;
                    xl.WriteFormulas(ws.Range["C5"], new string[,] { { "=1/0" }, { "=NA()" }, { "=SQRT(-1)" }, { "=\"a\"+1" }, { "=NOSUCHFN()" }, { "=INDIRECT(\"ZZZ99999999\")" }, { "=SUM(A1:A2 B3:B4)" } });
                    Print("ALL:" + xl.FindFormulaErrors(ws));
                    Print("MULTI:" + xl.FindFormulaErrors(ws.Range["C5:C6,C10:C11"]));
                    dynamic clean = xl.GetOrCreateSheet("K09b", true); clean.Range["A1"].Value2 = 1;
                    Print("CLEAN:" + xl.FindFormulaErrors(clean));
                    """);
                foreach (var code in new[] { "#DIV/0!", "#N/A", "#NUM!", "#VALUE!", "#NAME?", "#REF!", "#NULL!" })
                {
                    Check(o.Contains(code), $"{code} missing: {o}");
                }

                var multi = o[o.IndexOf("MULTI:", StringComparison.Ordinal)..o.IndexOf("CLEAN:", StringComparison.Ordinal)];
                Check(multi.Contains("C5") && multi.Contains("C6") && multi.Contains("C10") && multi.Contains("C11") && !multi.Contains("C7 "), multi);
                Check(o.Contains("CLEAN:Không phát hiện"), o);
                Drop("K09", "K09b");
            });

            runner.Run("X10 FindHardcodedInFormulaColumns: bảng có tiêu đề lớn, 1 ô gõ tay giữa cột công thức", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K10", true);
                    ws.Range["A1"].Value2 = "BAO CAO DOANH THU"; ws.Range["A1:C1"].Merge();
                    xl.WriteValues(ws.Range["A3"], new object[,] { { "SL", "Gia", "Thanh tien" }, { 2, 10, null }, { 3, 10, null }, { 4, 10, null }, { 5, 10, null }, { 6, 10, null }, { 7, 10, null } });
                    for (int r = 4; r <= 9; r++) ws.Range["C" + r].Formula = $"=A{r}*B{r}";
                    ws.Range["C7"].Value2 = 999;
                    Print(xl.FindHardcodedInFormulaColumns(ws));
                    """);
                Check(o.Contains("C7") && o.Contains("999"), o);
                Check(!o.Contains("C4 ") && !o.Contains("C3 "), o);
                Drop("K10");
            });

            runner.Run("X11 ReconcileTables: khớp, lệch, dung sai số, chỉ có một bên, khóa trùng", () =>
            {
                var o = S("""
                    dynamic l = xl.GetOrCreateSheet("RL", true);
                    xl.WriteValues(l.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 1.0 }, { "EUR", 2.0 }, { "JPY", 3.0 }, { "GBP", 4.0 }, { "USD", 1.0 } });
                    dynamic r = xl.GetOrCreateSheet("RR", true);
                    xl.WriteValues(r.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 1.0000001 }, { "EUR", 2.5 }, { "CNY", 5.0 } });
                    Print(xl.ReconcileTables(l, r, "Ma"));
                    """);
                Check(o.Contains("Khớp hoàn toàn: 1 | Lệch giá trị: 1 | Chỉ có ở RL: 2 | Chỉ có ở RR: 1"), o);
                Check(o.Contains("EUR") && o.Contains("CNY") && o.Contains("khóa trùng"), o);
                Drop("RL", "RR");
            });

            runner.Run("X12 GetOrCreateSheet: lấy lại sheet cũ, xóa nội dung, tên có ký tự cấm, tên dài, tên có dấu nháy, tên 'History'", () =>
            {
                var o = S("""
                    int before = doc.Worksheets.Count;
                    dynamic a = xl.GetOrCreateSheet("K12"); a.Range["A1"].Value2 = 1;
                    dynamic b = xl.GetOrCreateSheet("k12");
                    Print($"same={a.Name == b.Name} count={doc.Worksheets.Count - before} kept={b.Range["A1"].Value2}");
                    dynamic c = xl.GetOrCreateSheet("K12", true);
                    Print($"cleared={c.Range["A1"].Value2 == null}");
                    Print("bad=" + xl.GetOrCreateSheet("a/b:c?d").Name);
                    Print("long=" + xl.GetOrCreateSheet("Bao cao tong hop khoi luong thep thang 11").Name);
                    Print("quote=" + xl.GetOrCreateSheet("'Tong hop'").Name);
                    Print("hist=" + xl.GetOrCreateSheet("History").Name);
                    """);
                Check(o.Contains("same=True count=1 kept=1"), o);
                Check(o.Contains("cleared=True"), o);
                Check(o.Contains("bad=a_b_c_d"), o);
                Check(o.Contains("long=Bao cao tong hop khoi luong the"), o);
                Drop("K12", "a_b_c_d", "Bao cao tong hop khoi luong the", "Tong hop", "'Tong hop'", "History", "History_");
            });

            runner.Run("X13 CreatePivotTable: hàng + cột + 2 giá trị, tổng đúng; tên trường sai báo rõ", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K13", true);
                    xl.WriteValues(ws.Range["A1"], new object[,] {
                        { "Vung", "SanPham", "SoLuong", "DoanhThu" },
                        { "Bac", "Thep", 2, 100.0 }, { "Bac", "Xi mang", 1, 50.0 }, { "Nam", "Thep", 3, 150.0 },
                        { "Nam", "Xi mang", 4, 200.0 }, { "Bac", "Thep", 1, 50.0 } });
                    dynamic dest = xl.GetOrCreateSheet("K13p", true);
                    dynamic pt = xl.CreatePivotTable(ws.Range["A1:D6"], dest.Range["A3"], new[] { "Vung" }, new[] { "SanPham" }, new[] { "DoanhThu", "SoLuong" });
                    Print($"total={pt.GetPivotData("Tổng DoanhThu").Value2} qty={pt.GetPivotData("Tổng SoLuong").Value2}");
                    """);
                Check(o.Contains("total=550") && o.Contains("qty=11"), o);
                var err = Fail("""xl.CreatePivotTable(doc.Worksheets["K13"].Range["A1:D6"], doc.Worksheets["K13p"].Range["J3"], new[] { "KhongCo" }, null, null);""");
                Check(err.Contains("KhongCo"), $"error does not name the field: {err}");
                Drop("K13", "K13p");
            });

            runner.Run("X14 SortRange: giảm dần theo số có tiêu đề; tăng dần chữ không tiêu đề", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K14", true);
                    xl.WriteValues(ws.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 25650.0 }, { "JPY", 157.0 }, { "EUR", 27912.0 } });
                    xl.SortRange(ws.Range["A1:B4"], 2, false, true);
                    xl.WriteValues(ws.Range["D1"], new object[,] { { "c" }, { "a" }, { "b" } });
                    xl.SortRange(ws.Range["D1:D3"], 1, true, false);
                    Print($"{ws.Range["A1"].Value2},{ws.Range["A2"].Value2},{ws.Range["A3"].Value2},{ws.Range["A4"].Value2} | {ws.Range["D1"].Value2}{ws.Range["D2"].Value2}{ws.Range["D3"].Value2}");
                    """);
                Check(o.Contains("Ma,EUR,USD,JPY | abc"), o);
                Drop("K14");
            });

            runner.Run("X15 FilterRange / ClearFilter: lọc số >100 rồi lọc chữ, bỏ lọc", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K15", true);
                    xl.WriteValues(ws.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 25650.0 }, { "JPY", 157.0 }, { "KRW", 18.0 }, { "EUR", 27912.0 } });
                    xl.FilterRange(ws.Range["A1:B5"], 2, ">200");
                    int visible1 = ws.Range["A2:A5"].SpecialCells(12).Count;
                    xl.FilterRange(ws.Range["A1:B5"], 1, "USD");
                    int visible2 = ws.Range["A2:A5"].SpecialCells(12).Count;
                    xl.ClearFilter(ws);
                    Print($"v1={visible1} v2={visible2} mode={ws.AutoFilterMode}");
                    """);
                Check(o.Contains("v1=2 v2=1 mode=False"), o);
                Drop("K15");
            });

            runner.Run("X16 SetupPrintPage: ngang, vừa 1 trang ngang, lặp dòng tiêu đề", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K16", true);
                    ws.Range["A1"].Value2 = "x";
                    xl.SetupPrintPage(ws, true, 1, 0, "$1:$2");
                    dynamic ps = ws.PageSetup;
                    Print($"o={ps.Orientation} w={ps.FitToPagesWide} t={ps.FitToPagesTall} rows={ps.PrintTitleRows}");
                    """);
                Check(o.Contains("o=2 w=1 t=False rows=$1:$2"), o);
                Drop("K16");
            });

            runner.Run("X17 Biểu đồ: cột + chuỗi trục phụ + cấu hình trục + InspectChart; đường; tròn không có trục báo rõ", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K17", true);
                    xl.WriteValues(ws.Range["A1"], new object[,] { { "Thang", "Doanh thu", "Ty le" }, { "T1", 100.0, 10.0 }, { "T2", 150.0, 20.0 }, { "T3", 120.0, 15.0 } });
                    dynamic ch = xl.CreateChart(ws, 51, 300, 20, 400, 250, "Doanh thu");
                    xl.AddSeries(ch, "Doanh thu", ws.Range["A2:A4"], ws.Range["B2:B4"]);
                    xl.AddSeries(ch, "Ty le", ws.Range["A2:A4"], ws.Range["C2:C4"], true);
                    xl.ConfigureAxis(ch, true, true, false, 0, 100, 20, false, "Phan tram");
                    xl.ConfigureAxis(ch, false, false, false, null, null, null, false, "Thang");
                    Print(xl.InspectChart(ch));
                    dynamic line = xl.CreateChart(ws, 4, 300, 300, 300, 200, "Duong");
                    xl.AddSeries(line, "DT", ws.Range["A2:A4"], ws.Range["B2:B4"]);
                    Print("lineSeries=" + line.SeriesCollection().Count);
                    """);
                Check(o.Contains("Số chuỗi (Series): 2") && o.Contains("AxisGroup=2"), o);
                Check(o.Contains("Trục Y phụ: Min=0, Max=100, MajorUnit=20") && o.Contains("Phan tram"), o);
                Check(o.Contains("lineSeries=1"), o);
                var err = Fail("""
                    dynamic ws = doc.Worksheets["K17"];
                    dynamic pie = xl.CreateChart(ws, 5, 10, 300, 200, 200, "Tron");
                    xl.AddSeries(pie, "DT", ws.Range["A2:A4"], ws.Range["B2:B4"]);
                    xl.ConfigureAxis(pie, true);
                    """);
                Check(err.Contains("không hỗ trợ trục"), err);
                Drop("K17");
            });

            runner.Run("X18 QuerySql/InspectSchema: cột ngày + ô trống, tiêu đề 2 cấp gộp ô, tiêu đề là năm, tên cột trùng/tiếng Việt, JOIN 2 sheet, vùng con, sheet trống", () =>
            {
                var o = S("""
                    dynamic a = xl.GetOrCreateSheet("Q1", true);
                    xl.WriteValues(a.Range["A1"], new object[,] { { "Ngay", "So luong", "Ghi chu" }, { new DateTime(2026, 11, 3), 5.0, "a" }, { new DateTime(2026, 11, 1), null, "b" }, { new DateTime(2026, 11, 2), 7.0, "c" } });
                    Print("A=" + xl.QuerySql("SELECT COUNT(*) AS n, SUM(so_luong) AS s, MIN(ngay) AS d FROM data", a));

                    dynamic b = xl.GetOrCreateSheet("Q2", true);
                    b.Range["A1"].Value2 = "Ten"; b.Range["A1:A2"].Merge();
                    b.Range["B1"].Value2 = "Quy 1"; b.Range["B1:D1"].Merge();
                    xl.WriteValues(b.Range["B2"], new object[,] { { "T1", "T2", "T3" } });
                    xl.WriteValues(b.Range["A3"], new object[,] { { "An", 1.0, 2.0, 3.0 }, { "Binh", 4.0, 5.0, 6.0 }, { "Chi", 7.0, 8.0, 9.0 } });
                    Print("B=" + xl.QuerySql("SELECT COUNT(*) AS n, SUM(quy_1_t1) AS s FROM data", b));

                    dynamic c = xl.GetOrCreateSheet("Q3", true);
                    xl.WriteValues(c.Range["A1"], new object[,] { { "Ten", 2024, 2025 }, { "An", 1.0, 2.0 }, { "Binh", 3.0, 4.0 } });
                    Print("C=" + xl.QuerySql("SELECT SUM(c_2025) AS s FROM data", c));

                    dynamic d = xl.GetOrCreateSheet("Q4", true);
                    xl.WriteValues(d.Range["B2"], new object[,] { { "Đơn giá (VNĐ)", "Gia", "Gia" }, { 1.0, 2.0, 3.0 }, { 4.0, 5.0, 6.0 } });
                    Print("D=" + xl.QuerySql("SELECT SUM(don_gia_vnd) AS a, SUM(gia_2) AS b FROM data", d.Range["B2:D4"]));

                    dynamic e = xl.GetOrCreateSheet("Q5", true);
                    xl.WriteValues(e.Range["A1"], new object[,] { { "Ma", "Ten" }, { "USD", "Do la My" }, { "EUR", "Euro" } });
                    dynamic f = xl.GetOrCreateSheet("Q6", true);
                    xl.WriteValues(f.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 25650.0 }, { "EUR", 27912.0 } });
                    Print("E=" + xl.QuerySql("SELECT g.Ma, t.Ten, g.Gia FROM g JOIN t ON g.Ma = t.Ma ORDER BY g.Gia DESC", "g", f, "t", e));

                    dynamic empty = xl.GetOrCreateSheet("Q7", true);
                    Print("F=" + xl.QuerySql("SELECT COUNT(*) AS n FROM data", empty));
                    """);
                string Seg(string from, string? to) => Between(o, from, to);
                Check(Seg("A=", "B=").Contains("3 | 12 | 2026-11-01"), $"A (date column + blank): {Seg("A=", "B=")}");
                Check(Seg("B=", "C=").Contains("3 | 12"), $"B (merged 2-level header): {Seg("B=", "C=")}");
                Check(Seg("C=", "D=").TrimEnd().EndsWith("6"), $"C (year headers): {Seg("C=", "D=")}");
                Check(Seg("D=", "E=").Contains("5 | 9"), $"D (vietnamese/duplicate headers, sub-range): {Seg("D=", "E=")}");
                Check(Seg("E=", "F=").Contains("EUR | Euro | 27912"), $"E (join): {Seg("E=", "F=")}");
                Check(Seg("F=", null).TrimEnd().EndsWith("0"), $"F (empty sheet): {Seg("F=", null)}");
                Drop("Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7");
            });

            runner.Run("X19 InspectSheetMetadata: sheet ẩn/khóa, Table, ghi chú ô, tên vùng, định dạng có điều kiện, liên kết", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K19", true);
                    xl.WriteValues(ws.Range["A1"], new object[,] { { "Ma", "Gia" }, { "USD", 1.0 }, { "EUR", 2.0 } });
                    ws.ListObjects.Add(1, ws.Range["A1:B3"], Type.Missing, 1).Name = "tblGia";
                    ws.Range["D1"].AddComment("ghi chu kiem tra");
                    doc.Names.Add("VungGia", "=K19!$B$2:$B$3");
                    ws.Range["B2:B3"].FormatConditions.AddDatabar();
                    ws.Hyperlinks.Add(ws.Range["E1"], "https://example.com", Type.Missing, Type.Missing, "link");
                    dynamic h = xl.GetOrCreateSheet("K19h", true); h.Visible = 0;
                    Print(xl.InspectSheetMetadata(ws));
                    """);
                Check(o.Contains("tblGia") && o.Contains("ghi chu kiem tra") && o.Contains("VungGia"), o);
                Check(o.Contains("Conditional Formatting") && o.Contains("Hyperlinks") && o.Contains("K19h (") && o.Contains("ẨN"), o);
                try { Sheet("K19h").Visible = -1; } catch { }
                Drop("K19", "K19h");
                try { wb.Names.Item("VungGia").Delete(); } catch { }
            });

            runner.Run("X20 Hiệu năng: ghi 50.000 ô một lần và QuerySql 20.000 dòng", () =>
            {
                var sw = Stopwatch.StartNew();
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K20", true);
                    var d = new object[20001, 3]; d[0,0] = "Id"; d[0,1] = "Nhom"; d[0,2] = "Val";
                    for (int i = 1; i <= 20000; i++) { d[i,0] = i; d[i,1] = "N" + (i % 5); d[i,2] = 1.5; }
                    xl.WriteValues(ws.Range["A1"], d);
                    Print(xl.QuerySql("SELECT nhom, COUNT(*) AS n, SUM(val) AS s FROM data GROUP BY nhom ORDER BY nhom", ws));
                    """);
                sw.Stop();
                Check(o.Contains("N0 | 4000 | 6000"), o);
                Check(sw.Elapsed < TimeSpan.FromSeconds(30), $"took {sw.Elapsed}");
                Console.WriteLine($"        (thông tin) 60.000 ô + SQL: {sw.Elapsed.TotalSeconds:0.0}s");
                Drop("K20");
            });

            runner.Run("X21 WriteText: code mẫu và dòng bắt đầu bằng = + - @ giữ nguyên dạng chữ (không thành công thức, không #NAME?)", () =>
            {
                var lines = new[] { "@app.route(\"/\")", "= 5", "-x + 1", "=SUM(1,2)", "+ thêm dòng", "regex.exec(str)", "=WEBSERVICE(\"http://x\")" };
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K21", true);
                    Print(xl.WriteText(ws.Range["B2"], "@app.route(\"/\")\n= 5\n-x + 1\n=SUM(1,2)\n+ thêm dòng\nregex.exec(str)\n=WEBSERVICE(\"http://x\")"));
                    """);
                Check(o.Trim() == "7", o);
                dynamic ws = Sheet("K21");
                for (var i = 0; i < lines.Length; i++)
                {
                    dynamic cell = ws.Cells[2 + i, 2];
                    Check(!(bool)cell.HasFormula, $"B{2 + i} became a formula: {cell.Formula}");
                    Check((string)cell.Text == lines[i], $"B{2 + i} shows '{cell.Text}', expected '{lines[i]}'");
                }

                Drop("K21");
            });

            runner.Run("X22 Ô Excel: chữ nhắc WEBSERVICE ghi bình thường; công thức WEBSERVICE chờ người dùng → 'Ghi dạng chữ' hoặc 'Cho phép'; =cmd| luôn bị chặn", () =>
            {
                host.GateTakePending();
                S("""
                    dynamic ws = xl.GetOrCreateSheet("K22", true);
                    ws.Range["A1"].Value2 = "Hàm WEBSERVICE(url) bị chặn khi chưa được phép";
                    ws.Range["A2"].Value2 = "exec(code)";
                    """);
                dynamic ws = Sheet("K22");
                Check((string)ws.Range["A1"].Text == "Hàm WEBSERVICE(url) bị chặn khi chưa được phép", "plain text mentioning WEBSERVICE was not written");

                const string write = """xl.SetFormula2(xl.GetOrCreateSheet("K22").Range["B1"], "=WEBSERVICE(\"http://127.0.0.1:9/x\")");""";
                var err = Fail(write);
                Check(err.Contains("người dùng xác nhận"), err);
                Check((string)ws.Range["B1"].Formula == string.Empty, "B1 was written before the user answered");
                var pending = host.GateTakePending();
                Check(pending is not null, "no pending finding for the chat to ask about");

                using (host.GateGrant(pending!, "AsText"))
                {
                    S(write);
                }

                Check(!(bool)ws.Range["B1"].HasFormula && (string)ws.Range["B1"].Text == "=WEBSERVICE(\"http://127.0.0.1:9/x\")",
                    $"'Ghi dạng chữ' left B1 as formula={ws.Range["B1"].HasFormula} text='{ws.Range["B1"].Text}'");

                ws.Range["B1"].Clear();
                using (host.GateGrant(pending!, "Allow"))
                {
                    S(write);
                }

                Check((bool)ws.Range["B1"].HasFormula, "'Cho phép' did not write the formula");

                var err2 = Fail("""xl.GetOrCreateSheet("K22").Range["C1"].Value2 = "=cmd|' /C calc'!A0";""");
                Check(err2.Contains("luôn bị cấm"), err2);
                Check(host.GateTakePending() is null, "a DDE command must never be offered to the user");
                Check((string)ws.Range["C1"].Formula == string.Empty, "C1 was written");
                Drop("K22");
            });

            runner.Run("X23 Kiểu giá trị COM Excel: (int)Font.Bold (bool), (string)Value2 số, ws.Visible, Bold == -1; SafeSheetName chống trùng; lỗi báo đúng dòng", () =>
            {
                var o = S("""
                    dynamic ws = xl.GetOrCreateSheet("K23", true);
                    ws.Range["A1"].Value2 = 12.5;
                    ws.Range["A2"].Font.Bold = true;
                    int bold = (int)ws.Range["A2"].Font.Bold;
                    int plain = (int)ws.Range["A1"].Font.Bold;
                    string num = (string)ws.Range["A1"].Value2;
                    string empty = (string)ws.Range["A3"].Value2;
                    int visible = (int)ws.Visible;
                    if (ws.Range["A2"].Font.Bold == -1) Print("bold-eq");
                    if (ws.Visible) Print("visible-true");
                    double total = ws.Range["A1"].Value2;
                    Print($"bold={bold} plain={plain} num={num} empty={(empty == null ? "null" : empty)} visible={visible} total={total}");
                    """);
                Check(o.Contains("bold=-1 plain=0 num=12.5 empty=null visible=-1 total=12.5") && o.Contains("bold-eq") && o.Contains("visible-true"), o);

                var o2 = S("""
                    var n1 = xl.SafeSheetName("K23");
                    dynamic a = doc.Worksheets.Add();
                    a.Name = xl.SafeSheetName("Báo cáo: Q1/2026 [bản nháp rất dài cho tên sheet]");
                    dynamic b = doc.Worksheets.Add();
                    b.Name = xl.SafeSheetName("Báo cáo: Q1/2026 [bản nháp rất dài cho tên sheet]");
                    Print($"n1={n1}|a={a.Name}|b={b.Name}");
                    """);
                var a = Between(o2, "|a=", "|b=");
                var b = Between(o2, "|b=", null).Trim();
                Check(o2.Contains("n1=K23 (2)") && a.Length <= 31 && b.Length <= 31 && a != b && b.EndsWith(" (2)", StringComparison.Ordinal), o2);
                Drop(a, b);

                var err = Fail("""
                    dynamic ws = xl.GetOrCreateSheet("K23");
                    ws.Range["B1"].Value2 = "sua";
                    ws.Range["B2"].Value2 = ws.Range["A1"].NoSuchProperty;
                    """);
                Check(err.Contains("Dòng 3:") && err.Contains("NoSuchProperty"), err);
                Check(Sheet("K23").Range["B1"].Value2 is null, "B1 not restored after the failed script");
                Drop("K23");
            });
        }
        finally
        {
            try { wb?.Close(false); } catch { }
            try { app.Quit(); } catch { }
        }
    }
}
