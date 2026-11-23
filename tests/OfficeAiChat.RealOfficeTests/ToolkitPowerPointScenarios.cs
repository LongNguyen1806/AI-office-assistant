using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>Every public ppt.* helper through the agent's script path, with normal, edge and wrong inputs.</summary>
internal static class ToolkitPowerPointScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("PowerPoint.Application", "POWERPNT", runner, "PowerPoint toolkit");
        if (app is null)
        {
            return;
        }

        dynamic? pres = null;
        try
        {
            app.Visible = -1;
            pres = app.Presentations.Add(-1);
            pres.Slides.Add(1, 12);
            dynamic adapter = host.CreateAdapter(app, ui);

            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            string Fail(string code) => Rejected(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            void Reset()
            {
                while ((int)pres.Slides.Count > 1) pres.Slides[(int)pres.Slides.Count].Delete();
                dynamic s = pres.Slides[1];
                while ((int)s.Shapes.Count > 0) s.Shapes[1].Delete();
                try { s.NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text = ""; } catch { }
                s.SlideShowTransition.Hidden = 0;
            }

            runner.Run("PP01 HexColor", () =>
            {
                Check(S("""Print(ppt.HexColor("#FF0000") + "," + ppt.HexColor("#102030"));""").Contains("255,3153936"), "hex");
                Fail("""ppt.HexColor("xyz");""");
            });

            runner.Run("PP02 AddSlide: chèn đầu, cuối, vượt số slide, layout có/không tiêu đề, layout sai", () =>
            {
                Reset();
                var o = S("""
                    dynamic a = ppt.AddSlide(null, 1, "Bia");
                    dynamic b = ppt.AddSlide(1, 2, "Dau tien");
                    dynamic c = ppt.AddSlide(100, 12);
                    dynamic d = ppt.AddSlide(null, 11, "Chi tieu de");
                    Print($"a={a.SlideIndex}:{a.Shapes.Title.TextFrame.TextRange.Text} b={b.SlideIndex}:{b.Shapes.Title.TextFrame.TextRange.Text} c={c.SlideIndex}:{c.Shapes.Count} d={d.Shapes.Title.TextFrame.TextRange.Text} n={doc.Slides.Count}");
                    """);
                Check(o.Contains("a=3:Bia b=1:Dau tien c=4:0 d=Chi tieu de n=5"), o);
                var err = Fail("ppt.AddSlide(null, 99);");
                Check(err.Length > 0, err);
            });

            runner.Run("PP03 DuplicateSlide: bản sao nằm ngay sau, đủ shape; chỉ số sai báo rõ", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = ppt.AddSlide(null, 2, "Goc");
                    dynamic d = ppt.DuplicateSlide(s.SlideIndex);
                    Print($"src={s.SlideIndex} dup={d.SlideIndex} shapes={d.Shapes.Count}/{s.Shapes.Count} title={d.Shapes.Title.TextFrame.TextRange.Text}");
                    """);
                Check(o.Contains("src=2 dup=3 shapes=2/2 title=Goc"), o);
                Check(Fail("ppt.DuplicateSlide(0);").Contains("Chỉ số slide"), "bad index message");
            });

            runner.Run("PP04 SetSlideBackground", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    ppt.SetSlideBackground(s, "#102030");
                    Print($"follow={s.FollowMasterBackground} rgb={s.Background.Fill.ForeColor.RGB}");
                    """);
                Check(o.Contains("follow=0 rgb=3153936"), o);
            });

            runner.Run("PP05 AddTextBox: tiếng Việt, phông, cỡ, đậm, màu, căn giữa, tắt xuống dòng", () =>
            {
                Reset();
                var o = S("""
                    dynamic t = ppt.AddTextBox(doc.Slides[1], 50, 50, 300, 60, "Xin chào Việt Nam", "Arial", 20f, true, "#FF0000", 2, false);
                    dynamic r = t.TextFrame.TextRange;
                    Print($"{r.Text}|{r.Font.Name}|{r.Font.Size}|{r.Font.Bold}|{r.Font.Color.RGB}|{r.ParagraphFormat.Alignment}|{t.TextFrame.WordWrap}");
                    """);
                Check(o.Contains("Xin chào Việt Nam|Arial|20|-1|255|2|0"), o);
            });

            runner.Run("PP06 AddStyledShape: hình oval, nền trong suốt, viền đỏ 2pt, chữ trắng", () =>
            {
                Reset();
                var o = S("""
                    dynamic sh = ppt.AddStyledShape(doc.Slides[1], 9, 10, 10, 100, 50, "none", "#FF0000", 2f, "OK", null, 14f, true, "#FFFFFF");
                    Print($"type={sh.AutoShapeType} fill={sh.Fill.Visible} line={sh.Line.ForeColor.RGB}/{sh.Line.Weight} text={sh.TextFrame.TextRange.Text} color={sh.TextFrame.TextRange.Font.Color.RGB} size={sh.TextFrame.TextRange.Font.Size}");
                    """);
                Check(o.Contains("type=9 fill=0 line=255/2 text=OK color=16777215 size=14"), o);
            });

            runner.Run("PP07 AddStyledTable: màu tiêu đề, nền, sọc, hàng thiếu ô; 21 cột bị từ chối; 100 hàng tràn slide được InspectSlideLayout báo", () =>
            {
                Reset();
                var o = S("""
                    dynamic t = ppt.AddStyledTable(doc.Slides[1], 40, 40, 500, 120, new[] { "Ma", "Gia" }, new[] { new[] { "USD", "25650" }, new[] { "EUR" }, new[] { "JPY", "157" } });
                    dynamic tb = t.Table;
                    Print($"hdr={tb.Cell(1,1).Shape.Fill.ForeColor.RGB} r2={tb.Cell(2,1).Shape.Fill.ForeColor.RGB} r3={tb.Cell(3,1).Shape.Fill.ForeColor.RGB} e={tb.Cell(3,2).Shape.TextFrame.TextRange.Text}| hdrColor={tb.Cell(1,1).Shape.TextFrame.TextRange.Font.Color.RGB}");
                    """);
                Check(o.Contains("hdr=7949855 r2=16777215 r3=16447476 e=| hdrColor=16777215"), o);
                Fail("""ppt.AddStyledTable(doc.Slides[1], 0, 0, 900, 100, Enumerable.Range(1, 21).Select(i => "c" + i).ToArray(), new string[0][]);""");
                Reset();
                var tooMany = Fail("""ppt.AddStyledTable(doc.Slides[1], 40, 40, 500, 200, new[] { "A" }, Enumerable.Range(1, 100).Select(i => new[] { "x" }).ToArray());""");
                Check(tooMany.Contains("74 dòng") && tooMany.Contains("chia sang nhiều slide"), tooMany);
                var big = S("""
                    var rows = Enumerable.Range(1, 74).Select(i => new[] { "Dong " + i, i.ToString() }).ToArray();
                    ppt.AddStyledTable(doc.Slides[1], 40, 40, 500, 200, new[] { "Ten", "So" }, rows);
                    Print(ppt.InspectSlideLayout(doc.Slides[1]));
                    """);
                Check(big.Contains("OUT_OF_BOUNDS"), big);
            });

            runner.Run("PP08 AlignShapes: đủ 9 chế độ cho kết quả đúng tọa độ; tên sai, chế độ sai báo rõ", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    dynamic A = ppt.AddStyledShape(s, 1, 10, 10, 50, 50); A.Name = "A";
                    dynamic B = ppt.AddStyledShape(s, 1, 100, 80, 80, 50); B.Name = "B";
                    dynamic C = ppt.AddStyledShape(s, 1, 400, 30, 60, 40); C.Name = "C";
                    var names = new[] { "A", "B", "C" };
                    void Put() { A.Left = 10; A.Top = 10; A.Width = 50; A.Height = 50; B.Left = 100; B.Top = 80; B.Width = 80; B.Height = 50; C.Left = 400; C.Top = 30; C.Width = 60; C.Height = 40; }
                    string P(float v) => Math.Round(v, 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                    foreach (var mode in new[] { "left", "right", "center", "top", "bottom", "middle", "same_width", "same_height" })
                    {
                        Put();
                        ppt.AlignShapes(s, names, mode);
                        Print($"{mode}: L={P(A.Left)},{P(B.Left)},{P(C.Left)} T={P(A.Top)},{P(B.Top)},{P(C.Top)} W={P(A.Width)},{P(B.Width)},{P(C.Width)} H={P(A.Height)},{P(B.Height)},{P(C.Height)}");
                    }
                    Put();
                    ppt.AlignShapes(s, new[] { "A" }, "center_on_slide");
                    Print($"cos: {P(A.Left)},{P(A.Top)}");
                    """);
                Check(o.Contains("left: L=10,10,10"), o);
                Check(o.Contains("right: L=410,380,400"), o);
                Check(o.Contains("center: L=176.7,161.7,171.7"), o);
                Check(o.Contains("top: L=10,100,400 T=10,10,10"), o);
                Check(o.Contains("bottom: L=10,100,400 T=80,80,90"), o);
                Check(o.Contains("middle: L=10,100,400 T=38.3,38.3,43.3"), o);
                Check(o.Contains("W=50,50,50") && o.Contains("same_height") && o.Contains("H=50,50,50"), o);
                Check(o.Contains("cos: 455,245"), o);
                Check(Fail("""ppt.AlignShapes(doc.Slides[1], new[] { "A", "KhongCo" }, "left");""").Contains("KhongCo"), "unknown shape");
                Check(Fail("""ppt.AlignShapes(doc.Slides[1], new[] { "A", "B" }, "diagonal");""").Contains("không hợp lệ"), "bad mode");
            });

            runner.Run("PP09 DistributeShapes: dọc chia đều; ngang với khoảng cách cố định", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    dynamic A = ppt.AddStyledShape(s, 1, 10, 10, 50, 50); A.Name = "A";
                    dynamic B = ppt.AddStyledShape(s, 1, 10, 100, 50, 50); B.Name = "B";
                    dynamic C = ppt.AddStyledShape(s, 1, 10, 400, 50, 50); C.Name = "C";
                    ppt.DistributeShapes(s, new[] { "A", "B", "C" }, false);
                    Print($"v={A.Top},{B.Top},{C.Top}");
                    A.Left = 10; A.Width = 50; B.Left = 100; B.Width = 80; C.Left = 400; C.Width = 60;
                    ppt.DistributeShapes(s, new[] { "C", "A", "B" }, true, 10);
                    Print($"h={A.Left},{B.Left},{C.Left}");
                    """);
                Check(o.Contains("v=10,205,400"), o);
                Check(o.Contains("h=10,70,160"), o);
            });

            runner.Run("PP10 RestyleDeckFonts: chữ trong nhóm hình, bảng, hộp chữ; chỉ nâng cỡ nhỏ; đổi màu", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    dynamic t1 = ppt.AddTextBox(s, 10, 10, 200, 40, "nho", null, 10f); t1.Name = "t1";
                    dynamic t2 = ppt.AddTextBox(s, 10, 60, 200, 40, "lon", null, 24f); t2.Name = "t2";
                    dynamic g = s.Shapes.Range(new object[] { "t1", "t2" }).Group();
                    ppt.AddStyledTable(s, 300, 10, 200, 80, new[] { "A" }, new[] { new[] { "1" } });
                    ppt.AddTextBox(s, 10, 200, 200, 40, "rieng", "Times New Roman", 12f);
                    int n = ppt.RestyleDeckFonts("Arial", 14f, "#333333");
                    dynamic i1 = g.GroupItems[1].TextFrame.TextRange.Font; dynamic i2 = g.GroupItems[2].TextFrame.TextRange.Font;
                    dynamic cell = s.Shapes[2].Table.Cell(2, 1).Shape.TextFrame.TextRange.Font;
                    Print($"n={n} g1={i1.Name}/{i1.Size}/{i1.Color.RGB} g2={i2.Size} cell={cell.Name} last={s.Shapes[3].TextFrame.TextRange.Font.Name}/{s.Shapes[3].TextFrame.TextRange.Font.Size}");
                    """);
                Check(o.Contains("g1=Arial/14/3355443 g2=24 cell=Arial last=Arial/14"), o);
            });

            runner.Run("PP11 SetNotes: slide trống, ghi đè, tiếng Việt", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    ppt.SetNotes(s, "Ghi chú cũ");
                    ppt.SetNotes(s, "Nói về số liệu quý 4");
                    Print("notes=" + s.NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text);
                    """);
                Check(o.Contains("notes=Nói về số liệu quý 4"), o);
            });

            runner.Run("PP12 InspectSlideLayout: slide bình thường không báo nhầm; đè nhau, ra ngoài slide thì báo", () =>
            {
                Reset();
                var normal = S("""
                    dynamic s = ppt.AddSlide(null, 2, "Tieu de ngan");
                    s.Shapes[2].TextFrame.TextRange.Text = "Y mot\rY hai\rY ba";
                    Print(ppt.InspectSlideLayout(s));
                    """);
                Check(!normal.Contains("TEXT_OVERFLOW") && !normal.Contains("OVERLAP") && !normal.Contains("OUT_OF_BOUNDS"), $"false alarm: {normal}");
                Reset();
                var bad = S("""
                    dynamic s = doc.Slides[1];
                    ppt.AddTextBox(s, 50, 50, 200, 60, "Hop mot");
                    ppt.AddTextBox(s, 80, 60, 200, 60, "Hop hai");
                    ppt.AddStyledShape(s, 1, -50, 100, 100, 50, null, null, null, "Ngoai");
                    Print(ppt.InspectSlideLayout(s));
                    """);
                Check(bad.Contains("OVERLAP") && bad.Contains("OUT_OF_BOUNDS"), bad);
            });

            runner.Run("PP13 InspectDeckOutline: tiêu đề, slide ẩn, có ghi chú, slide không tiêu đề lấy chữ đầu", () =>
            {
                Reset();
                var o = S("""
                    dynamic a = ppt.AddSlide(null, 1, "Mo dau");
                    dynamic b = ppt.AddSlide(null, 12);
                    ppt.AddTextBox(b, 10, 10, 300, 40, "Chu dau tien tren slide");
                    b.SlideShowTransition.Hidden = -1;
                    ppt.SetNotes(a, "ghi chu");
                    Print(ppt.InspectDeckOutline());
                    """);
                Check(o.Contains("Slide 2: \"Mo dau\"") && o.Contains("[Notes]"), o);
                Check(o.Contains("Slide 3 [ẨN]: \"Chu dau tien tren slide\""), o);
            });

            runner.Run("PP14 Slide về bảo mật/code: chữ =cmd|, WEBSERVICE, INCLUDETEXT, exec(, link ghi nguyên văn (PowerPoint không có công thức)", () =>
            {
                Reset();
                const string body = "=cmd|' /C calc'!A0 | =WEBSERVICE(\"http://x\") | INCLUDETEXT | exec(code) | https://example.com";
                var o = S("""
                    dynamic s = ppt.AddSlide(null, 12);
                    dynamic box = ppt.AddTextBox(s, 20, 20, 600, 80, "=cmd|' /C calc'!A0 | =WEBSERVICE(\"http://x\") | INCLUDETEXT | exec(code) | https://example.com");
                    ppt.SetNotes(s, "Ghi chú: =cmd|' /C calc'!A0");
                    s.Shapes[1].TextFrame.TextRange.InsertAfter(" | thêm");
                    Print(box.TextFrame.TextRange.Text);
                    """);
                Check(o.Contains(body + " | thêm"), o);
            });

            runner.Run("PP15 Kiểu giá trị COM PowerPoint: if (shape.HasTable), !HasTable, (bool)/(int) MsoTriState, Bold == true; lỗi báo đúng dòng", () =>
            {
                Reset();
                var o = S("""
                    dynamic s = doc.Slides[1];
                    dynamic box = s.Shapes.AddTextbox(1, 20, 20, 300, 40);
                    box.TextFrame.TextRange.Text = "Chu";
                    box.TextFrame.TextRange.Font.Bold = -1;
                    dynamic tbl = s.Shapes.AddTable(2, 2, 20, 100, 300, 80);
                    if (tbl.HasTable) Print("tbl-has-table");
                    if (!box.HasTable) Print("box-no-table");
                    bool hasText = (bool)box.TextFrame.HasText;
                    int bold = (int)box.TextFrame.TextRange.Font.Bold;
                    if (box.TextFrame.TextRange.Font.Bold == true) Print("bold-true");
                    Print($"hasText={hasText} bold={bold} tables={(tbl.HasTable && box.HasTextFrame ? 1 : 0)}");
                    """);
                Check(o.Contains("tbl-has-table") && o.Contains("box-no-table") && o.Contains("bold-true") &&
                      o.Contains("hasText=True bold=-1 tables=1"), o);

                var err = Fail("""
                    dynamic s = doc.Slides[1];
                    s.Shapes[1].TextFrame.TextRange.Text = "da sua";
                    var x = s.Shapes[1].NoSuchProperty;
                    """);
                Check(err.Contains("Dòng 3:") && err.Contains("NoSuchProperty"), err);
                Check((string)pres.Slides[1].Shapes[1].TextFrame.TextRange.Text == "Chu", "text not restored after the failed script");
            });
        }
        finally
        {
            try { if (pres is not null) { pres.Saved = -1; pres.Close(); } } catch { }
            try { app.Quit(); } catch { }
        }
    }
}
