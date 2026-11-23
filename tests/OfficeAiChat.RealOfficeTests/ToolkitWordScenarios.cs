using System.Diagnostics;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>Every public wd.* helper through the agent's script path, with normal, edge and wrong inputs.</summary>
internal static class ToolkitWordScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Word.Application", "WINWORD", runner, "Word toolkit");
        if (app is null)
        {
            return;
        }

        dynamic? doc = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = 0;
            doc = app.Documents.Add();
            dynamic adapter = host.CreateAdapter(app, ui);

            string S(string code) => Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            string Fail(string code) => Rejected(Await(adapter.ExecuteOfficeScriptAsync(code, null)), "script");
            string Text() => ((string)doc.Content.Text).Replace("\a", string.Empty);
            void Reset(string text = "")
            {
                doc.TrackRevisions = false;
                try { doc.Revisions.AcceptAll(); } catch { }
                doc.Content.Delete();
                try { while ((int)doc.Sections.Count > 1) doc.Sections[2].Range.Delete(); } catch { }
                foreach (int k in new[] { 1, 2, 3 })
                {
                    try { doc.Sections[1].Headers[k].Range.Text = ""; } catch { }
                    try { doc.Sections[1].Footers[k].Range.Text = ""; } catch { }
                }

                try { doc.Sections[1].PageSetup.DifferentFirstPageHeaderFooter = 0; } catch { }
                if (text.Length > 0) doc.Content.Text = text;
            }

            runner.Run("WD01 HexColor: #RRGGBB, #RGB, sai định dạng", () =>
            {
                var o = S("""Print(wd.HexColor("#FF0000") + "," + wd.HexColor("0F0") + "," + wd.HexColor("#0000ff"));""");
                Check(o.Contains("255,65280,16711680"), o);
                Fail("""wd.HexColor("#12");""");
            });

            runner.Run("WD02 InspectStyles: đếm Heading, font, lề", () =>
            {
                Reset("Tieu de\rDoan mot\rDoan hai");
                doc.Paragraphs[1].Style = -2;
                var o = S("Print(wd.InspectStyles());");
                Check(o.Contains("H1: 1") && o.Contains("Body: 2") && o.Contains("Lề (cm)"), o);
            });

            runner.Run("WD03 InspectTables / ReadTable: ô gộp ngang, gộp dọc, bảng lồng — không mất chữ, không lệch cột", () =>
            {
                Reset("Truoc bang");
                dynamic r = doc.Range((int)doc.Content.End - 1, (int)doc.Content.End - 1);
                r.InsertParagraphAfter();
                dynamic t = doc.Tables.Add(doc.Paragraphs[2].Range, 3, 3);
                t.Cell(1, 1).Range.Text = "AB"; t.Cell(1, 3).Range.Text = "C";
                t.Cell(2, 1).Range.Text = "x"; t.Cell(2, 2).Range.Text = "y"; t.Cell(2, 3).Range.Text = "dọc";
                t.Cell(3, 1).Range.Text = "p"; t.Cell(3, 2).Range.Text = "q";
                t.Cell(1, 1).Merge(t.Cell(1, 2));
                t.Cell(2, 3).Merge(t.Cell(3, 3));
                dynamic inner = t.Cell(3, 2).Tables.Add(t.Cell(3, 2).Range, 1, 1);
                inner.Cell(1, 1).Range.Text = "q";
                var o = S("""
                    Print(wd.InspectTables());
                    string[,] m = wd.ReadTable(doc.Tables[1]);
                    Print($"dims={m.GetLength(0)}x{m.GetLength(1)}");
                    for (int r = 0; r < m.GetLength(0); r++) Print("row" + r + "=" + string.Join("|", Enumerable.Range(0, m.GetLength(1)).Select(c => m[r, c])));
                    """);
                Check(o.Contains("Bảng #1: 3x3") && o.Contains("có ô gộp") && o.Contains("1 bảng lồng"), o);
                Check(o.Contains("row0=AB||C"), $"row 0 misaligned after horizontal merge: {o}");
                Check(o.Contains("row1=x|y|dọc") && o.Contains("row2=p|q|"), o);
            });

            runner.Run("WD04 SetPageMarginsCm: 2 section, ngang rồi dọc lại; lề sai bị từ chối", () =>
            {
                Reset("Trang 1");
                doc.Range((int)doc.Content.End - 1, (int)doc.Content.End - 1).InsertBreak(2);
                doc.Content.InsertAfter("Trang 2");
                var o = S("""
                    wd.SetPageMarginsCm(2.0, 2.5, 3.0, 1.5, true);
                    dynamic a = doc.Sections[1].PageSetup; dynamic b = doc.Sections[2].PageSetup;
                    Print($"L: {a.Orientation}{b.Orientation} top={a.TopMargin / 28.3465:0.00} bot={b.BottomMargin / 28.3465:0.00} left={a.LeftMargin / 28.3465:0.00} w={a.PageWidth > a.PageHeight}");
                    wd.SetPageMarginsCm(2.0, 2.0, 3.0, 1.5, false);
                    Print($"P: {doc.Sections[1].PageSetup.Orientation}{doc.Sections[2].PageSetup.Orientation} w={doc.Sections[1].PageSetup.PageWidth < doc.Sections[1].PageSetup.PageHeight}");
                    """);
                Check(o.Contains("L: 11 top=2.00 bot=2.50 left=3.00 w=True"), o);
                Check(o.Contains("P: 00 w=True"), o);
                Fail("wd.SetPageMarginsCm(20, 2, 2, 2);");
            });

            runner.Run("WD05 FormatRange: đủ tham số trên cả đoạn; chỉ vài ký tự thì phông chỉ đổi phần đó", () =>
            {
                Reset("Doan van mau de dinh dang\rDoan hai");
                var o = S("""
                    wd.FormatRange(doc.Paragraphs[1].Range, "Arial", 14f, true, true, true, "#FF0000", 3, 1.5f, 6f, 12f, 1.0f);
                    dynamic p = doc.Paragraphs[1];
                    Print($"f={p.Range.Font.Name} {p.Range.Font.Size} b={p.Range.Font.Bold} i={p.Range.Font.Italic} u={p.Range.Font.Underline} c={p.Range.Font.Color} a={p.Alignment} ls={p.LineSpacing} sb={p.SpaceBefore} sa={p.SpaceAfter} fi={p.FirstLineIndent / 28.3465:0.0}");
                    wd.FormatRange(doc.Range(doc.Paragraphs[2].Range.Start, doc.Paragraphs[2].Range.Start + 4), bold: true);
                    Print($"part={doc.Paragraphs[2].Range.Characters[1].Bold}{doc.Paragraphs[2].Range.Characters[4].Bold} rest={doc.Paragraphs[2].Range.Characters[6].Bold}");
                    """);
                Check(o.Contains("f=Arial 14 b=-1 i=-1 u=1 c=255 a=3 ls=18 sb=6 sa=12 fi=1.0"), o);
                Check(o.Contains("part=-1-1 rest=0"), o);
            });

            runner.Run("WD06 ApplyHeading: đoạn giữa, đoạn cuối, không đổi chữ, vị trí trống cuối tài liệu", () =>
            {
                Reset("A\rB\rC");
                var o = S("""
                    wd.ApplyHeading(doc.Paragraphs[2].Range, 1, "Tieu de giua");
                    wd.ApplyHeading(doc.Paragraphs[3].Range, 2, "Tieu de cuoi");
                    wd.ApplyHeading(doc.Paragraphs[1].Range, 3);
                    Print($"n={doc.Paragraphs.Count} lv={doc.Paragraphs[1].OutlineLevel}{doc.Paragraphs[2].OutlineLevel}{doc.Paragraphs[3].OutlineLevel}");
                    """);
                Check(Text() == "A\rTieu de giua\rTieu de cuoi\r", Text().Replace("\r", "|"));
                Check(o.Contains("n=3 lv=312"), o);

                Reset("Doan dau");
                S("""wd.ApplyHeading(doc.Range(doc.Content.End - 1, doc.Content.End - 1), 1, "Muc moi");""");
                Check(Text() == "Doan dau\rMuc moi\r", $"heading appended at the end merged into the previous paragraph: {Text().Replace("\r", "|")}");
            });

            runner.Run("WD07 CreateStyledTable: cuối tài liệu, tài liệu trống, hàng thiếu ô/null, màu tiêu đề, 31 cột bị từ chối", () =>
            {
                Reset("Bao cao");
                var o = S("""
                    var t = wd.CreateStyledTable(doc.Range(doc.Content.End - 1, doc.Content.End - 1), new[] { "Ma", "Ten", "Gia" }, new[] { new[] { "USD", "Do la", "25650" }, new[] { "EUR" }, new string[] { null, "x", null } }, fontName: "Arial", fontSize: 11f);
                    Print($"rows={t.Rows.Count} hdr={t.Cell(1,1).Shading.BackgroundPatternColor} c32={t.Cell(3,2).Range.Text.TrimEnd('\r','\a')}| font={t.Range.Font.Name} repeat={t.Rows[1].HeadingFormat}");
                    """);
                Check(Text().StartsWith("Bao cao\r"), Text().Replace("\r", "|"));
                Check(o.Contains("rows=4 hdr=7949855 c32=|") && o.Contains("font=Arial repeat=-1"), o);

                Reset();
                S("""wd.CreateStyledTable(doc.Content, new[] { "A" }, new[] { new[] { "1" } });""");
                Check((int)doc.Tables.Count == 1, "table in empty document");
                Fail("""wd.CreateStyledTable(doc.Content, Enumerable.Range(1, 31).Select(i => "c" + i).ToArray(), new string[0][]);""");
            });

            runner.Run("WD08 StyleTable trên bảng có sẵn: dòng sọc đúng hàng, lặp tiêu đề", () =>
            {
                Reset("x");
                dynamic t = doc.Tables.Add(doc.Paragraphs[1].Range, 5, 2);
                var o = S("""
                    dynamic t = doc.Tables[1];
                    wd.StyleTable(t);
                    Print($"r2={t.Rows[2].Shading.BackgroundPatternColor} r3={t.Rows[3].Shading.BackgroundPatternColor} r5={t.Rows[5].Shading.BackgroundPatternColor} hdr={t.Rows[1].HeadingFormat}");
                    """);
                Check(o.Contains("r3=16447476") && o.Contains("r5=16447476") && !o.Contains("r2=16447476") && o.Contains("hdr=-1"), o);
            });

            runner.Run("WD09 ReplaceAll: phân biệt hoa thường, nguyên từ, phạm vi 1 đoạn, a→aa, xóa, xuống dòng, ký tự đặc biệt, trong bảng", () =>
            {
                Reset("abc Abc abcd\rgia 50% (x) a?b x^2\rabc cuoi");
                var o = S("""
                    Print("case=" + wd.ReplaceAll("Abc", "Q", true));
                    Print("word=" + wd.ReplaceAll("abc", "W", false, true));
                    Print("scope=" + wd.ReplaceAll("W", "S", false, false, doc.Paragraphs[3].Range));
                    Print("grow=" + wd.ReplaceAll("50%", "50% 50%"));
                    Print("special=" + wd.ReplaceAll("(x)", "[x]") + wd.ReplaceAll("a?b", "AB") + wd.ReplaceAll("x^2", "x²"));
                    Print("del=" + wd.ReplaceAll("gia ", ""));
                    Print("lines=" + wd.ReplaceAll("cuoi", "dong1\ndong2"));
                    """);
                var text = Text();
                Check(o.Contains("case=1") && o.Contains("word=2") && o.Contains("scope=1"), o);
                Check(text.StartsWith("W Q abcd\r"), text.Replace("\r", "|"));
                Check(text.Contains("50% 50% [x] AB x²"), text.Replace("\r", "|"));
                Check(o.Contains("grow=1") && o.Contains("special=111") && o.Contains("del=1") && o.Contains("lines=1"), o);
                Check(text.EndsWith("S dong1\rdong2\r"), text.Replace("\r", "|"));

                Reset("x");
                dynamic t = doc.Tables.Add(doc.Paragraphs[1].Range, 1, 2);
                t.Cell(1, 1).Range.Text = "{MA}"; t.Cell(1, 2).Range.Text = "{MA} {MA}";
                var o2 = S("""Print("tbl=" + wd.ReplaceAll("{MA}", "USD"));""");
                Check(o2.Contains("tbl=3") && !Text().Contains("{MA}"), o2 + Text());
            });

            runner.Run("WD10 ReplaceAll khi đang bật Track Changes: đếm đúng, không lặp vô hạn", () =>
            {
                Reset("a b a b a");
                doc.TrackRevisions = true;
                var sw = Stopwatch.StartNew();
                var o = S("""Print("n=" + wd.ReplaceAll("a", "X"));""");
                sw.Stop();
                doc.Revisions.AcceptAll();
                doc.TrackRevisions = false;
                Check(o.Contains("n=3"), $"{o} → {Text()}");
                Check(Text() == "X b X b X\r", Text());
                Check(sw.Elapsed < TimeSpan.FromSeconds(10), $"took {sw.Elapsed}");
            });

            runner.Run("WD11 SetHeaderFooter: đầu/chân trang, số trang giữa, trang đầu khác, gọi lại không nhân đôi số trang", () =>
            {
                Reset("Trang 1");
                var o = S("""
                    wd.SetHeaderFooter("CONG TY ABC", "Tai lieu noi bo", true, 1, true);
                    wd.SetHeaderFooter("CONG TY ABC", "Tai lieu noi bo", true, 1, true);
                    dynamic s = doc.Sections[1];
                    int pages = 0; foreach (dynamic f in s.Footers[1].Range.Fields) if ((int)f.Type == 33) pages++;
                    dynamic lastPara = s.Footers[1].Range.Paragraphs[s.Footers[1].Range.Paragraphs.Count];
                    Print($"h={s.Headers[1].Range.Text.Trim()}|f={s.Footers[1].Range.Text.Trim()}|pn={pages}|first={s.PageSetup.DifferentFirstPageHeaderFooter}|align={lastPara.Alignment}");
                    """);
                Check(o.Contains("h=CONG TY ABC|f=") && Between(o, "|f=", "|pn=").Contains("Tai lieu noi bo") && o.Contains("pn=1|first=-1|align=1"), o);
            });

            runner.Run("WD12 InsertToc: mục lục đầu tài liệu, đủ Heading 1–2, bỏ Heading 3 khi lowerLevel=2", () =>
            {
                Reset("Chuong 1\rNoi dung\rMuc 1.1\rNoi dung\rTieu muc 1.1.1\rNoi dung");
                doc.Paragraphs[1].Style = -2; doc.Paragraphs[3].Style = -3; doc.Paragraphs[5].Style = -4;
                var o = S("""
                    wd.InsertToc(doc.Range(0, 0), 1, 2, true);
                    dynamic toc = doc.TablesOfContents[1];
                    Print($"n={doc.TablesOfContents.Count}|{toc.Range.Text.Replace("\r", "/")}");
                    """);
                Check(o.Contains("n=1|") && o.Contains("Chuong 1") && o.Contains("Muc 1.1") && !Between(o, "n=1|", null).Contains("Tieu muc 1.1.1"), o);
                Check(Text().Contains("Chuong 1\rNoi dung"), "headings must stay after the TOC");
            });

            runner.Run("WD13 InsertMarkdown: chèn giữa tài liệu, 2 danh sách số tách nhau (đánh lại từ 1), bảng liền đoạn, quote, màu heading, tài liệu dài", () =>
            {
                Reset("Mo dau\rKet thuc");
                var o = S("""
                    Print(wd.InsertMarkdown("## Phan giua\n\nDoan giua.", doc.Paragraphs[1].Range));
                    """);
                Check(Text() == "Mo dau\rPhan giua\rDoan giua.\rKet thuc\r", Text().Replace("\r", "|"));

                Reset();
                var md = "1. Mot\\n2. Hai\\n\\nDoan chen.\\n\\n1. Ba\\n2. Bon\\n\\n| A | B |\\n|---|---|\\n| 1 | 2 |\\n\\nSau bang.\\n\\n> Trich dan\\n\\n# Tieu de do";
                var o2 = S($$"""Print(wd.InsertMarkdown("{{md}}", replaceDocument: true, headingColorHex: "#C00000"));""");
                string ListString(int i) => (string)doc.Paragraphs[i].Range.ListFormat.ListString;
                Check(ListString(1) == "1." && ListString(2) == "2.", $"first list: {ListString(1)} {ListString(2)}");
                Check(ListString(4) == "1.", $"second numbered list continued instead of restarting: '{ListString(4)}'");
                Check((int)doc.Tables.Count == 1 && Text().Contains("Sau bang."), Text().Replace("\r", "|"));
                dynamic last = doc.Paragraphs[(int)doc.Paragraphs.Count];
                Check((int)last.OutlineLevel == 1 && (int)last.Range.Font.Color == 192, $"heading color {last.Range.Font.Color}");
                Check(!o2.Contains("Cảnh báo"), o2);

                var big = string.Join("\\n\\n", Enumerable.Range(1, 150).Select(i => $"Doan so {i} voi **dam** va *nghieng*."));
                var sw = Stopwatch.StartNew();
                var o3 = S($$"""Print(wd.InsertMarkdown("{{big}}", replaceDocument: true));""");
                sw.Stop();
                Check(o3.Contains("150 đoạn"), o3);
                Check(sw.Elapsed < TimeSpan.FromSeconds(30), $"150 paragraphs took {sw.Elapsed}");
                Console.WriteLine($"        (thông tin) 150 đoạn Markdown: {sw.Elapsed.TotalSeconds:0.0}s");
                Check(S("""Print(wd.InsertMarkdown("   "));""").Contains("Không có nội dung"), "empty markdown");
            });

            runner.Run("WD14 Tài liệu nhắc WEBSERVICE/INCLUDETEXT/DDE + code mẫu (exec, EXEC, @decorator, link) ghi NGUYÊN VĂN; bảng sau Heading không dính kiểu Heading", () =>
            {
                Reset();
                var o = S("""
                    var md = "# Bảo mật\n\nAdd-in chặn công thức/field nguy hiểm (`WEBSERVICE`, `FILTERXML`, `RTD`, `INCLUDETEXT`, `DDE`/`DDEAUTO`, `Web.Contents`).\n\n" +
                             "## Ví dụ code\n\n| Ngôn ngữ | Mã |\n|---|---|\n| Python | exec(code) |\n| SQL | EXEC(@sql) |\n\n" +
                             "Công thức mẫu: =WEBSERVICE(\"http://x\") và =cmd|' /C calc'!A0";
                    Print(wd.InsertMarkdown(md, replaceDocument: true));
                    doc.Content.InsertAfter("\r@app.route(\"/\")\rregex.exec(str)\rXem https://example.com và \\\\server\\share");
                    dynamic top = doc.Range(0, 0);
                    top.Text = "INCLUDETEXT \"C:\\x.docx\" (chỉ là chữ)\r";
                    """);
                var text = Text();
                foreach (var expected in new[]
                         {
                             "WEBSERVICE, FILTERXML, RTD, INCLUDETEXT, DDE/DDEAUTO, Web.Contents", "exec(code)", "EXEC(@sql)",
                             "=WEBSERVICE(\"http://x\")", "=cmd|' /C calc'!A0", "@app.route(\"/\")", "regex.exec(str)",
                             "https://example.com", "\\\\server\\share", "INCLUDETEXT \"C:\\x.docx\" (chỉ là chữ)"
                         })
                {
                    Check(text.Contains(expected), $"missing verbatim text '{expected}' in: {text.Replace("\r", "|")}");
                }

                Check((int)doc.Fields.Count == 0, $"plain text became {doc.Fields.Count} field(s)");
                Check((int)doc.Tables.Count == 1, o);
                int outline = (int)doc.Tables[1].Cell(2, 1).Range.ParagraphFormat.OutlineLevel;
                Check(outline == 10, $"table after '## Ví dụ code' has outline level {outline} (Heading style leaked into the cells)");
            });

            runner.Run("WD15 Field INCLUDETEXT: dừng chờ người dùng (tài liệu nguyên trạng) → cho phép thì tạo field; DDEAUTO luôn bị chặn, không hỏi", () =>
            {
                Reset("Noi dung goc");
                host.GateTakePending();
                const string addField = """doc.Fields.Add(doc.Paragraphs[1].Range, -1, "INCLUDETEXT \"C:\\khong-co\\x.docx\"", false);""";
                var err = Fail(addField);
                Check(err.Contains("người dùng xác nhận"), err);
                Check((int)doc.Fields.Count == 0 && Text() == "Noi dung goc\r", $"document changed: {Text()}");
                var pending = host.GateTakePending();
                Check(pending is not null, "no pending finding for the chat to ask about");

                using (host.GateGrant(pending!, "Allow"))
                {
                    S(addField);
                }

                Check((int)doc.Fields.Count == 1, $"fields after approval: {doc.Fields.Count}");

                Reset("Noi dung goc");
                var err2 = Fail("""doc.Fields.Add(doc.Paragraphs[1].Range, -1, "DDEAUTO c:\\windows\\system32\\cmd.exe \"/k calc\"", false);""");
                Check(err2.Contains("luôn bị cấm"), err2);
                Check(host.GateTakePending() is null, "a program-running field must never be offered to the user");
                Check((int)doc.Fields.Count == 0, "DDEAUTO field was created");
            });

            runner.Run("WD16 Kiểu giá trị COM Word: (int)Bold, (bool)/(int)Information(12), Bold == false chạy được; lỗi báo đúng dòng + gợi ý", () =>
            {
                Reset("Doan thuong\rDoan hai");
                var o = S("""
                    dynamic r = doc.Paragraphs[1].Range;
                    int b = (int)r.Font.Bold;
                    bool inTable = (bool)r.Information(12);
                    int inTableAsInt = (int)r.Information(12);
                    if (r.Font.Bold == false) Print("notbold");
                    if (!r.Font.Bold) Print("not2");
                    string text = r.Text;
                    double size = r.Font.Size;
                    Print($"b={b} t={inTable} ti={inTableAsInt} size={size} len={text.Length}");
                    """);
                Check(o.Contains("b=0 t=False ti=0") && o.Contains("notbold") && o.Contains("not2") && o.Contains("len=12"), o);

                var before = Text();
                var err = Fail("""
                    var a = doc.Paragraphs.Count;
                    doc.Paragraphs[1].Range.Text = "da sua";
                    var x = doc.Paragraphs[1].Range.Font.NoSuchProperty;
                    """);
                Check(err.Contains("Dòng 3:") && err.Contains("NoSuchProperty") && err.Contains("Gợi ý:"), err);
                Check(Text() == before, $"document not restored: {Text()}");
            });

            runner.Run("WD18 InsertMarkdown (một lệnh InsertXML): font/cỡ/màu, giãn dòng, căn đều, trích dẫn, danh sách lồng, 2 bảng liền nhau, ngắt trang, ký tự đặc biệt, tab, xuống dòng cứng, code cuối", () =>
            {
                Reset("Mo dau");
                var o = S("""
                    var md = "# Chuong **dam** mot\n\nDoan `a<b>&c` \"q\" 'x'\tTab\\\nxuong dong\n\n> Trich dan\n\n- a\n  - b\n- c\n\n1. mot\n2. hai\n\n| X | Y |\n|---|---|\n| 1 | 2 |\n\n| P | Q |\n|---|---|\n| 3 | 4 |\n\n\\pagebreak\n\n## Sau ngat trang\n\n```\nlast code\n```";
                    Print(wd.InsertMarkdown(md, null, false, "Segoe UI", 10.5f, "#1F2937", "#1F4E79", 1.2f, 4.5f, true));
                    """);
                Check(o.Contains("2 heading") && o.Contains("2 bảng") && o.Contains("1 khối code") && !o.Contains("Cảnh báo"), o);

                var paras = Enumerable.Range(1, (int)doc.Paragraphs.Count).Select(i => doc.Paragraphs[i]).ToList();
                dynamic? Find(string start) => paras.FirstOrDefault(p => ((string)p.Range.Text).StartsWith(start, StringComparison.Ordinal));
                Check(((string)paras[0].Range.Text).StartsWith("Mo dau"), "original first paragraph moved");

                dynamic h1 = Find("Chuong")!;
                Check((int)h1.OutlineLevel == 1 && (string)h1.Range.Font.Name == "Segoe UI" && (int)h1.Range.Font.Color == 0x794E1F, $"H1 outline={h1.OutlineLevel} font={h1.Range.Font.Name} color={h1.Range.Font.Color}");
                int damAt = ((string)h1.Range.Text).IndexOf("dam", StringComparison.Ordinal);
                Check((int)doc.Range((int)h1.Range.Start + damAt, (int)h1.Range.Start + damAt + 3).Font.Bold == -1, "bold inside heading");

                dynamic body = Find("Doan")!;
                var bodyText = (string)body.Range.Text;
                Check(bodyText.StartsWith("Doan a<b>&c \"q\" 'x'\tTab\vxuong dong", StringComparison.Ordinal), $"special characters / tab / hard break: {bodyText.Replace("\v", "\\v").Replace("\t", "\\t")}");
                dynamic pf = body.Range.ParagraphFormat;
                Check(Math.Abs((float)body.Range.Font.Size - 10.5f) < 0.01 && (int)pf.LineSpacingRule == 5 && Math.Abs((float)pf.LineSpacing - 14.4f) < 0.05 &&
                      Math.Abs((float)pf.SpaceAfter - 4.5f) < 0.05 && (int)pf.Alignment == 3,
                    $"body size={body.Range.Font.Size} rule={pf.LineSpacingRule} line={pf.LineSpacing} after={pf.SpaceAfter} align={pf.Alignment}");
                Check((int)doc.Range((int)body.Range.Start, (int)body.Range.Start + 1).Font.Color == 0x37291F,
                    $"body text colour {doc.Range((int)body.Range.Start, (int)body.Range.Start + 1).Font.Color}");
                Check((string)doc.Range((int)body.Range.Start + 5, (int)body.Range.Start + 6).Font.NameAscii == "Consolas", "inline code font");

                dynamic quote = Find("Trich dan")!;
                Check(Math.Abs((float)quote.Range.ParagraphFormat.LeftIndent - 28.35f) < 0.2 && (int)quote.Range.Font.Italic == -1, "quote indent / italic");

                dynamic a = Find("a\r")!, b = Find("b\r")!, c = Find("c\r")!;
                Check((int)a.Range.ListFormat.ListType != 0 && (int)b.Range.ListFormat.ListLevelNumber == 2 && (int)c.Range.ListFormat.ListLevelNumber == 1,
                    $"nested bullets: a={a.Range.ListFormat.ListType} b level={b.Range.ListFormat.ListLevelNumber} c level={c.Range.ListFormat.ListLevelNumber}");
                Check((string)Find("mot")!.Range.ListFormat.ListString == "1." && (string)Find("hai")!.Range.ListFormat.ListString == "2.", "numbered list");

                Check((int)doc.Tables.Count == 2, $"tables: {doc.Tables.Count} (two tables in a row merged?)");
                dynamic t1 = doc.Tables[1];
                Check((int)t1.Rows[1].Range.Font.Bold == -1 && (int)t1.Rows[1].Shading.BackgroundPatternColor == 0x794E1F && (int)t1.Rows[1].HeadingFormat == -1,
                    "table header styling");
                Check((int)t1.Cell(2, 1).Range.ParagraphFormat.OutlineLevel == 10, "table cells took a heading style");

                dynamic h2 = Find("Sau ngat trang")!;
                Check((int)h2.OutlineLevel == 2 && (int)h2.Range.ParagraphFormat.PageBreakBefore == -1, $"page break before heading 2: {h2.Range.ParagraphFormat.PageBreakBefore}");
                dynamic last = paras.Last();
                Check(((string)last.Range.Text).StartsWith("last code") && (int)last.Range.ParagraphFormat.Shading.BackgroundPatternColor == 0xF9F5F1,
                    $"last paragraph: {last.Range.Text} shading {last.Range.ParagraphFormat.Shading.BackgroundPatternColor}");

                doc.Bookmarks.ShowHidden = true;
                var leftover = new List<string>();
                foreach (dynamic bm in doc.Bookmarks) if (((string)bm.Name).StartsWith("_OfficeAiMd")) leftover.Add((string)bm.Name);
                doc.Bookmarks.ShowHidden = false;
                Check(leftover.Count == 0, $"helper bookmarks left: {string.Join(",", leftover)}");
                Check((int)doc.Fields.Count == 0, "text became a field");
            });

            runner.Run("WD19 InsertMarkdown đường dự phòng (ghi từng đoạn) vẫn cho cùng kết quả", () =>
            {
                var flag = host.Adapters.GetType("OfficeAiChat.Adapters.Scripting.WordScriptToolkit", throwOnError: true)!
                    .GetField("DisableXmlInsertForTests", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
                flag.SetValue(null, true);
                try
                {
                    Reset("Mo dau\rKet thuc");
                    var o = S("""
                        Print(wd.InsertMarkdown("## Phan giua\n\nDoan `x` giua.\n\n- a\n- b\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n```\ncode\n```", doc.Paragraphs[1].Range));
                        """);
                    Check(o.Contains("1 heading") && o.Contains("2 mục danh sách") && o.Contains("1 bảng") && o.Contains("1 khối code"), o);
                    var t = Text();
                    Check(t.StartsWith("Mo dau\rPhan giua\rDoan x giua.\ra\rb\r") && t.EndsWith("code\rKet thuc\r"), t.Replace("\r", "|"));
                    Check((int)doc.Tables.Count == 1 && (int)doc.Paragraphs[2].OutlineLevel == 2, "heading / table");
                }
                finally
                {
                    flag.SetValue(null, false);
                }
            });

            runner.Run("WD17 InsertMarkdown khối ```code```: mỗi dòng một đoạn Consolas nền xám, giữ thụt lề; `code` ngắn; bảng columnWidthsPercent tổng > 100", () =>
            {
                Reset();
                var o = S("""
                    var md = "## Cấu trúc\n\nDùng `dotnet build` để build.\n\n```text\nOfficeAiChat.slnx\n├── src/\n│   └── Core/      # thư viện\n\n    thụt 4\n```\n\nĐoạn sau.";
                    Print(wd.InsertMarkdown(md, replaceDocument: true, fontSize: 11f));
                    """);
                Check(o.Contains("1 khối code") && o.Contains("1 đoạn code ngắn"), o);
                var lines = Enumerable.Range(1, (int)doc.Paragraphs.Count).Select(i => doc.Paragraphs[i]).ToList();
                string T(dynamic p) => ((string)p.Range.Text).TrimEnd('\r');
                // Consolas has no "├": Word draws that one glyph with a fallback font (MS Gothic), so the paragraph's
                // Font.Name is mixed — the code look is the grey background plus Consolas for the ASCII slot.
                var code = lines.Where(p => (int)p.Range.ParagraphFormat.Shading.BackgroundPatternColor == 0xF9F5F1).ToList();
                Check(code.Count == 5, $"code paragraphs: {code.Count} — {string.Join("|", lines.Select(p => T(p)))}");
                Check(code.All(p => (string)p.Range.Font.NameAscii == "Consolas"), "code font");
                Check(T(code[0]) == "OfficeAiChat.slnx" && T(code[2]) == "│   └── Core/      # thư viện" && T(code[4]) == "    thụt 4",
                    string.Join("|", code.Select(p => T(p))));

                dynamic after = lines.Last();
                Check(T(after) == "Đoạn sau." && (string)after.Range.Font.Name != "Consolas" &&
                      (int)after.Range.ParagraphFormat.Shading.BackgroundPatternColor != 0xF9F5F1, "paragraph after the code block kept the code look");
                Check(!((string)doc.Content.Text).Contains("```") && !((string)doc.Content.Text).Contains("text\r"), Text().Replace("\r", "|"));
                dynamic body = lines[1].Range;
                int at = ((string)body.Text).IndexOf("dotnet build", StringComparison.Ordinal);
                dynamic inline = doc.Range((int)body.Start + at, (int)body.Start + at + "dotnet build".Length);
                Check((string)inline.Font.NameAscii == "Consolas", $"inline code font {inline.Font.NameAscii}");

                Reset("Bang");
                S("""wd.CreateStyledTable(doc.Paragraphs[1].Range, new[] { "A", "B", "C" }, new[] { new[] { "1", "2", "3" } }, null, null, null, null, null, true, new double[] { 30, 60, 30 });""");
                dynamic t = doc.Tables[1];
                var widths = Enumerable.Range(1, 3).Select(c => (double)t.Columns[c].PreferredWidth).ToArray();
                Check(Math.Abs(widths[0] - 25) < 0.6 && Math.Abs(widths[1] - 50) < 0.6 && (int)t.Columns[1].PreferredWidthType == 2,
                    $"widths {string.Join(",", widths)}");
            });
        }
        finally
        {
            try { doc?.Close(0); } catch { }
            try { app.Quit(0); } catch { }
        }
    }

    private static string Between(string text, string from, string? to) => ToolkitExcelScenarios.Between(text, from, to);
}
