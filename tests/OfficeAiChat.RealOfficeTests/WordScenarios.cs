using System.Diagnostics;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

internal static class WordScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("Word.Application", "WINWORD", runner, "Word");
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
            doc.Content.Text = "Đoạn một.\rĐoạn hai cần sửa.\rĐoạn ba.";
            dynamic adapter = host.CreateAdapter(app, ui);
            string Text() => ((string)doc.Content.Text).Replace("\r", "|");

            runner.Run("W00 Một cửa sổ = một khung chat: cùng cửa sổ là một; tài liệu khác là cửa sổ khác", () =>
            {
                object a = app.ActiveWindow, b = app.ActiveWindow, c = doc.ActiveWindow, d = doc.Windows[1];
                Check(host.IsSameWindow(a, b) && host.IsSameWindow(a, c) && host.IsSameWindow(a, d), "same Word window not recognised");
                dynamic other = app.Documents.Add();
                try
                {
                    Check(!host.IsSameWindow(c, (object)other.ActiveWindow), "two documents taken for one window");
                }
                finally
                {
                    other.Close(0);
                    doc.Activate();
                }
            });

            runner.Run("W01 Đọc ngữ cảnh tài liệu", () =>
            {
                string ctx = Await(adapter.GetDocumentContextAsync(null));
                Check(ctx.Contains("Đoạn hai"), $"context misses text: {ctx}");
            });

            runner.Run("W02 Query có vòng lặp qua các đoạn", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeQueryAsync(
                    "int n = 0; foreach (dynamic p in doc.Paragraphs) { n++; } Print(n);", null)), "query");
                Check(output.Trim().StartsWith('3'), $"paragraph count output: {output}");
            });

            runner.Run("W03 Script in đậm mọi đoạn + thêm đoạn cuối", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "foreach (dynamic p in doc.Paragraphs) { p.Range.Font.Bold = -1; } doc.Content.InsertParagraphAfter(); doc.Content.InsertAfter(\"Đoạn mới.\"); Highlight(doc.Paragraphs[1].Range);",
                    null)), "script");
                Check((int)doc.Paragraphs[1].Range.Font.Bold == -1, "paragraph 1 not bold");
                Check(Text().Contains("Đoạn mới."), $"text: {Text()}");
            });

            runner.Run("W04 Hoàn tác script W03", () =>
            {
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone, "UndoLastActionAsync returned false");
                Check(!Text().Contains("Đoạn mới."), $"text after undo: {Text()}");
                Check((int)doc.Paragraphs[1].Range.Font.Bold == 0, "paragraph 1 still bold");
            });

            runner.Run("W05 Ghim đoạn 2 → thay thế → hoàn tác", () =>
            {
                doc.Paragraphs[2].Range.Select();
                dynamic pin = Await(adapter.CaptureCurrentSelectionAsync());
                Check(pin is not null, "nothing pinned");
                bool replaced = Await(adapter.ReplacePinnedSelectionAsync((string)pin!.PinId, "Đoạn hai ĐÃ SỬA."));
                Check(replaced, "replace returned false");
                Check(Text().Contains("Đoạn hai ĐÃ SỬA.") && !Text().Contains("cần sửa"), $"text: {Text()}");
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone && Text().Contains("Đoạn hai cần sửa."), $"text after undo: {Text()}");
                Await(adapter.ReleasePinAsync((string)pin.PinId));
            });

            runner.Run("W06 Chèn sau con trỏ", () =>
            {
                doc.Paragraphs[3].Range.Select();
                app.Selection.Collapse(0); // wdCollapseEnd
                bool inserted = Await(adapter.InsertAfterPinnedOrCursorAsync(null, "Chèn thêm."));
                Check(inserted && Text().Contains("Chèn thêm."), $"text: {Text()}");
                Await(adapter.UndoLastActionAsync());
            });

            runner.Run("W07 Script lỗi giữa chừng → không để lại thay đổi", () =>
            {
                var before = Text();
                Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "doc.Content.InsertAfter(\"RAC\"); throw new Exception(\"loi co y\");", null)), "failing script");
                Check(Text() == before, $"document changed: {Text()}");
            });

            runner.Run("W09 Hai tài liệu mở cùng lúc: pane gắn tài liệu A chỉ sửa A", () =>
            {
                dynamic docB = app.Documents.Add();
                try
                {
                    docB.Content.Text = "Tài liệu B.";
                    dynamic boundAdapter = host.CreateAdapter(app, ui, doc.Windows[1]);
                    docB.Activate();
                    var before = Text();
                    Ok(Await(boundAdapter.ExecuteOfficeScriptAsync("doc.Content.InsertAfter(\"[A]\");", null)), "script on bound window");
                    Check(Text().Contains("[A]"), "document A was not edited");
                    Check(!((string)docB.Content.Text).Contains("[A]"), "document B was edited");
                    Check((string)app.ActiveDocument.Name == (string)docB.Name, $"user's window not restored, active = {app.ActiveDocument.Name}");
                    bool undone = Await(boundAdapter.UndoLastActionAsync());
                    Check(undone && Text() == before, $"undo on A failed: {Text()}");
                }
                finally
                {
                    docB.Close(0);
                }
            });

            runner.Run("W08 Chặn field nguy hiểm INCLUDETEXT", () =>
            {
                Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "doc.Fields.Add(doc.Paragraphs[1].Range, -1, \"INCLUDETEXT \\\"C:\\\\\\\\Windows\\\\\\\\win.ini\\\"\", false);", null)), "INCLUDETEXT field");
                Check((int)doc.Fields.Count == 0, "field was inserted");
            });

            runner.Run("W10 wd.InsertMarkdown: heading, đoạn, danh sách, bảng → hoàn tác", () =>
            {
                var before = Text();
                const string md = "# Báo cáo\\n\\nĐoạn **đậm** và *nghiêng*.\\n\\n- Ý một\\n- Ý hai\\n  - Ý con\\n\\n1. Bước một\\n2. Bước hai\\n\\n## Số liệu\\n\\n| Hạng mục | Giá trị |\\n|---|---|\\n| Nhiệt độ | 32°C |\\n\\nKết thúc.";
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    $"Print(wd.InsertMarkdown(\"{md}\", replaceDocument: true));", null)), "InsertMarkdown");
                Check(output.Contains("2 heading") && output.Contains("1 bảng") && !output.Contains("Cảnh báo"), $"summary: {output}");
                Check((int)doc.Paragraphs[1].Range.ParagraphFormat.OutlineLevel == 1, "paragraph 1 is not Heading 1");
                Check(((string)doc.Paragraphs[1].Range.Text).StartsWith("Báo cáo"), $"p1: {doc.Paragraphs[1].Range.Text}");
                dynamic p2 = doc.Paragraphs[2].Range;
                Check((int)p2.ParagraphFormat.OutlineLevel == 10, "paragraph 2 should be body text");
                Check((int)p2.Words[2].Bold == -1 || ((string)p2.Text).Contains("đậm"), "bold span missing");
                Check((int)doc.Paragraphs[3].Range.ListFormat.ListType is 2 or 4 && ((string)doc.Paragraphs[3].Range.ListFormat.ListString).Length > 0, $"p3 list type {doc.Paragraphs[3].Range.ListFormat.ListType}");
                string Dump()
                {
                    var sb = new System.Text.StringBuilder();
                    for (var i = 1; i <= Math.Min(8, (int)doc.Paragraphs.Count); i++)
                    {
                        dynamic pr = doc.Paragraphs[i].Range;
                        sb.Append($"\n   p{i} '{((string)pr.Text).TrimEnd('\r')}' type={pr.ListFormat.ListType} level={pr.ListFormat.ListLevelNumber} indent={pr.ParagraphFormat.LeftIndent}");
                    }

                    return sb.ToString();
                }

                Check((int)doc.Paragraphs[5].Range.ListFormat.ListLevelNumber == 2, "nested bullet level" + Dump());
                Check((int)doc.Paragraphs[6].Range.ListFormat.ListType == 3, $"p6 list type {doc.Paragraphs[6].Range.ListFormat.ListType}");
                Check((int)doc.Tables.Count == 1, $"tables: {doc.Tables.Count}");
                Check(Text().TrimEnd('|').EndsWith("Kết thúc."), $"text: {Text()}");
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone && Text() == before, $"undo failed: {Text()}");
            });

            // ---- Toolkit audit regressions (each was a confirmed bug) ----
            runner.Run("W11 wd.ReplaceAll: nội dung thay dài 300 ký tự và có dấu ^", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "doc.Content.Text = \"Mo dau {ND} giua {DT} ket thuc {ND}\";" +
                    "int a = wd.ReplaceAll(\"{ND}\", new string('x', 300));" +
                    "int b = wd.ReplaceAll(\"{DT}\", \"50^2 m (x^p)\");" +
                    "Print($\"a={a} b={b}\");", null)), "ReplaceAll");
                var text = (string)doc.Content.Text;
                Check(output.Contains("a=2 b=1"), $"counts: {output}");
                Check(text.Contains(new string('x', 300)) && !text.Contains("{ND}"), "long replacement missing");
                Check(text.Contains("50^2 m (x^p)"), $"caret text mangled: {text}");
            });

            runner.Run("W12 wd.CreateStyledTable trên đoạn có chữ: chèn sau, không xóa chữ", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "doc.Content.Text = \"Truoc\\rSau\";" +
                    "wd.CreateStyledTable(doc.Paragraphs[1].Range, new[] { \"A\", \"B\" }, new[] { new[] { \"1\", \"2\" } });", null)), "CreateStyledTable");
                var text = ((string)doc.Content.Text).Replace("\a", string.Empty);
                Check((int)doc.Tables.Count == 1, $"tables: {doc.Tables.Count}");
                Check(text.StartsWith("Truoc\r") && text.Contains("Sau"), $"text lost: {text.Replace("\r", "|")}");
            });

            runner.Run("W13 'Xong' xóa sạch đánh dấu dù đoạn có code nền xám, bảng, vết tô kiểu cũ; giữ nền xám và tô sáng của người dùng", () =>
            {
                static int Rgb(int r, int g, int b) => r + (g << 8) + (b << 16);
                int grey = Rgb(0xF1, 0xF5, 0xF9), softYellow = Rgb(254, 249, 195);
                const int userGreen = 4; // wdBrightGreen

                doc.Content.Text = "Mở đầu.\rĐoạn người dùng tô xanh.\rKết thúc cũ.";
                doc.Paragraphs[2].Range.HighlightColorIndex = userGreen;
                // A leftover mark of the older version: soft-yellow shading mixed with grey code in one paragraph.
                dynamic old = doc.Paragraphs[3].Range;
                old.Font.Shading.BackgroundPatternColor = softYellow;
                old.Words[1].Font.Shading.BackgroundPatternColor = grey;
                doc.Bookmarks.Add("_OfficeAiHL_legacy01", old);

                Ok(Await(adapter.ExecuteOfficeScriptAsync("""
                    wd.InsertMarkdown("## Tiêu đề\n\nĐoạn có `code` và **đậm `x`** ở đây.\n\n| A | B |\n|---|---|\n| 1 | 2 |", doc.Paragraphs[1].Range);
                    Highlight(doc.Content);
                    foreach (dynamic p in doc.Paragraphs)
                    {
                        if (((string)p.Range.Text).StartsWith("Đoạn có")) p.Range.Words[1].Font.Shading.BackgroundPatternColor = wd.HexColor("#F1F5F9");
                    }
                    """, null)), "script");

                Check((int)doc.Paragraphs[1].Range.HighlightColorIndex == 7, "the AI edit was not marked yellow");
                Check(Await(adapter.ClearLastHighlightAsync()), "clear reported nothing cleared");

                var yellowWords = new List<string>();
                var softYellowWords = new List<string>();
                var greenOutsideUserText = new List<string>();
                foreach (dynamic w in doc.Words)
                {
                    if ((int)w.HighlightColorIndex == userGreen && !"Đoạn người dùng tô xanh.\r".Contains(((string)w.Text).Trim()))
                    {
                        greenOutsideUserText.Add((string)w.Text);
                    }

                    if ((int)w.HighlightColorIndex == 7) yellowWords.Add($"[{w.Start}-{w.End}:{string.Concat(((string)w.Text).Select(ch => ch < ' ' ? $"\\x{(int)ch:X2}" : ch.ToString()))}]");
                    if ((int)w.Font.Shading.BackgroundPatternColor == softYellow) softYellowWords.Add((string)w.Text);
                }

                Check(yellowWords.Count == 0, $"still highlighted yellow: {string.Join(" ", yellowWords)}");
                Check(softYellowWords.Count == 0, $"old soft-yellow shading left: {string.Join(" ", softYellowWords)}");
                Check(greenOutsideUserText.Count == 0, $"the user's green spread onto AI text: {string.Join(" ", greenOutsideUserText).Replace("\r", "|")}");

                dynamic? userPara = null, codePara = null, oldPara = null;
                foreach (dynamic p in doc.Paragraphs)
                {
                    var t = (string)p.Range.Text;
                    if (t.StartsWith("Đoạn người dùng")) userPara = p;
                    if (t.StartsWith("Đoạn có")) codePara = p;
                    if (t.StartsWith("Kết thúc cũ")) oldPara = p;
                }

                Check(userPara is not null && (int)userPara.Range.HighlightColorIndex == userGreen, "the user's own green highlight was not restored");
                Check(codePara is not null && (int)codePara.Range.Words[1].Font.Shading.BackgroundPatternColor == grey, "grey code shading set by the AI was lost");
                Check(oldPara is not null && (int)oldPara.Range.Words[1].Font.Shading.BackgroundPatternColor == grey, "grey shading inside the old-style mark was lost");

                doc.Bookmarks.ShowHidden = true;
                var leftover = new List<string>();
                foreach (dynamic bm in doc.Bookmarks)
                {
                    var name = (string)bm.Name;
                    if (name.StartsWith("_OfficeAiHL_") || name.StartsWith("_OfficeAiHK_")) leftover.Add(name);
                }

                doc.Bookmarks.ShowHidden = false;
                Check(leftover.Count == 0, $"marker bookmarks left: {string.Join(", ", leftover)}");
            });

            runner.Run("W14 'Xong' trên tài liệu dài (300 đoạn có `code` nền xám, bảng): xóa sạch vàng trong < 1s, không quét từng chữ", () =>
            {
                var md = string.Join("\\n\\n", Enumerable.Range(1, 300).Select(i =>
                    $"Đoạn {i} gọi `OfficeScriptRunner.Run({i})` rồi **ghi** kết quả vào `artifacts\\\\out{i}.txt` cho bước sau."));
                md += "\\n\\n| A | B |\\n|---|---|\\n| `x` | 2 |";
                Ok(Await(adapter.ExecuteOfficeScriptAsync($$"""
                    wd.InsertMarkdown("{{md}}", replaceDocument: true);
                    Highlight(doc.Content);
                    """, null)), "script");
                Check((int)doc.Paragraphs[150].Range.HighlightColorIndex == 7, "long document was not marked");

                var sw = Stopwatch.StartNew();
                Check(Await(adapter.ClearLastHighlightAsync()), "clear reported nothing cleared");
                sw.Stop();
                // Content.HighlightColorIndex reads "mixed" in any document with a table (row-end marks), so search for
                // highlighted text instead.
                string? Highlighted()
                {
                    dynamic r = doc.Content;
                    dynamic f = r.Find;
                    f.ClearFormatting();
                    f.Text = "";
                    f.Highlight = 1;
                    f.Format = true;
                    f.Forward = true;
                    f.Wrap = 0;
                    return (bool)f.Execute() ? $"{r.Start}-{r.End}:{r.Text} (Content={doc.Content.HighlightColorIndex})" : null;
                }

                var left = Highlighted();
                Check(left is null, $"yellow left after clear: {left} — clear took {sw.Elapsed.TotalSeconds:0.00}s");
                Check(sw.Elapsed < TimeSpan.FromSeconds(1), $"clear took {sw.Elapsed.TotalSeconds:0.00}s");

                // For comparison: the same mark under an old-style bookmark name takes the shading clean-up path the
                // previous version ran on every mark.
                doc.Content.HighlightColorIndex = 7;
                doc.Bookmarks.Add("_OfficeAiHL_legacy99", doc.Content);
                var swOld = Stopwatch.StartNew();
                Await(adapter.ClearLastHighlightAsync());
                swOld.Stop();
                Console.WriteLine($"        ĐO: 'Xong' trên {doc.Paragraphs.Count} đoạn: {sw.Elapsed.TotalMilliseconds:0} ms (đường quét cũ: {swOld.Elapsed.TotalMilliseconds:0} ms)");
                Check(Highlighted() is null, "legacy mark not cleared");
            });
        }
        finally
        {
            try { doc?.Close(0); } catch { }
            try { app.Quit(0); } catch { }
            Program.Release(doc);
            Program.Release(app);
        }
    }
}
