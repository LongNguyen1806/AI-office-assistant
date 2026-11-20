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
