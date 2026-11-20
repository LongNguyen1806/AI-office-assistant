using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

internal static class PowerPointScenarios
{
    public static void Run(AddInHost host, Control ui, ScenarioRunner runner)
    {
        dynamic? app = Program.StartOffice("PowerPoint.Application", "POWERPNT", runner, "PowerPoint");
        if (app is null)
        {
            return;
        }

        dynamic? pres = null;
        try
        {
            // PowerPoint needs a window for selections and native Undo.
            app.Visible = -1;
            pres = app.Presentations.Add(-1);
            dynamic slide = pres.Slides.Add(1, 2); // ppLayoutText
            slide.Shapes[1].TextFrame.TextRange.Text = "Tiêu đề thử";
            slide.Shapes[2].TextFrame.TextRange.Text = "Nội dung cần sửa";
            dynamic adapter = host.CreateAdapter(app, ui);

            runner.Run("P01 Đọc ngữ cảnh bài trình chiếu", () =>
            {
                string ctx = Await(adapter.GetDocumentContextAsync(null));
                Check(ctx.Contains("Tiêu đề thử"), $"context misses text: {ctx}");
            });

            runner.Run("P02 Query có vòng lặp qua slide/shape", () =>
            {
                var output = Ok(Await(adapter.ExecuteOfficeQueryAsync(
                    "int n = 0; foreach (dynamic s in doc.Slides) { foreach (dynamic sh in s.Shapes) { n++; } } Print(n);", null)), "query");
                Check(output.Trim().StartsWith('2'), $"shape count output: {output}");
            });

            runner.Run("P03 Script thêm slide + textbox", () =>
            {
                Ok(Await(adapter.ExecuteOfficeScriptAsync(
                    "dynamic s2 = doc.Slides.Add(2, 12); dynamic tb = s2.Shapes.AddTextbox(1, 50, 50, 400, 60); tb.TextFrame.TextRange.Text = \"Slide mới\";",
                    null)), "script");
                Check((int)pres.Slides.Count == 2, $"slides = {pres.Slides.Count}");
            });

            runner.Run("P04 Hoàn tác script P03", () =>
            {
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone, "UndoLastActionAsync returned false");
                Check((int)pres.Slides.Count == 1, $"slides after undo = {pres.Slides.Count}");
            });

            runner.Run("P05 Ghim chữ trong shape → thay thế → hoàn tác", () =>
            {
                app.ActiveWindow.View.GotoSlide(1);
                slide.Shapes[2].TextFrame.TextRange.Select();
                dynamic pin = Await(adapter.CaptureCurrentSelectionAsync());
                Check(pin is not null, "nothing pinned");
                bool replaced = Await(adapter.ReplacePinnedSelectionAsync((string)pin!.PinId, "Nội dung ĐÃ SỬA"));
                Check(replaced, "replace returned false");
                Check((string)slide.Shapes[2].TextFrame.TextRange.Text == "Nội dung ĐÃ SỬA", $"text = {slide.Shapes[2].TextFrame.TextRange.Text}");
                bool undone = Await(adapter.UndoLastActionAsync());
                Check(undone && (string)slide.Shapes[2].TextFrame.TextRange.Text == "Nội dung cần sửa",
                    $"after undo = {slide.Shapes[2].TextFrame.TextRange.Text}");
                Await(adapter.ReleasePinAsync((string)pin.PinId));
            });

            runner.Run("P07 Hai bài trình chiếu mở cùng lúc: pane gắn bài A chỉ sửa A", () =>
            {
                dynamic presB = app.Presentations.Add(-1);
                try
                {
                    presB.Slides.Add(1, 12);
                    dynamic boundAdapter = host.CreateAdapter(app, ui, pres.Windows[1]);
                    presB.Windows[1].Activate();
                    Ok(Await(boundAdapter.ExecuteOfficeScriptAsync("doc.Slides.Add(2, 12);", null)), "script on bound window");
                    Check((int)pres.Slides.Count == 2, $"A slides = {pres.Slides.Count}");
                    Check((int)presB.Slides.Count == 1, $"B slides = {presB.Slides.Count}");
                    Check((string)app.ActiveWindow.Presentation.Name == (string)presB.Name,
                        $"user's window not restored, active = {app.ActiveWindow.Presentation.Name}");
                    // The user is still looking at B when pressing Undo in A's pane.
                    bool undone = Await(boundAdapter.UndoLastActionAsync());
                    Check(undone && (int)pres.Slides.Count == 1, $"undo on A failed, slides = {pres.Slides.Count}");
                }
                finally
                {
                    presB.Saved = -1;
                    presB.Close();
                }
            });

            runner.Run("P06 Script lỗi giữa chừng → không để lại slide thừa", () =>
            {
                Rejected(Await(adapter.ExecuteOfficeScriptAsync(
                    "doc.Slides.Add(2, 12); throw new Exception(\"loi co y\");", null)), "failing script");
                Check((int)pres.Slides.Count == 1, $"slides = {pres.Slides.Count}");
            });
        }
        finally
        {
            try { if (pres is not null) { pres.Saved = -1; pres.Close(); } } catch { }
            try { app.Quit(); } catch { }
            Program.Release(pres);
            Program.Release(app);
        }
    }
}
