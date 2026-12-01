using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// User rule (2026-12-01): the AI may add new data freely, but changing the document's ORIGINAL data — values,
/// formulas, formatting, deleting/renaming sheets, also inside a pinned region — needs the user's approval first.
/// Data the AI itself created earlier in the same chat session is not "original". Checked on real Excel.
/// </summary>
internal static class OriginalDataScenarios
{
    public static void RunExcel(AddInHost host, Control ui, ScenarioRunner runner)
    {
        var before = System.Diagnostics.Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToHashSet();
        dynamic? app = Program.StartOffice("Excel.Application", "EXCEL", runner, "Excel (dữ liệu gốc)");
        if (app is null)
        {
            return;
        }

        // Only the Excel this test started is ever closed (by PID), never the user's.
        System.Threading.Thread.Sleep(300);
        var mine = System.Diagnostics.Process.GetProcessesByName("EXCEL").Select(p => p.Id).Where(id => !before.Contains(id)).ToArray();

        dynamic? wb = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = false;
            wb = app.Workbooks.Add();
            dynamic data = wb.Worksheets[1];
            data.Name = "Goc";
            data.Range["A1:C1"].Value2 = new object[,] { { "Mã", "Tên", "SL" } };
            data.Range["A2:C3"].Value2 = new object[,] { { "001", "Thép", 12 }, { "002", "Ống", 3 } };
            dynamic other = wb.Worksheets.Add(After: data);
            other.Name = "Goc2";
            other.Range["A1"].Value2 = "giữ nguyên";
            data.Activate();
            wb.Saved = true;

            dynamic adapter = host.CreateAdapter(app, ui);
            host.OriginalClearPending();

            object? Pending() => host.OriginalTakePending();

            void ExpectBlocked(string code, string what, Action verifyUnchanged)
            {
                host.OriginalClearPending();
                var result = Await(adapter.ExecuteOfficeScriptAsync(code, null));
                Check(!(bool)result.Success, $"{what}: script was not stopped ({result.Output})");
                var finding = Pending();
                Check(finding is not null, $"{what}: no approval asked ({result.ErrorMessage})");
                verifyUnchanged();
                CheckNoAddInProtectionLeft(wb, what);
            }

            void ExpectFree(string code, string what)
            {
                host.OriginalClearPending();
                Ok(Await(adapter.ExecuteOfficeScriptAsync(code, null)), what);
                Check(Pending() is null, $"{what}: approval asked for new data");
                CheckNoAddInProtectionLeft(wb, what);
            }

            runner.Run("O01 Sheet mới + dữ liệu mới: không hỏi duyệt", () =>
            {
                ExpectFree("dynamic ws = xl.GetOrCreateSheet(\"AI_Moi\"); ws.Range[\"A1\"].Value2 = \"mới\"; ws.Range[\"A1\"].Interior.Color = 255;", "O01");
                Check((string)wb.Worksheets["AI_Moi"].Range["A1"].Value2 == "mới", "new sheet not written");
            });

            runner.Run("O02 Ghi vào ô trống dưới dữ liệu gốc: không hỏi duyệt", () =>
            {
                ExpectFree("doc.Worksheets[\"Goc\"].Range[\"A5\"].Value2 = \"M003\"; doc.Worksheets[\"Goc\"].Range[\"B5\"].Value2 = \"Cát\";", "O02");
                Check((string)data.Range["A5"].Value2 == "M003", "A5 not written");
            });

            runner.Run("O02b Ghi vào cột trống BÊN PHẢI dữ liệu gốc: không hỏi duyệt (perf X-L chặn nhầm BA200)", () =>
            {
                ExpectFree("doc.Worksheets[\"Goc\"].Range[\"H2\"].Value2 = \"ghi chú\"; doc.Worksheets[\"Goc\"].Range[\"BA200\"].Value2 = 7;", "O02b");
                Check((string)data.Range["H2"].Value2 == "ghi chú", "H2 not written");
            });

            runner.Run("O02c Script tự gỡ bảo vệ để né duyệt: không né được (bị từ chối), dữ liệu giữ nguyên", () =>
            {
                // The guard protects without a password (hashing one costs ~50 ms per sheet each way), so a script must
                // never be able to call Unprotect: the validator refuses it outright.
                var result = Await(adapter.ExecuteOfficeScriptAsync("doc.Worksheets[\"Goc\"].Unprotect(); doc.Worksheets[\"Goc\"].Range[\"C3\"].Value2 = 0;", null));
                Check(!(bool)result.Success, "a script removed the protection and edited original data");
                Check(Convert.ToDouble(data.Range["C3"].Value2) == 3, $"C3 changed to {data.Range["C3"].Value2}");
                CheckNoAddInProtectionLeft(wb, "O02c");
            });

            runner.Run("O03 Sửa giá trị ô gốc: hỏi duyệt TRƯỚC, ô giữ nguyên", () =>
                ExpectBlocked("doc.Worksheets[\"Goc\"].Range[\"C2\"].Value2 = 99;", "O03",
                    () => Check(Convert.ToDouble(data.Range["C2"].Value2) == 12, $"C2 changed to {data.Range["C2"].Value2}")));

            runner.Run("O04 Đổi định dạng ô gốc: hỏi duyệt, định dạng giữ nguyên", () =>
            {
                double before = Convert.ToDouble(data.Range["B2"].Interior.Color);
                ExpectBlocked("doc.Worksheets[\"Goc\"].Range[\"B2\"].Interior.Color = 255; doc.Worksheets[\"Goc\"].Range[\"B2\"].Font.Bold = true;", "O04",
                    () =>
                    {
                        Check(Convert.ToDouble(data.Range["B2"].Interior.Color) == before, "B2 fill changed");
                        Check(!(bool)data.Range["B2"].Font.Bold, "B2 became bold");
                    });
            });

            runner.Run("O05 Xóa sheet gốc: hỏi duyệt, sheet còn nguyên", () =>
                ExpectBlocked("doc.Worksheets[\"Goc2\"].Delete();", "O05",
                    () => Check((string)wb.Worksheets["Goc2"].Range["A1"].Value2 == "giữ nguyên", "Goc2 deleted")));

            runner.Run("O06 Đổi tên sheet gốc: hỏi duyệt, tên giữ nguyên", () =>
                ExpectBlocked("doc.Worksheets[\"Goc\"].Name = \"DaDoi\";", "O06",
                    () => Check(SheetExists(wb, "Goc"), "Goc renamed")));

            runner.Run("O07 xl.WriteValues đè lên ô gốc: cũng phải hỏi duyệt", () =>
            {
                var before = Convert.ToString((object?)data.Range["A2"].Value2); // Excel stored "001" as the number 1
                ExpectBlocked("xl.WriteValues(doc.Worksheets[\"Goc\"].Range[\"A2\"], new object[,] { { \"X\" } });", "O07",
                    () => Check(Convert.ToString((object?)data.Range["A2"].Value2) == before, "A2 overwritten"));
            });

            runner.Run("O08 Sửa trong vùng ghim (người dùng chọn: vẫn hỏi)", () =>
            {
                data.Activate();
                data.Range["B2:B3"].Select();
                dynamic pin = Await(adapter.CaptureCurrentSelectionAsync());
                host.OriginalClearPending();
                var result = Await(adapter.ExecuteOfficeScriptAsync("targetRange.Value2 = \"sửa\";", (string)pin.PinId));
                Check(!(bool)result.Success && Pending() is not null, "pinned original edited without approval");
                Check((string)data.Range["B2"].Value2 == "Thép", "B2 changed");
                CheckNoAddInProtectionLeft(wb, "O08");
            });

            runner.Run("O09 Duyệt rồi chạy lại: được sửa, không để lại bảo vệ, Locked trả lại như cũ", () =>
            {
                host.OriginalClearPending();
                using (host.OriginalGrant())
                {
                    Ok(Await(adapter.ExecuteOfficeScriptAsync("doc.Worksheets[\"Goc\"].Range[\"C2\"].Value2 = 99;", null)), "O09");
                }

                Check(Convert.ToDouble(data.Range["C2"].Value2) == 99, "approved edit not applied");
                Check(data.Cells.Locked is bool locked && locked, "Locked of Goc not restored to the default (all locked)");
                CheckNoAddInProtectionLeft(wb, "O09");
            });

            runner.Run("O09b Sheet gốc được duyệt đổi tên: vẫn là dữ liệu gốc (không thành 'sheet AI tạo')", () =>
            {
                using (host.OriginalGrant())
                {
                    Ok(Await(adapter.ExecuteOfficeScriptAsync("doc.Worksheets[\"Goc2\"].Name = \"Goc2_Moi\";", null)), "O09b rename");
                }

                ExpectBlocked("doc.Worksheets[\"Goc2_Moi\"].Range[\"A1\"].Value2 = \"x\";", "O09b",
                    () => Check((string)wb.Worksheets["Goc2_Moi"].Range["A1"].Value2 == "giữ nguyên", "renamed original sheet edited freely"));
            });

            runner.Run("O10 Dữ liệu AI tạo ở lượt trước (cùng phiên): sửa lại không hỏi", () =>
            {
                ExpectFree("doc.Worksheets[\"AI_Moi\"].Range[\"A1\"].Value2 = \"sửa lại\";", "O10 sheet AI");
                ExpectFree("doc.Worksheets[\"Goc\"].Range[\"A5\"].Value2 = \"M004\";", "O10 ô AI ghi trên sheet gốc");
            });

            runner.Run("O11 Phiên mới: dữ liệu AI tạo trước đó thành dữ liệu gốc", () =>
            {
                adapter.ResetSessionOwnership();
                ExpectBlocked("doc.Worksheets[\"AI_Moi\"].Range[\"A1\"].Value2 = \"lần 3\";", "O11",
                    () => Check((string)wb.Worksheets["AI_Moi"].Range["A1"].Value2 == "sửa lại", "AI_Moi changed"));
            });

            runner.Run("O12 Sheet người dùng tự khóa: không bị add-in mở khóa, không hỏi duyệt nhầm", () =>
            {
                dynamic locked = wb.Worksheets.Add();
                locked.Name = "NguoiDungKhoa";
                locked.Range["A1"].Value2 = "khóa";
                locked.Protect();
                host.OriginalClearPending();
                var result = Await(adapter.ExecuteOfficeScriptAsync("doc.Worksheets[\"NguoiDungKhoa\"].Range[\"A1\"].Value2 = \"x\";", null));
                Check(!(bool)result.Success, "edit on the user's protected sheet succeeded");
                Check(Pending() is null, "approval asked for the user's own protection");
                Check((bool)locked.ProtectContents, "the user's protection was removed");
            });

            runner.Run("O13 Script không sửa gì: workbook vẫn 'đã lưu'", () =>
            {
                wb.Saved = true;
                ExpectFree("Print(doc.Worksheets.Count);", "O13");
                Check((bool)wb.Saved, "protect/unprotect left the workbook dirty");
            });
        }
        finally
        {
            try { wb?.Close(false); } catch { }
            try { app.Quit(); } catch { }
            Program.Release(wb);
            Program.Release(app);
            foreach (var id in mine)
            {
                try
                {
                    using var p = System.Diagnostics.Process.GetProcessById(id);
                    if (!p.WaitForExit(5000)) p.Kill();
                }
                catch { }
            }
        }
    }

    private static bool SheetExists(dynamic wb, string name)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if ((string)ws.Name == name) return true;
        }

        return false;
    }

    /// <summary>Only the user's own sheet (O12) may still be protected after a run.</summary>
    private static void CheckNoAddInProtectionLeft(dynamic wb, string what)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if ((string)ws.Name == "NguoiDungKhoa") continue;
            Check(!(bool)ws.ProtectContents, $"{what}: sheet {ws.Name} left protected");
        }

        Check(!(bool)wb.ProtectStructure, $"{what}: workbook structure left protected");
    }
}
