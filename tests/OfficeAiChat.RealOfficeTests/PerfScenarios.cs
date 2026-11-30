using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Windows.Forms;
using static OfficeAiChat.RealOfficeTests.ScenarioRunner;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// --perf[=&lt;docx or folder&gt;] [--perf-only=P01,P11] [--perf-timeout=90]: times every add-in entry point on each
/// document of the performance corpus (DOC/large-document-performance-process.md) against the budgets of section 2.
/// Each step runs in its own hidden Word started by this harness (never the user's), on a temp copy, with a watchdog
/// that kills that Word when a step hangs — so one hang or crash does not hide the other steps. Results are written to
/// artifacts\perf-results\&lt;time&gt;.md. Timings are out-of-process (slower than inside Office): a step that passes
/// here passes in Office.
/// </summary>
internal static class PerfScenarios
{
    private sealed class StepContext(dynamic app, dynamic doc, dynamic adapter, List<(string Label, long Ms, int Budget, string Info)> parts)
    {
        public dynamic App { get; } = app;
        public dynamic Doc { get; } = doc;
        public dynamic Adapter { get; } = adapter;

        /// <summary>Times one call against its budget (ms). Returns the call's result.</summary>
        public T Measure<T>(string label, int budget, Func<T> call, Func<T, string>? describe = null) =>
            Measure(label, _ => budget, call, describe);

        /// <summary>Times one call whose budget depends on its result (work proportional to the content).</summary>
        public T Measure<T>(string label, Func<T, int> budget, Func<T> call, Func<T, string>? describe = null)
        {
            var sw = Stopwatch.StartNew();
            var result = call();
            var ms = sw.ElapsedMilliseconds;
            parts.Add((label, ms, budget(result), describe?.Invoke(result) ?? string.Empty));
            return result;
        }

        /// <summary>
        /// Lets the hidden Word finish laying out the document before a step that draws pages or objects: the
        /// document a user works on in a visible Word is laid out already (Word does it in the background).
        /// </summary>
        public void LayOutFirst()
        {
            try { Doc.Repaginate(); } catch { }
        }

        public StepContext LayOutFirstThen()
        {
            LayOutFirst();
            return this;
        }

        public int CharCount => (int)Doc.Content.End;

        /// <summary>A range in the middle of the document, found by character offset (no paragraph indexing).</summary>
        public dynamic MiddleParagraph()
        {
            int mid = CharCount / 2;
            return Doc.Range(mid, mid).Paragraphs[1].Range;
        }
    }

    private const int ScriptFixed = 700;   // B2 + script compile
    private const int QueryFixed = 500;    // B3 + query compile

    private static readonly (string Id, string Name, Action<StepContext> Body)[] Steps =
    [
        ("P01", "Đọc ngữ cảnh mỗi câu hỏi (B1)", s =>
            s.Measure("context", 1500, () => (string)Await(s.Adapter.GetDocumentContextAsync(null)), r => $"{r.Length} ký tự")),
        ("P02", "Liệt kê hình (B7)", s =>
            s.Measure("list", 1000, () => (int)Await(s.Adapter.ListVisualsAsync()).Count, r => $"{r} mục")),
        ("P03", "Chụp hình inline:1 (B8)", s =>
            s.LayOutFirstThen().Measure("inline:1", 3000, () => Await(s.Adapter.ExtractVisualImageAsync("inline:1", default(CancellationToken))) is not null, r => r ? "ok" : "null")),
        ("P04", "Chụp trang 1 (B8)", s =>
            s.LayOutFirstThen().Measure("page:1", 3000, () => Await(s.Adapter.ExtractVisualImageAsync("page:1", default(CancellationToken))) is not null, r => r ? "ok" : "null")),
        ("P05", "Ghim ~300 đoạn đầu (B6)", s =>
        {
            int end = Math.Min(s.CharCount - 1, 60_000);
            s.Doc.Range(0, end).Select();
            s.Measure("pin", 1000, () => (object?)Await(s.Adapter.CaptureCurrentSelectionAsync()), r => r is null ? "null" : "ok");
        }),
        ("P06", "Ghim giữa tài liệu + ngữ cảnh có pin (B6+B1)", s =>
        {
            s.MiddleParagraph().Select();
            dynamic? pin = s.Measure("pin", 1000, () => (object?)Await(s.Adapter.CaptureCurrentSelectionAsync()));
            s.Measure("context+pin", 1500, () => (string)Await(s.Adapter.GetDocumentContextAsync(pin is null ? null : (string)pin.PinId)), r => $"{r.Length} ký tự");
        }),
        ("P07", "Query nhỏ — chi phí cố định (B3)", s =>
            s.Measure("query", QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(doc.Name);", null)), "query").Trim())),
        ("P08", "wd.InspectStyles (B9)", s =>
            s.Measure("InspectStyles", 1000 + QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(wd.InspectStyles());", null)), "q").Length, r => $"{r} ký tự")),
        ("P09", "wd.InspectTables (B9)", s =>
            s.Measure("InspectTables", 1000 + QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(wd.InspectTables());", null)), "q").Length, r => $"{r} ký tự")),
        ("P10", "wd.ReadTable bảng 1 (B9)", s =>
            s.Measure("ReadTable", 1000 + QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync(
                "if (doc.Tables.Count > 0) { var a = wd.ReadTable(doc.Tables[1]); Print(a.GetLength(0) + \"x\" + a.GetLength(1)); } else Print(\"no table\");", null)), "q").Trim())),
        ("P11", "Script sửa 1 đoạn giữa + Xong (B2, B4)", s =>
        {
            int mid = s.CharCount / 2;
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                $"var r = doc.Range({mid}, {mid}).Paragraphs[1].Range; r.InsertAfter(\" (đã sửa)\"); Highlight(r);", null)), "script"));
            s.Measure("Xong", 1000, () => (bool)Await(s.Adapter.ClearLastHighlightAsync()), r => r.ToString());
        }),
        ("P12", "Script + Hoàn tác (B2, B5)", s =>
        {
            int mid = s.CharCount / 3;
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                $"doc.Range({mid}, {mid}).Paragraphs[1].Range.Font.Bold = -1;", null)), "script"));
            s.Measure("undo", 1000, () => (bool)Await(s.Adapter.UndoLastActionAsync()), r => r.ToString());
        }),
        ("P13", "wd.InsertMarkdown cuối tài liệu (B10)", s =>
            s.Measure("InsertMarkdown", 2000 + ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "wd.InsertMarkdown(\"## Tổng kết\\n\\n- Mục 1\\n- Mục 2\\n\\n| A | B |\\n|---|---|\\n| 1 | 2 |\\n\", doc.Content.Paragraphs.Last.Range);", null)), "script").Length, r => $"{r} ký tự")),
        ("P14", "wd.ReplaceAll toàn tài liệu (B10)", s =>
            s.Measure("ReplaceAll", r => 3000 + ScriptFixed + (int.TryParse((string)r, out var n) ? n / 2 : 0),
                () => (string)Ok(Await(s.Adapter.ExecuteOfficeScriptAsync("Print(wd.ReplaceAll(\"tháng\", \"tháng\"));", null)), "script").Trim(), r => $"{r} chỗ")),
        ("P15", "Tô vàng toàn tài liệu + Xong (B4)", s =>
        {
            s.Measure("script", 2000 + ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync("doc.Content.InsertAfter(\" \"); Highlight(doc.Content);", null)), "script"));
            s.Measure("Xong", 1000, () => (bool)Await(s.Adapter.ClearLastHighlightAsync()), r => r.ToString());
        }),
        ("P16", "Chụp biểu đồ đầu tiên (B8b)", s =>
        {
            s.LayOutFirst();
            int charts = 0;
            foreach (dynamic ils in s.Doc.InlineShapes)
            {
                charts++;
                if ((int)ils.HasChart != 0)
                {
                    var id = $"inline:{charts}";
                    s.Measure(id, 6000 /* B8b */, () => Await(s.Adapter.ExtractVisualImageAsync(id, default(CancellationToken))) is not null, r => r ? "ok" : "null");
                    return;
                }
            }
        }),
    ];

    /// <summary>First visual whose kind contains <paramref name="kind"/> (or the first one), from the add-in's own list.</summary>
    private static string? FirstVisualId(StepContext s, string? kind = null)
    {
        foreach (dynamic item in Await(s.Adapter.ListVisualsAsync()))
        {
            string id = item.Id;
            if (id.StartsWith("page:", StringComparison.Ordinal)) continue;
            if (kind is null || ((string)item.Kind).Contains(kind, StringComparison.OrdinalIgnoreCase)) return id;
        }

        return null;
    }

    /// <summary>B9b: helpers that scan a whole sheet get 1 s per million cells read (values / formulas = 1 read each).</summary>
    private static int CellsMs(StepContext s, int reads)
    {
        dynamic used = s.Doc.Worksheets[1].UsedRange;
        long cells = Math.Min(3_000_000L, (long)(int)used.Rows.Count * (int)used.Columns.Count);
        return (int)(cells * reads / 1000);
    }

    private static readonly (string Id, string Name, Action<StepContext> Body)[] ExcelSteps =
    [
        ("X01", "Đọc ngữ cảnh mỗi câu hỏi (B1)", s =>
            s.Measure("context", 1500, () => (string)Await(s.Adapter.GetDocumentContextAsync(null)), r => $"{r.Length} ký tự")),
        ("X02", "Liệt kê hình/biểu đồ (B7)", s =>
            s.Measure("list", 1000, () => (int)Await(s.Adapter.ListVisualsAsync()).Count, r => $"{r} mục")),
        ("X03", "Chụp biểu đồ/hình đầu tiên (B8)", s =>
        {
            var id = FirstVisualId(s, "Chart") ?? FirstVisualId(s);
            if (id is null) return;
            s.Measure(id, 3000, () => Await(s.Adapter.ExtractVisualImageAsync(id, default(CancellationToken))) is not null, r => r ? "ok" : "null");
        }),
        ("X04", "Ghim vùng 5.000 dòng × 15 cột (B6)", s =>
        {
            dynamic ws = s.Doc.Worksheets[1];
            ws.Activate();
            ws.Range("A1:O5001").Select();
            s.Measure("pin", 1000, () => (object?)Await(s.Adapter.CaptureCurrentSelectionAsync()), r => r is null ? "null" : "ok");
        }),
        ("X05", "Query nhỏ — chi phí cố định (B3)", s =>
            s.Measure("query", QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(doc.Name);", null)), "query").Trim())),
        ("X06", "xl.InspectSchema sheet 1 (B9)", s =>
            s.Measure("InspectSchema", 1000 + QueryFixed + CellsMs(s, reads: 1) /* B9b */, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(xl.InspectSchema(doc.Worksheets[1]));", null)), "q").Length, r => $"{r} ký tự")),
        ("X07", "xl.InspectSheetMetadata (B9)", s =>
            s.Measure("InspectSheetMetadata", 1000 + QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(xl.InspectSheetMetadata(doc));", null)), "q").Length, r => $"{r} ký tự")),
        ("X08", "Script sửa 1 ô + Xong (B2, B4)", s =>
        {
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "var c = doc.Worksheets[1].Range(\"AZ100\"); c.Value2 = 123.45; Highlight(c);", null)), "script"));
            s.Measure("Xong", 1000, () => (bool)Await(s.Adapter.ClearLastHighlightAsync()), r => r.ToString());
        }),
        ("X09", "Script + Hoàn tác (B2, B5)", s =>
        {
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "doc.Worksheets[1].Range(\"BA200\").Value2 = 7;", null)), "script"));
            s.Measure("undo", 1000, () => (bool)Await(s.Adapter.UndoLastActionAsync()), r => r.ToString());
        }),
        ("X10", "Tô vàng 20.000 dòng + Xong (B4)", s =>
        {
            s.Measure("script", 2000 + ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "Highlight(doc.Worksheets[1].Range(\"A2:O20001\"));", null)), "script"));
            s.Measure("Xong", 1000, () => (bool)Await(s.Adapter.ClearLastHighlightAsync()), r => r.ToString());
        }),
        ("X11", "xl.FindFormulaErrors sheet 1 (B9)", s =>
            s.Measure("FindFormulaErrors", 1000 + QueryFixed + CellsMs(s, reads: 2) /* B9b */, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(xl.FindFormulaErrors(doc.Worksheets[1]));", null)), "q").Length, r => $"{r} ký tự")),
    ];

    private static readonly (string Id, string Name, Action<StepContext> Body)[] PowerPointSteps =
    [
        ("S01", "Đọc ngữ cảnh mỗi câu hỏi (B1)", s =>
            s.Measure("context", 1500, () => (string)Await(s.Adapter.GetDocumentContextAsync(null)), r => $"{r.Length} ký tự")),
        ("S02", "Liệt kê hình (B7)", s =>
            s.Measure("list", 1000, () => (int)Await(s.Adapter.ListVisualsAsync()).Count, r => $"{r} mục")),
        ("S03", "Chụp hình đầu tiên (B8)", s =>
        {
            var id = FirstVisualId(s);
            if (id is null) return;
            s.Measure(id, 3000, () => Await(s.Adapter.ExtractVisualImageAsync(id, default(CancellationToken))) is not null, r => r ? "ok" : "null");
        }),
        ("S04", "Ghim shape ở slide giữa (B6)", s =>
        {
            int n = Math.Max(1, (int)s.Doc.Slides.Count / 2);
            s.App.ActiveWindow.View.GotoSlide(n);
            s.Doc.Slides[n].Shapes[2].Select();
            s.Measure("pin", 1000, () => (object?)Await(s.Adapter.CaptureCurrentSelectionAsync()), r => r is null ? "null" : "ok");
        }),
        ("S05", "Query nhỏ — chi phí cố định (B3)", s =>
            s.Measure("query", QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(doc.Name);", null)), "query").Trim())),
        ("S06", "ppt.InspectDeckOutline (B9)", s =>
            s.Measure("InspectDeckOutline", 1000 + QueryFixed, () => Ok(Await(s.Adapter.ExecuteOfficeQueryAsync("Print(ppt.InspectDeckOutline());", null)), "q").Length, r => $"{r} ký tự")),
        ("S07", "Script sửa 1 shape + Xong (B2, B4)", s =>
        {
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "var sh = doc.Slides[doc.Slides.Count / 2 + 1].Shapes[1]; sh.TextFrame.TextRange.InsertAfter(\" (đã sửa)\"); Highlight(sh);", null)), "script"));
            s.Measure("Xong", 1000, () => (bool)Await(s.Adapter.ClearLastHighlightAsync()), r => r.ToString());
        }),
        ("S08", "Script + Hoàn tác (B2, B5)", s =>
        {
            s.Measure("script", ScriptFixed, () => Ok(Await(s.Adapter.ExecuteOfficeScriptAsync(
                "doc.Slides[1].Shapes[1].TextFrame.TextRange.Font.Bold = -1;", null)), "script"));
            s.Measure("undo", 1000, () => (bool)Await(s.Adapter.UndoLastActionAsync()), r => r.ToString());
        }),
        ("S09", "Chụp biểu đồ đầu tiên (B8b)", s =>
        {
            var id = FirstVisualId(s, "Chart");
            if (id is null) return;
            s.Measure(id, 6000, () => Await(s.Adapter.ExtractVisualImageAsync(id, default(CancellationToken))) is not null, r => r ? "ok" : "null");
        }),
    ];

    public static void Run(AddInHost host, Control ui, ScenarioRunner runner, string target, string[] args)
    {
        var only = args.FirstOrDefault(a => a.StartsWith("--perf-only=", StringComparison.Ordinal))?[12..]
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var timeoutArg = args.FirstOrDefault(a => a.StartsWith("--perf-timeout=", StringComparison.Ordinal));
        var timeout = TimeSpan.FromSeconds(timeoutArg is null ? 90 : int.Parse(timeoutArg[15..], CultureInfo.InvariantCulture));

        var documents = CorpusBuilder.ListDocuments(target);
        if (documents.Count == 0)
        {
            runner.Skip("perf", $"no documents in {target} (run --make-corpus first)");
            return;
        }

        var report = new StringBuilder();
        report.AppendLine($"# Perf {DateTime.Now:yyyy-MM-dd HH:mm}").AppendLine().AppendLine($"Add-in: `{host.AddInDirectory}`").AppendLine();
        foreach (var file in documents)
        {
            var docName = Path.GetFileName(file);
            Console.WriteLine($"\n  == {docName} ({new FileInfo(file).Length / 1024 / 1024.0:F1} MB)");
            report.AppendLine($"## {docName}").AppendLine().AppendLine("| Bước | Phần | ms | Ngân sách | Kết quả | Ghi chú |").AppendLine("|---|---|---|---|---|---|");
            var steps = Path.GetExtension(file).ToLowerInvariant() switch
            {
                ".xlsx" or ".xlsm" => ExcelSteps,
                ".pptx" or ".pptm" => PowerPointSteps,
                _ => Steps
            };
            foreach (var (id, name, body) in steps)
            {
                if (only is not null && !only.Contains(id))
                {
                    continue;
                }

                foreach (var line in RunStep(host, ui, runner, file, $"{id} {name} [{docName}]", body, timeout))
                {
                    report.AppendLine($"| {id} | {line}");
                }
            }

            report.AppendLine();
        }

        var outDir = Path.Combine(Path.GetDirectoryName(CorpusBuilder.DefaultDirectory(host.AddInDirectory))!, "perf-results");
        Directory.CreateDirectory(outDir);
        var outFile = Path.Combine(outDir, $"perf-{DateTime.Now:yyyyMMdd-HHmmss}.md");
        File.WriteAllText(outFile, report.ToString(), new UTF8Encoding(false));
        Console.WriteLine($"\n  Kết quả: {outFile}");
    }

    /// <summary>The add-in's own [perf] lines (PerfLog lives in the add-in's isolated load context).</summary>
    private static IReadOnlyList<string> PerfLines(AddInHost host)
    {
        try
        {
            var type = host.Core.GetType("OfficeAiChat.Core.Performance.PerfLog");
            return (IReadOnlyList<string>?)type?.GetProperty("Recent")?.GetValue(null) ?? [];
        }
        catch
        {
            return [];
        }
    }

    private static List<string> RunStep(AddInHost host, Control ui, ScenarioRunner runner, string sourcePath, string title, Action<StepContext> body, TimeSpan timeout)
    {
        var lines = new List<string>();
        var copy = Path.Combine(Path.GetTempPath(), "officeai-perf-" + Guid.NewGuid().ToString("N")[..8] + Path.GetExtension(sourcePath));
        File.Copy(sourcePath, copy);
        var ext = Path.GetExtension(sourcePath).ToLowerInvariant();
        var (progId, processName, appLabel) = ext switch
        {
            ".xlsx" or ".xlsm" => ("Excel.Application", "EXCEL", "EXCEL"),
            ".pptx" or ".pptm" => ("PowerPoint.Application", "POWERPNT", "POWERPOINT"),
            _ => ("Word.Application", "WINWORD", "WORD")
        };
        var before = Process.GetProcessesByName(processName).Select(p => p.Id).ToHashSet();
        if (processName == "POWERPNT" && before.Count > 0)
        {
            runner.Skip(title, "PowerPoint của người dùng đang mở (PowerPoint chỉ có 1 tiến trình) — bỏ qua để không đụng vào");
            return lines;
        }

        dynamic? app = null;
        int[] mine = [];
        var parts = new List<(string Label, long Ms, int Budget, string Info)>();
        Func<List<string>> stepPerf = () => [];
        string? error = null;
        var timedOut = false;
        using var cancelWatchdog = new CancellationTokenSource();
        try
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID(progId)!)!;
            Thread.Sleep(400);
            mine = Process.GetProcessesByName(processName).Select(p => p.Id).Where(id => !before.Contains(id)).ToArray();
            if (mine.Length == 0)
            {
                runner.Skip(title, $"{appLabel} did not start a new process (would attach to the user's) — aborted");
                app = null;
                return lines;
            }

            dynamic doc;
            if (processName == "EXCEL")
            {
                app.Visible = false;
                app.DisplayAlerts = false;
                app.AskToUpdateLinks = false;
                doc = app.Workbooks.Open(copy, 0); // UpdateLinks: 0 = never (X-LINK points at a deleted workbook)
            }
            else if (processName == "POWERPNT")
            {
                app.Visible = -1; // selections and native Undo need a window
                app.WindowState = 2; // minimised, out of the user's way
                app.DisplayAlerts = 1; // ppAlertsNone
                doc = app.Presentations.Open(copy, 0, 0, -1);
            }
            else
            {
                app.Visible = false;
                app.DisplayAlerts = 0;
                doc = app.Documents.Open(copy, false, false, false);
            }

            dynamic adapter = host.CreateAdapter(app, ui);
            Ok(Await(adapter.ExecuteOfficeQueryAsync("Print(1);", null)), "warm-up"); // compile/JIT outside the timings
            if (processName == "EXCEL")
            {
                // The first edit of an Excel session creates the hidden undo workbook once (~0.5 s); B2 is the cost
                // of every later edit, so that one-off happens here, outside the timings.
                Ok(Await(adapter.ExecuteOfficeScriptAsync("var warm = 1;", null)), "warm-up script");
            }

            var victims = mine;
            _ = Task.Delay(timeout, cancelWatchdog.Token).ContinueWith(t =>
            {
                if (t.IsCanceled) return;
                timedOut = true;
                foreach (var id in victims)
                {
                    try { Process.GetProcessById(id).Kill(); } catch { }
                }
            }, TaskScheduler.Default);

            var perfBefore = PerfLines(host).Count;
            stepPerf = () => PerfLines(host).Skip(perfBefore).ToList();
            try
            {
                body(new StepContext(app, doc, adapter, parts));
            }
            catch (Exception ex)
            {
                error = (ex.InnerException ?? ex).Message.Split('\n')[0];
            }
            finally
            {
                cancelWatchdog.Cancel();
                foreach (var line in PerfLines(host).Skip(perfBefore))
                {
                    Console.WriteLine($"        {line}");
                }
            }
        }
        catch (Exception ex)
        {
            error ??= (ex.InnerException ?? ex).Message.Split('\n')[0];
        }
        finally
        {
            var alive = mine.Length > 0 && mine.All(id => { try { return !Process.GetProcessById(id).HasExited; } catch { return false; } });
            if (!alive && mine.Length > 0)
            {
                error = timedOut ? $"TREO > {timeout.TotalSeconds:0}s (watchdog đã tắt {appLabel})" : $"{appLabel} CHẾT" + (error is null ? string.Empty : $" ({error})");
            }

            try { if (alive) { if (processName == "WINWORD") app?.Quit(0); else app?.Quit(); } } catch { }
            Program.Release(app);
            Thread.Sleep(400);
            foreach (var id in mine)
            {
                // Wait until it is really gone: the next step must not take it for the user's PowerPoint/Word.
                try { var p = Process.GetProcessById(id); p.Kill(); p.WaitForExit(10_000); } catch { }
            }

            try { File.Delete(copy); } catch { }
        }

        var stepPerfLines = stepPerf();

        // B2 is how long Office is blocked. A script part's wall time also holds compiling the script, which runs off
        // Office's thread (Office stays usable): judge it by the add-in's own "ScriptRun" line when there is one.
        var scriptRuns = new Queue<long>(stepPerfLines
            .Where(l => l.Contains("op=ScriptRun", StringComparison.Ordinal))
            .Select(l => long.TryParse(System.Text.RegularExpressions.Regex.Match(l, @" ms=(\d+)").Groups[1].Value, out var v) ? v : -1));
        for (var i = 0; i < parts.Count; i++)
        {
            if (parts[i].Label == "script" && scriptRuns.Count > 0 && scriptRuns.Dequeue() is var blocked && blocked >= 0 && parts[i].Budget == ScriptFixed)
            {
                parts[i] = (parts[i].Label, blocked, parts[i].Budget, $"Office bị chặn {blocked} ms (tổng {parts[i].Ms} ms gồm biên dịch ngoài luồng Office) {parts[i].Info}".Trim());
            }
        }

        var failures = new List<string>();
        foreach (var (label, ms, budget, info) in parts)
        {
            var status = ms <= budget ? "ok" : "CHẬM";
            if (ms > budget) failures.Add($"{label} {ms} ms > {budget}");
            Console.WriteLine($"    [{status,-4}] {title} · {label}: {ms} ms / {budget} — {info}");
            lines.Add($"{label} | {ms} | {budget} | {status} | {info.Replace('|', '/')} |");
        }

        if (error is not null)
        {
            failures.Add(error);
            Console.WriteLine($"    [LỖI ] {title}: {error}");
            lines.Add($"— | — | — | **LỖI** | {error.Replace('|', '/')} |");
        }

        Console.Out.Flush();
        runner.Run(title, () => Check(failures.Count == 0, string.Join("; ", failures)));
        return lines;
    }
}
