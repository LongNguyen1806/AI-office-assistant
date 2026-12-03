using System.Diagnostics;
using System.Text;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Documents;
using OfficeAiChat.Core.Performance;

namespace OfficeAiChat.Adapters;

/// <summary>
/// The document summary sent with every question (DOC/large-document-performance-process.md, B1 and phase 3).
/// A saved document is read from its .docx on a background thread (no COM, cached until the file changes); only the
/// live parts — the area around the pinned text, headers, comments… — come from Word, and all Word reads share one
/// time budget, so a 1,000-page document blocks Word no longer than a 10-page one. Charts are never asked for their
/// data here: on a chart linked to an external workbook, Chart.SeriesCollection() kills Word (rule R5).
/// </summary>
public sealed partial class WordAdapter
{
    /// <summary>Allowance for the Word (UI thread) part of the summary.</summary>
    internal const int ContextBudgetMs = 1000;

    private const int MaxSummaryLines = 45;
    private const int MaxSummaryChars = 4500;
    private const int WdRefTypeHeading = 1;

    /// <summary>Above this length a count of every paragraph is not worth its cost.</summary>
    internal const int LargeDocumentChars = 300_000;

    internal const string LargeDocumentNote =
        "(Tài liệu lớn: phần còn lại chưa đọc để Word không bị đứng. Dùng office_query với wd.Outline() để xem toàn bộ đề mục, " +
        "wd.ReadText(start, maxChars) để đọc một đoạn theo vị trí ký tự.)";

    public async Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        var total = Stopwatch.StartNew();
        string? savedPath = null;
        try
        {
            savedPath = InvokeOnUi(() => SavedFilePath(TryGetDocument()));
        }
        catch
        {
        }

        WordPackageIndex? index = null;
        if (savedPath is not null)
        {
            index = await Task.Run(() => WordPackageIndex.TryGet(savedPath)).ConfigureAwait(false);
        }

        var budget = TimeBudget.Start(ContextBudgetMs);
        int paragraphs = 0, tables = 0;
        string text;
        try
        {
            text = InvokeOnUi(() =>
            {
                dynamic? doc = TryGetDocument();
                if (doc is null)
                {
                    return string.Empty;
                }

                try
                {
                    return BuildContextOnUi(doc, activePinId, index, budget, out paragraphs, out tables);
                }
                catch
                {
                    return string.Empty;
                }
            });
        }
        catch
        {
            text = string.Empty;
        }

        PerfLog.Record("GetDocumentContext", "Word", total.ElapsedMilliseconds, 1500, budget.WasHit, new Dictionary<string, long>
        {
            ["paras"] = paragraphs,
            ["tables"] = tables,
            ["fromFile"] = index is null ? 0 : 1,
            ["chars"] = text.Length,
        });
        return text;
    }

    /// <summary>The .docx behind <paramref name="doc"/> when the open document has no unsaved changes; else null.</summary>
    private static string? SavedFilePath(dynamic? doc)
    {
        if (doc is null)
        {
            return null;
        }

        try
        {
            if (!(bool)doc.Saved || string.IsNullOrEmpty(Convert.ToString((object?)doc.Path)))
            {
                return null;
            }

            var full = Convert.ToString((object?)doc.FullName);
            return !string.IsNullOrEmpty(full) && File.Exists(full) ? full : null;
        }
        catch
        {
            return null;
        }
    }

    private string BuildContextOnUi(dynamic doc, string? activePinId, WordPackageIndex? index, TimeBudget budget, out int paraCount, out int tableCount)
    {
        string docName = Convert.ToString((object?)doc.Name) ?? "Document";
        tableCount = index?.TableCount ?? SafeCount(() => doc.Tables.Count);
        var sb = new StringBuilder();
        var pages = index?.PageCount is int p ? $", {p} trang" : string.Empty;
        if (index is not null)
        {
            paraCount = index.ParagraphCount;
            sb.AppendLine($"Tài liệu: {docName} ({paraCount} đoạn, {tableCount} bảng{pages})");
        }
        else
        {
            // Paragraphs.Count walks the whole document (~0.7 s on 15,000 paragraphs): a long one gets its length.
            int chars = SafeCount(() => doc.Content.End);
            paraCount = chars <= LargeDocumentChars ? SafeCount(() => doc.Paragraphs.Count) : 0;
            sb.AppendLine(paraCount > 0
                ? $"Tài liệu: {docName} ({paraCount} đoạn, {tableCount} bảng)"
                : $"Tài liệu: {docName} (tài liệu lớn, ~{chars:N0} ký tự, {tableCount} bảng)");
        }

        if (index is not null)
        {
            AppendOutlineFromIndex(sb, index);
        }
        else
        {
            AppendLeadingParagraphsOnUi(sb, doc, budget.Slice(250));
            AppendHeadingsOnUi(sb, doc, budget);
        }

        AppendPinVicinityOnUi(sb, doc, activePinId, budget.Slice(250));

        if (index is not null)
        {
            AppendTablesFromIndex(sb, index);
        }
        else
        {
            AppendTablesOnUi(sb, doc, budget.Slice(300));
        }

        AppendWordHeadersFooters(sb, doc, budget);
        AppendWordNotes(sb, doc, budget);
        AppendWordComments(sb, doc, budget);
        AppendWordRevisions(sb, doc, budget);
        AppendWordShapesAndSmartContent(sb, doc, budget, index);
        AppendWordEquations(sb, doc, budget);
        AppendWordLinksAndControls(sb, doc, budget);
        AppendWordVisualContext(sb, doc, budget, index);

        if (budget.WasHit)
        {
            sb.AppendLine(LargeDocumentNote);
        }

        return sb.ToString().Trim();
    }

    private static int SafeCount(Func<object?> read)
    {
        try { return Convert.ToInt32(read()); }
        catch { return 0; }
    }

    private static string Snippet(string text, int max = 260) => text.Length > max ? text[..max] + "..." : text;

    // ------------------------------------------------------------------ outline

    private static void AppendOutlineFromIndex(StringBuilder sb, WordPackageIndex index)
    {
        var lines = index.LeadingParagraphs.Take(10).Select(x => (x.ParagraphNumber, Line: $"[Đoạn {x.ParagraphNumber}] {Snippet(x.Text)}"))
            .Concat(index.Headings.Select(h => (h.ParagraphNumber, Line: $"[Đề mục {h.Level}] {Snippet(h.Text)}")))
            .OrderBy(x => x.ParagraphNumber)
            .ToList();
        var written = 0;
        foreach (var (_, line) in lines)
        {
            if (written >= MaxSummaryLines || sb.Length >= MaxSummaryChars)
            {
                break;
            }

            sb.AppendLine(line);
            written++;
        }

        var headingsLeft = index.Headings.Count + index.HeadingsSkipped - lines.Take(written).Count(l => l.Line.StartsWith("[Đề mục", StringComparison.Ordinal));
        if (headingsLeft > 0)
        {
            sb.AppendLine($"... còn {headingsLeft} đề mục (wd.Outline() để xem đủ).");
        }
    }

    /// <summary>The first non-empty paragraphs, walked with Next() — never Paragraphs.Item(i) (rule R1).</summary>
    private static void AppendLeadingParagraphsOnUi(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        try
        {
            dynamic? p = doc.Paragraphs.First;
            var number = 0;
            var written = 0;
            while (p is not null && written < 10 && number < 60 && !budget.Expired)
            {
                ScriptKeepAlive.Pulse();
                number++;
                var text = NormalizeWordText(Convert.ToString((object?)p.Range.Text) ?? string.Empty);
                if (!string.IsNullOrWhiteSpace(text))
                {
                    int outline = 10;
                    try { outline = (int)p.OutlineLevel; } catch { }
                    if (outline >= 10)
                    {
                        var listPrefix = SafeString(() => p.Range.ListFormat.ListString);
                        sb.AppendLine($"[Đoạn {number}] {Snippet(string.IsNullOrWhiteSpace(listPrefix) ? text : $"{listPrefix} {text}")}");
                        written++;
                    }
                }

                p = p.Next();
            }
        }
        catch
        {
        }
    }

    /// <summary>All headings in one call (Word's cross-reference list of headings), not a walk over every paragraph.</summary>
    private static void AppendHeadingsOnUi(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired)
        {
            return;
        }

        try
        {
            object? raw = doc.GetCrossReferenceItems(WdRefTypeHeading);
            if (raw is not Array items || items.Length == 0)
            {
                return;
            }

            var written = 0;
            foreach (var item in items)
            {
                var line = Convert.ToString(item) ?? string.Empty;
                var text = line.TrimStart();
                if (text.Length == 0)
                {
                    continue;
                }

                if (written >= MaxSummaryLines || sb.Length >= MaxSummaryChars)
                {
                    sb.AppendLine($"... còn {items.Length - written} đề mục (wd.Outline() để xem đủ).");
                    break;
                }

                var level = 1 + (line.Length - text.Length) / 2; // Word indents deeper headings in this list
                sb.AppendLine($"[Đề mục {Math.Clamp(level, 1, 9)}] {Snippet(NormalizeWordText(text))}");
                written++;
            }
        }
        catch
        {
        }
    }

    private static void AppendPinVicinityOnUi(StringBuilder sb, dynamic doc, string? pinId, TimeBudget budget)
    {
        if (string.IsNullOrEmpty(pinId))
        {
            return;
        }

        try
        {
            if (!(bool)doc.Bookmarks.Exists(pinId))
            {
                return;
            }

            dynamic pin = doc.Bookmarks.Item(pinId).Range;
            int docEnd = (int)doc.Content.End;
            dynamic window = doc.Range(Math.Max(0, (int)pin.Start - 1500), Math.Min(docEnd, (int)pin.End + 1500));
            var written = 0;
            foreach (dynamic p in window.Paragraphs)
            {
                ScriptKeepAlive.Pulse();
                if (written >= 15 || budget.Expired)
                {
                    break;
                }

                var text = NormalizeWordText(Convert.ToString((object?)p.Range.Text) ?? string.Empty);
                if (!string.IsNullOrWhiteSpace(text))
                {
                    sb.AppendLine($"[Gần vùng ghim] {Snippet(text)}");
                    written++;
                }
            }
        }
        catch
        {
        }
    }

    // ------------------------------------------------------------------ tables

    private static void AppendTablesFromIndex(StringBuilder sb, WordPackageIndex index)
    {
        foreach (var t in index.Tables)
        {
            if (sb.Length >= 6500)
            {
                break;
            }

            sb.AppendLine($"[Bảng {t.Number}: {t.Rows}x{t.Columns}{(t.HasMergedCells ? " (có ô gộp)" : string.Empty)}]");
            for (var r = 0; r < t.SampleRows.Count; r++)
            {
                sb.AppendLine($"  Hàng {r + 1}: {string.Join(" | ", t.SampleRows[r])}");
            }
        }
    }

    private static void AppendTablesOnUi(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        try
        {
            var number = 0;
            foreach (dynamic tbl in doc.Tables)
            {
                ScriptKeepAlive.Pulse();
                number++;
                if (number > 6 || sb.Length >= 6500 || budget.Expired)
                {
                    break;
                }

                int rows = SafeCount(() => tbl.Rows.Count);
                int cols = SafeCount(() => tbl.Columns.Count);
                int nested = SafeCount(() => tbl.Tables.Count);
                sb.AppendLine($"[Bảng {number}: {rows}x{cols}{(nested > 0 ? $" (có {nested} bảng con)" : string.Empty)}]");
                for (var r = 1; r <= Math.Min(rows, 3) && !budget.Expired; r++)
                {
                    var cells = new List<string>();
                    for (var c = 1; c <= Math.Min(cols, 10); c++)
                    {
                        ScriptKeepAlive.Pulse();
                        try
                        {
                            var cellText = NormalizeWordText(Convert.ToString((object?)tbl.Cell(r, c).Range.Text) ?? string.Empty);
                            cells.Add(cellText.Length > 80 ? cellText[..80] + "…" : cellText);
                        }
                        catch
                        {
                            cells.Add(string.Empty);
                        }
                    }

                    sb.AppendLine($"  Hàng {r}: {string.Join(" | ", cells)}");
                }
            }
        }
        catch
        {
        }
    }
}
