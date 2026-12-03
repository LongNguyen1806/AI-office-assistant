using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Performance;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// High-level Word COM scripting helpers exposed as <c>wd</c> inside AI-generated Office scripts.
/// Provides style/table inspection, page margins, range formatting, locale-safe Headings,
/// styled tables, find-and-replace, headers/footers/page numbers, and TOC generation.
/// </summary>
public sealed partial class WordScriptToolkit
{
    private const float PointsPerCm = 28.3464567f;

    /// <summary>Tests only: run InsertMarkdown through the paragraph-by-paragraph fallback writer.</summary>
    internal static bool DisableXmlInsertForTests;

    private readonly dynamic _wordApp;
    private readonly object? _document;
    private readonly Action<object>? _onAfterWrite;
    private readonly bool _isReadOnly;

    public WordScriptToolkit(
        dynamic wordApp,
        object? document = null,
        Action<object>? onAfterWrite = null,
        bool isReadOnly = false)
    {
        _wordApp = wordApp ?? throw new ArgumentNullException(nameof(wordApp));
        _document = document;
        _onAfterWrite = onAfterWrite;
        _isReadOnly = isReadOnly;
    }

    private dynamic Document => _document ?? _wordApp.ActiveDocument;

    public int HexColor(string hex) => ParseHexToOleBgr(hex);

    public string InspectStyles(dynamic? doc = null)
    {
        dynamic d = doc ?? Document;
        var sb = new StringBuilder();

        try
        {
            int secCount = Convert.ToInt32((object?)d.Sections.Count);
            if (secCount >= 1)
            {
                dynamic sec1 = GetComItem((object)d.Sections, 1);
                dynamic ps = sec1.PageSetup;
                double topCm = SafeDouble(() => ps.TopMargin) / PointsPerCm;
                double bottomCm = SafeDouble(() => ps.BottomMargin) / PointsPerCm;
                double leftCm = SafeDouble(() => ps.LeftMargin) / PointsPerCm;
                double rightCm = SafeDouble(() => ps.RightMargin) / PointsPerCm;
                int orient = SafeInt(() => ps.Orientation, 0);
                sb.AppendLine(string.Format(
                    CultureInfo.InvariantCulture,
                    "Khổ trang (Section 1): {0} | Lề (cm): Trên {1:0.0#}, Dưới {2:0.0#}, Trái {3:0.0#}, Phải {4:0.0#}",
                    orient == 1 ? "Ngang (Landscape)" : "Dọc (Portrait)",
                    topCm,
                    bottomCm,
                    leftCm,
                    rightCm));
            }
        }
        catch { }

        var headingCounts = new Dictionary<int, int>();
        var styleCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var fontCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        int totalParas = 0;

        try
        {
            // Paragraphs.Count walks the whole document: skipped on a long one (its length is shown instead).
            int chars = SafeInt(() => d.Content.End, 0);
            totalParas = chars <= 300_000 ? Convert.ToInt32((object?)d.Paragraphs.Count) : -chars;
            var budget = TimeBudget.Start(InspectBudgetMs);
            dynamic? p = d.Paragraphs.First;
            for (var i = 1; i <= 200 && p is not null && !budget.Expired; i++, p = NextParagraph(p))
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    int outline = SafeInt(() => p.OutlineLevel, 10);
                    headingCounts[outline] = headingCounts.TryGetValue(outline, out var hc) ? hc + 1 : 1;

                    string? styleName = SafeString(() => p.Range.Style.NameLocal) ?? SafeString(() => p.Style.NameLocal);
                    if (!string.IsNullOrWhiteSpace(styleName))
                    {
                        styleCounts[styleName] = styleCounts.TryGetValue(styleName, out var sc) ? sc + 1 : 1;
                    }

                    string? fontName = SafeString(() => p.Range.Font.Name);
                    double fontSize = SafeDouble(() => p.Range.Font.Size);
                    if (!string.IsNullOrWhiteSpace(fontName))
                    {
                        var fk = fontSize > 0 && fontSize < 200
                            ? string.Format(CultureInfo.InvariantCulture, "{0} {1:0.#}pt", fontName, fontSize)
                            : fontName;
                        fontCounts[fk] = fontCounts.TryGetValue(fk, out var fc) ? fc + 1 : 1;
                    }
                }
                catch { }
            }
        }
        catch { }

        sb.AppendLine(totalParas >= 0 ? $"Tổng đoạn văn: {totalParas}" : $"Tài liệu lớn: ~{-totalParas:N0} ký tự (đếm đoạn bỏ qua; dùng wd.Outline())");
        var headingsSummary = headingCounts
            .Where(kv => kv.Key is >= 1 and <= 9)
            .OrderBy(kv => kv.Key)
            .Select(kv => $"H{kv.Key}: {kv.Value}")
            .ToList();
        int bodyCount = headingCounts.TryGetValue(10, out var bc) ? bc : 0;
        if (headingsSummary.Count > 0 || bodyCount > 0)
        {
            sb.AppendLine($"Phân bố cấp đoạn: {(headingsSummary.Count > 0 ? string.Join(", ", headingsSummary) : "Không có Heading")}; Body: {bodyCount}");
        }

        if (fontCounts.Count > 0)
        {
            var topFonts = fontCounts.OrderByDescending(kv => kv.Value).Take(6).Select(kv => $"{kv.Key} ({kv.Value})");
            sb.AppendLine($"Font phổ biến: {string.Join(", ", topFonts)}");
        }

        if (styleCounts.Count > 0)
        {
            var topStyles = styleCounts.OrderByDescending(kv => kv.Value).Take(8).Select(kv => $"{kv.Key} ({kv.Value})");
            sb.AppendLine($"Styles đang dùng: {string.Join(", ", topStyles)}");
        }

        return sb.ToString().TrimEnd();
    }

    /// <summary>Budget of the read-only inspection helpers (B9).</summary>
    private const int InspectBudgetMs = 800;

    /// <summary>
    /// All headings of the document, one per line: "[start] H{level} text" — start is the character position for
    /// ReadText / doc.Range(start, …). Built from Word's heading list and a forward Find on heading styles, never a
    /// walk over every paragraph, so it stays fast on a 1,000-page document.
    /// </summary>
    public string Outline(int maxItems = 200, dynamic? doc = null)
    {
        dynamic d = doc ?? Document;
        var budget = TimeBudget.Start(1500);
        var sb = new StringBuilder();
        var count = 0;
        try
        {
            int docEnd = (int)d.Content.End;
            int pos = 0;

            // GoTo(next heading) starts after the position, so a heading in the very first paragraph is checked here.
            dynamic first = d.Paragraphs.First;
            int firstLevel = SafeInt(() => first.OutlineLevel, 10);
            if (firstLevel is >= 1 and <= 9)
            {
                string firstText = CleanCellText(Convert.ToString((object?)first.Range.Text));
                if (firstText.Length > 0)
                {
                    sb.AppendLine($"[0] H{firstLevel} {(firstText.Length > 150 ? firstText[..150] + "…" : firstText)}");
                    count++;
                }

                pos = (int)first.Range.End;
            }

            while (count < maxItems && !budget.Expired && pos < docEnd)
            {
                ScriptKeepAlive.Pulse();
                dynamic next = d.Range(pos, pos).GoTo(11 /* wdGoToHeading */, 2 /* wdGoToNext */);
                int start = (int)next.Start;
                if (start < pos || (start == pos && pos > 0))
                {
                    break; // no further heading
                }

                dynamic para = next.Paragraphs[1];
                int level = SafeInt(() => para.OutlineLevel, 10);
                string text = CleanCellText(Convert.ToString((object?)para.Range.Text));
                if (level is >= 1 and <= 9 && text.Length > 0)
                {
                    sb.AppendLine($"[{start}] H{level} {(text.Length > 150 ? text[..150] + "…" : text)}");
                    count++;
                }

                int after = (int)para.Range.End;
                if (after <= pos)
                {
                    break;
                }

                pos = after;
            }
        }
        catch { }

        if (count == 0)
        {
            return "Không tìm thấy đề mục (Heading) nào.";
        }

        if (budget.WasHit || count >= maxItems)
        {
            sb.AppendLine($"... (dừng ở {count} đề mục; gọi Outline(maxItems) lớn hơn hoặc ReadText từ vị trí cuối để đọc tiếp)");
        }

        return sb.ToString().TrimEnd();
    }

    /// <summary>
    /// Text from character position <paramref name="start"/> (at most <paramref name="maxChars"/>), cut at a paragraph
    /// end, followed by "[next=N]" when more text follows — read a large document part by part with one COM call each.
    /// </summary>
    public string ReadText(int start = 0, int maxChars = 4000, dynamic? doc = null)
    {
        dynamic d = doc ?? Document;
        int docEnd = (int)d.Content.End;
        start = Math.Clamp(start, 0, docEnd);
        maxChars = Math.Clamp(maxChars, 200, 20000);
        int end = Math.Min(docEnd, start + maxChars);
        string text = Convert.ToString((object?)d.Range(start, end).Text) ?? string.Empty;
        if (end < docEnd)
        {
            var cut = text.LastIndexOf('\r');
            if (cut > maxChars / 2)
            {
                text = text[..(cut + 1)];
                end = start + cut + 1;
            }
        }

        text = text.Replace("\r\a", "\n").Replace('\r', '\n').Replace('\a', ' ').Replace('\v', '\n');
        return end < docEnd ? $"{text.TrimEnd()}\n[next={end}]" : text.TrimEnd();
    }

    private static dynamic? NextParagraph(dynamic p)
    {
        try { return p.Next(); }
        catch { return null; }
    }

    private static string? SafeStringRaw(Func<object?> read)
    {
        try { return Convert.ToString(read()); }
        catch { return null; }
    }

    public string InspectTables(dynamic? doc = null)
    {
        dynamic d = doc ?? Document;
        int tableCount = 0;
        try { tableCount = Convert.ToInt32((object?)d.Tables.Count); } catch { }
        if (tableCount == 0)
        {
            return "Tài liệu không có bảng nào.";
        }

        var sb = new StringBuilder();
        sb.AppendLine($"Tổng số bảng: {tableCount}");
        int limit = Math.Min(tableCount, 30);
        var budget = TimeBudget.Start(InspectBudgetMs);
        var t = 0;
        foreach (dynamic tbl in d.Tables)
        {
            ScriptKeepAlive.Pulse();
            if (++t > limit || budget.Expired)
            {
                if (budget.Expired && t <= limit) limit = t - 1;
                break;
            }

            try
            {
                int rows = Convert.ToInt32((object?)tbl.Rows.Count);
                int cols = Convert.ToInt32((object?)tbl.Columns.Count);
                int nested = SafeInt(() => tbl.Tables.Count, 0);

                var headers = new List<string>();
                bool hasMerged = false;
                int headerCols = Math.Min(cols, 12);
                for (var c = 1; c <= headerCols; c++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic cell = tbl.Cell(1, c);
                        var raw = Convert.ToString((object?)cell.Range.Text) ?? string.Empty;
                        headers.Add(CleanCellText(raw));
                    }
                    catch
                    {
                        hasMerged = true;
                        headers.Add("[merged]");
                    }
                }

                if (!hasMerged && rows > 1 && cols > 1)
                {
                    try { _ = tbl.Cell(2, 2); }
                    catch { hasMerged = true; }
                }

                var flags = new List<string>();
                if (hasMerged) flags.Add("có ô gộp");
                if (nested > 0) flags.Add($"{nested} bảng lồng");
                var flagSuffix = flags.Count > 0 ? $" [{string.Join(", ", flags)}]" : string.Empty;
                var colMore = cols > headerCols ? " ..." : string.Empty;
                sb.AppendLine($"- Bảng #{t}: {rows}x{cols}{flagSuffix} | Hàng 1: {string.Join(" | ", headers)}{colMore}");
            }
            catch (Exception ex)
            {
                sb.AppendLine($"- Bảng #{t}: không đọc được ({ex.Message})");
            }
        }

        if (tableCount > limit)
        {
            sb.AppendLine($"... (+{tableCount - limit} bảng khác)");
        }

        return sb.ToString().TrimEnd();
    }

    public string[,] ReadTable(dynamic table, int maxRows = 100, int maxCols = 20)
    {
        if (table is null) throw new ArgumentNullException(nameof(table));
        int totalRows = Convert.ToInt32((object?)table.Rows.Count);
        int totalCols = Convert.ToInt32((object?)table.Columns.Count);
        int rows = Math.Min(Math.Max(0, totalRows), Math.Max(1, maxRows));
        int cols = Math.Min(Math.Max(0, totalCols), Math.Max(1, maxCols));

        var result = new string[rows, cols];
        for (var r = 0; r < rows; r++)
        {
            ScriptKeepAlive.Pulse();
            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                result[r, c] = string.Empty;
            }
        }

        // Fast and exact: the table's WordprocessingML gives every cell with its grid span and vertical merges in one
        // call. Skipped when the table holds pictures (their bytes would come along, rule R9).
        if (SafeInt(() => table.Range.InlineShapes.Count, 1) == 0 &&
            WordTableXml.TryFill(SafeStringRaw(() => table.Range.WordOpenXML), result))
        {
            return result;
        }

        // Cell(r, c) numbers the cells of each row in order, so after a horizontal merge every cell to the right
        // would shift one column left ("AB | C" read as columns 1–2 instead of 1 and 3). Place each cell by its
        // horizontal position instead: the distinct left edges of all cells are the table's grid columns.
        // A merged cell keeps its text in its first grid column; the columns it covers (and vertically merged
        // continuation cells, which Word does not list) stay empty.
        var cells = new List<(int Row, int Index, double Left, double Width, string Text)>();
        int tableLevel = SafeInt(() => table.NestingLevel, 1);
        foreach (dynamic cell in table.Range.Cells)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                if (SafeInt(() => cell.NestingLevel, tableLevel) != tableLevel)
                {
                    continue; // a cell of a table nested inside this one: its text is already in the outer cell
                }

                int row = Convert.ToInt32((object?)cell.RowIndex);
                if (row > rows)
                {
                    break;
                }

                cells.Add((
                    row,
                    SafeInt(() => cell.ColumnIndex, 1),
                    SafeDouble(() => cell.Range.Information(5)), // wdHorizontalPositionRelativeToPage
                    SafeDouble(() => cell.Width),
                    CleanCellText(Convert.ToString((object?)cell.Range.Text))));
            }
            catch
            {
                // Unreadable cell: leave it empty.
            }
        }

        // Without a page layout Information(5) can be unavailable: fall back to summing widths along each row.
        if (cells.Count > 0 && cells.Select(x => Math.Round(x.Left)).Distinct().Count() <= 1 && totalCols > 1)
        {
            cells = cells
                .GroupBy(x => x.Row)
                .SelectMany(g =>
                {
                    double x0 = 0;
                    return g.OrderBy(x => x.Index).Select(x =>
                    {
                        var placed = (x.Row, x.Index, x0, x.Width, x.Text);
                        x0 += x.Width;
                        return placed;
                    }).ToList();
                })
                .ToList();
        }

        var gridLefts = new List<double>();
        foreach (var left in cells.Select(x => x.Left).OrderBy(x => x))
        {
            ScriptKeepAlive.Pulse();
            if (gridLefts.Count == 0 || left - gridLefts[^1] > 2.0)
            {
                gridLefts.Add(left);
            }
        }

        foreach (var cell in cells)
        {
            ScriptKeepAlive.Pulse();
            int col = gridLefts.FindLastIndex(g => g <= cell.Left + 2.0);
            if (col < 0)
            {
                col = Math.Max(0, cell.Index - 1);
            }

            if (col < cols && cell.Row - 1 < rows)
            {
                result[cell.Row - 1, col] = cell.Text;
            }
        }

        return result;
    }

    private static bool SafeBool(Func<object?> read)
    {
        try { return Convert.ToBoolean(read()); }
        catch { return false; }
    }
    private const int CodeTextColor = 0x3B291E;        // #1E293B (BGR)
    private const int CodeBackgroundColor = 0xF9F5F1;  // #F1F5F9 (BGR)

    private void EnsureWritable(string operation)
    {
        if (_isReadOnly)
        {
            throw new InvalidOperationException(
                $"Không được phép gọi '{operation}' trong chế độ chỉ đọc (office_query). Dùng office_run_script khi cần chỉnh sửa.");
        }
    }

    private void NotifyWritten(object? target)
    {
        if (_onAfterWrite is null || target is null)
        {
            return;
        }

        try { _onAfterWrite(target); } catch { }
    }

    private static void ValidateMarginCm(double value, string paramName)
    {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > 15)
        {
            throw new ArgumentOutOfRangeException(paramName, "Lề trang Word phải trong khoảng 0..15 cm.");
        }
    }

    private static string CleanCellText(string? raw)
    {
        if (string.IsNullOrEmpty(raw))
        {
            return string.Empty;
        }

        return raw
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Replace("\a", string.Empty, StringComparison.Ordinal)
            .Trim();
    }
}
