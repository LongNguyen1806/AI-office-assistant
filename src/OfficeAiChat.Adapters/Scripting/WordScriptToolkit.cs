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
public sealed class WordScriptToolkit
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

    public void SetPageMarginsCm(
        double topCm = 2.0,
        double bottomCm = 2.0,
        double leftCm = 3.0,
        double rightCm = 1.5,
        bool landscape = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(SetPageMarginsCm));
        ValidateMarginCm(topCm, nameof(topCm));
        ValidateMarginCm(bottomCm, nameof(bottomCm));
        ValidateMarginCm(leftCm, nameof(leftCm));
        ValidateMarginCm(rightCm, nameof(rightCm));

        dynamic d = doc ?? Document;
        int secCount = Convert.ToInt32((object?)d.Sections.Count);
        int targetOrientation = landscape ? 1 : 0;

        for (var s = 1; s <= secCount; s++)
        {
            ScriptKeepAlive.Pulse();
            dynamic sec = GetComItem((object)d.Sections, s);
            dynamic ps = sec.PageSetup;
            try
            {
                int current = SafeInt(() => ps.Orientation, targetOrientation);
                if (current != targetOrientation)
                {
                    ps.Orientation = targetOrientation;
                }
            }
            catch
            {
                try { ps.Orientation = targetOrientation; } catch { }
            }

            ps.TopMargin = (float)(topCm * PointsPerCm);
            ps.BottomMargin = (float)(bottomCm * PointsPerCm);
            ps.LeftMargin = (float)(leftCm * PointsPerCm);
            ps.RightMargin = (float)(rightCm * PointsPerCm);
        }
    }

    public void FormatRange(
        dynamic range,
        string? fontName = null,
        float? fontSize = null,
        bool? bold = null,
        bool? italic = null,
        bool? underline = null,
        string? colorHex = null,
        int? alignment = null,
        float? lineSpacingMultiple = null,
        float? spaceBeforePt = null,
        float? spaceAfterPt = null,
        float? firstLineIndentCm = null)
    {
        EnsureWritable(nameof(FormatRange));
        if (range is null) throw new ArgumentNullException(nameof(range));

        dynamic font = range.Font;
        if (!string.IsNullOrWhiteSpace(fontName)) font.Name = fontName.Trim();
        if (fontSize.HasValue && fontSize.Value > 0) font.Size = fontSize.Value;
        if (bold.HasValue) font.Bold = bold.Value ? -1 : 0;
        if (italic.HasValue) font.Italic = italic.Value ? -1 : 0;
        if (underline.HasValue) font.Underline = underline.Value ? 1 : 0;
        if (!string.IsNullOrWhiteSpace(colorHex)) font.Color = ParseHexToOleBgr(colorHex);

        bool touchesParagraph = alignment.HasValue || lineSpacingMultiple.HasValue ||
                                spaceBeforePt.HasValue || spaceAfterPt.HasValue || firstLineIndentCm.HasValue;
        if (touchesParagraph)
        {
            dynamic pf = range.ParagraphFormat;
            if (alignment.HasValue) pf.Alignment = Math.Clamp(alignment.Value, 0, 3);
            if (lineSpacingMultiple.HasValue && lineSpacingMultiple.Value > 0)
            {
                pf.LineSpacingRule = 5; // wdLineSpaceMultiple
                pf.LineSpacing = 12f * lineSpacingMultiple.Value;
            }

            if (spaceBeforePt.HasValue) pf.SpaceBefore = Math.Max(0f, spaceBeforePt.Value);
            if (spaceAfterPt.HasValue) pf.SpaceAfter = Math.Max(0f, spaceAfterPt.Value);
            if (firstLineIndentCm.HasValue) pf.FirstLineIndent = firstLineIndentCm.Value * PointsPerCm;
        }

        NotifyWritten((object)range);
    }

    public void ApplyHeading(dynamic range, int level, string? text = null)
    {
        EnsureWritable(nameof(ApplyHeading));
        if (range is null) throw new ArgumentNullException(nameof(range));
        if (level < 1 || level > 9)
        {
            throw new ArgumentOutOfRangeException(nameof(level), "Cấp Heading phải từ 1 đến 9.");
        }

        dynamic target = range;
        if (text is not null && (int)range.Start == (int)range.End)
        {
            // A cursor position (e.g. the end of the document): the heading becomes its own paragraph there —
            // never merged into the paragraph that already holds text (which would also restyle that text).
            dynamic para = range.Paragraphs[1].Range;
            string paraText = Convert.ToString((object?)para.Text) ?? string.Empty;
            if (paraText.Trim('\r', '\n', '\a', ' ', '\t').Length > 0)
            {
                bool atParagraphStart = (int)range.Start == (int)para.Start;
                if (atParagraphStart)
                {
                    range.InsertBefore("\r");
                    para = range.Document.Range((int)range.Start, (int)range.Start).Paragraphs[1].Range;
                }
                else
                {
                    para.InsertParagraphAfter();
                    para = para.Paragraphs[(int)para.Paragraphs.Count].Range;
                }
            }

            dynamic inner = para.Duplicate;
            inner.End = (int)para.End - 1;
            inner.Text = text.TrimEnd('\r', '\n');
            inner.Style = -(level + 1);
            NotifyWritten((object)inner);
            return;
        }

        if (text is not null)
        {
            bool handledInPlace = false;
            try
            {
                // Keep the trailing paragraph mark (\r) intact when applying a heading to a Paragraph.Range,
                // otherwise range.Text = text deletes the paragraph break and merges adjacent headings/tables.
                string existing = Convert.ToString((object?)range.Text) ?? string.Empty;
                if (existing.EndsWith('\r') || existing.EndsWith('\n'))
                {
                    int start = Convert.ToInt32((object)range.Start);
                    int end = Convert.ToInt32((object)range.End);
                    if (end > start)
                    {
                        dynamic inner = range.Duplicate;
                        inner.End = end - 1;
                        inner.Text = text.TrimEnd('\r', '\n');
                        target = inner;
                        handledInPlace = true;
                    }
                }
            }
            catch
            {
                handledInPlace = false;
            }

            if (!handledInPlace)
            {
                range.Text = text;
            }
        }

        // Word WdBuiltinStyle constants: wdStyleHeading1 = -2 ... wdStyleHeading9 = -10 (locale-independent).
        target.Style = -(level + 1);
        NotifyWritten((object)target);
    }

    public dynamic CreateStyledTable(
        dynamic range,
        string[] headers,
        string[][] rows,
        string? headerBgHex = "#1F4E79",
        string? headerTextHex = "#FFFFFF",
        string? stripeBgHex = "#F4F7FA",
        string? fontName = null,
        float? fontSize = null,
        bool autoFitWindow = true,
        double[]? columnWidthsPercent = null)
    {
        EnsureWritable(nameof(CreateStyledTable));
        if (range is null) throw new ArgumentNullException(nameof(range));
        if (headers is null || headers.Length == 0 || headers.Length > 30)
        {
            throw new ArgumentException("Số cột tiêu đề bảng phải từ 1 đến 30.", nameof(headers));
        }

        var rowData = rows ?? [];
        if (rowData.Length > 500)
        {
            throw new ArgumentOutOfRangeException(nameof(rows), "Tối đa 500 dòng dữ liệu cho mỗi lần tạo bảng.");
        }

        int cols = headers.Length;
        int totalRows = 1 + rowData.Length;
        dynamic anchor = TableAnchor(range);

        // Fast path: the whole styled table in one InsertXML call (cell-by-cell writes re-laid out the table each time).
        if (!DisableXmlInsertForTests)
        {
            var bookmark = "_OfficeAiTbl" + Guid.NewGuid().ToString("N")[..8];
            var xml = MarkdownWordXml.BuildStyledTable(
                headers, rowData, TryParseColorOrNull(headerBgHex), TryParseColorOrNull(headerTextHex), TryParseColorOrNull(stripeBgHex),
                fontName, fontSize, autoFitWindow, bookmark);
            dynamic d = Document;
            int before = (int)d.Content.End;
            int at = (int)anchor.Start;
            try
            {
                d.Range(at, at).InsertXML(xml);
            }
            catch
            {
                if ((int)d.Content.End != before) throw; // something was written: do not write it a second time
                xml = string.Empty;
            }

            if (xml.Length > 0)
            {
                dynamic bm = d.Bookmarks.Item(bookmark);
                dynamic table = bm.Range.Tables[1];
                try { bm.Delete(); } catch { }
                if (columnWidthsPercent is { Length: > 0 })
                {
                    ApplyColumnWidthsPercent(table, cols, columnWidthsPercent);
                }

                try { NotifyWritten((object)table.Range); } catch { }
                return table;
            }
        }

        dynamic tbl = Document.Tables.Add(anchor, totalRows, cols);

        // A table created in a heading paragraph (e.g. right after "## Heading" in InsertMarkdown) takes over its style:
        // every cell became Heading 2/3 — big bold text that also lands in the table of contents. Cells are body text.
        try
        {
            object? outline = tbl.Cell(1, 1).Range.ParagraphFormat.OutlineLevel;
            if (outline is not null && Convert.ToInt32(outline) is >= 1 and <= 9)
            {
                tbl.Range.Style = -1; // wdStyleNormal
            }
        }
        catch
        {
            // Style reset is best effort; the table itself is in place.
        }

        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            tbl.Cell(1, c + 1).Range.Text = headers[c] ?? string.Empty;
        }

        for (var r = 0; r < rowData.Length; r++)
        {
            ScriptKeepAlive.Pulse();
            var sourceRow = rowData[r] ?? [];
            int copyCols = Math.Min(cols, sourceRow.Length);
            for (var c = 0; c < copyCols; c++)
            {
                ScriptKeepAlive.Pulse();
                tbl.Cell(r + 2, c + 1).Range.Text = sourceRow[c] ?? string.Empty;
            }
        }

        StyleTable(tbl, headerBgHex, headerTextHex, stripeBgHex, fontName, fontSize, repeatHeader: true, autoFitWindow: autoFitWindow);
        if (columnWidthsPercent is { Length: > 0 })
        {
            ApplyColumnWidthsPercent(tbl, cols, columnWidthsPercent);
        }

        return tbl;
    }

    /// <summary>
    /// Column widths as percentages of the page width. Word refuses a percentage outside 0–100 ("The number must be
    /// between 0 and 100"), so the widths are normalised: missing/invalid columns share what is left, and a total
    /// above 100 is scaled down to 100.
    /// </summary>
    internal static double[] NormalizeWidthsPercent(int cols, double[] requested)
    {
        var widths = new double[cols];
        var given = 0;
        double sum = 0;
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            var w = c < requested.Length ? requested[c] : double.NaN;
            if (double.IsFinite(w) && w > 0)
            {
                widths[c] = w;
                sum += w;
                given++;
            }
        }

        var missing = cols - given;
        if (missing > 0)
        {
            // Columns without a width share what is left; when nothing is left they get an average column.
            var share = sum < 100 ? (100 - sum) / missing : (given > 0 ? sum / given : 100.0 / cols);
            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                if (widths[c] <= 0)
                {
                    widths[c] = share;
                    sum += share;
                }
            }
        }

        if (sum > 100)
        {
            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                widths[c] = widths[c] * 100 / sum;
            }
        }

        var result = widths.Select(w => Math.Round(Math.Clamp(w, 1, 100), 2)).ToArray();
        var excess = result.Sum() - 100;
        if (excess > 0)
        {
            // Rounding / the 1% floor pushed the total over 100: take it off the widest column.
            var widest = Array.IndexOf(result, result.Max());
            result[widest] = Math.Round(Math.Max(1, result[widest] - excess), 2);
        }

        return result;
    }

    private static void ApplyColumnWidthsPercent(dynamic tbl, int cols, double[] requested)
    {
        var widths = NormalizeWidthsPercent(cols, requested);
        try { tbl.AllowAutoFit = false; } catch { }
        tbl.PreferredWidthType = 2; // wdPreferredWidthPercent
        tbl.PreferredWidth = (float)Math.Min(100, widths.Sum());
        for (var c = 1; c <= cols; c++)
        {
            ScriptKeepAlive.Pulse();
            dynamic column = tbl.Columns[c];
            column.PreferredWidthType = 2;
            column.PreferredWidth = (float)widths[c - 1];
        }
    }

    /// <summary>
    /// Where a new table goes. Tables.Add replaces whatever the range holds, so a range with text (e.g. a whole
    /// paragraph) gets a new empty paragraph after it and the table goes there; an empty paragraph is used as is.
    /// </summary>
    private static dynamic TableAnchor(dynamic range)
    {
        string text = Convert.ToString((object?)range.Text) ?? string.Empty;
        dynamic para = range.Paragraphs[1].Range;
        string paraText = Convert.ToString((object?)para.Text) ?? string.Empty;
        bool paraEmpty = paraText.Trim('\r', '\n', '\a', ' ', '\t').Length == 0 && (int)para.Tables.Count == 0;
        if (text.Trim('\r', '\n', '\a', ' ', '\t').Length == 0 && paraEmpty)
        {
            return range;
        }

        dynamic last = range.Paragraphs[(int)range.Paragraphs.Count].Range;
        last.InsertParagraphAfter();
        return last.Paragraphs[(int)last.Paragraphs.Count].Range;
    }

    public void StyleTable(
        dynamic table,
        string? headerBgHex = "#1F4E79",
        string? headerTextHex = "#FFFFFF",
        string? stripeBgHex = "#F4F7FA",
        string? fontName = null,
        float? fontSize = null,
        bool repeatHeader = true,
        bool autoFitWindow = true)
    {
        EnsureWritable(nameof(StyleTable));
        if (table is null) throw new ArgumentNullException(nameof(table));

        int totalRows = SafeInt(() => table.Rows.Count, 0);
        int totalCols = SafeInt(() => table.Columns.Count, 0);
        int? hdrBg = TryParseColorOrNull(headerBgHex);
        int? hdrFg = TryParseColorOrNull(headerTextHex);
        int? stripeBg = totalRows >= 3 ? TryParseColorOrNull(stripeBgHex) : null;

        // One table style carries borders, the header look and the stripes: on a long table every direct change
        // re-lays out the whole table (~0.4 s each on 300 rows; stripes row by row took ~15 s). What the style
        // could not show (direct formatting already in the table wins) is then set directly, as before.
        var (bordersOk, headerOk, stripesOk) = totalRows >= 1
            ? TryApplyTableStyle((object)table, hdrBg, hdrFg, stripeBg)
            : (false, false, false);

        if (!bordersOk)
        {
            try { table.Borders.Enable = 1; } catch { }
        }

        // Fit to window = auto-fit on, preferred width 100 %: skipped when the table already is (reads are cheap).
        bool fitsWindow = autoFitWindow &&
                          SafeInt(() => table.PreferredWidthType, 0) == 2 /* wdPreferredWidthPercent */ &&
                          Math.Abs(SafeDouble(() => table.PreferredWidth) - 100) < 0.5 &&
                          SafeInt(() => table.AllowAutoFit, 0) != 0;
        if (!fitsWindow)
        {
            try { table.AutoFitBehavior(autoFitWindow ? 2 : 1); } catch { }
        }

        if (!string.IsNullOrWhiteSpace(fontName) || (fontSize.HasValue && fontSize.Value > 0))
        {
            try
            {
                dynamic rf = table.Range.Font;
                if (!string.IsNullOrWhiteSpace(fontName)) rf.Name = fontName.Trim();
                if (fontSize.HasValue && fontSize.Value > 0) rf.Size = fontSize.Value;
            }
            catch { }
        }

        if (totalRows >= 1)
        {
            try
            {
                dynamic row1 = GetComItem((object)table.Rows, 1);
                if (repeatHeader && SafeInt(() => row1.HeadingFormat, 0) != -1)
                {
                    try { row1.HeadingFormat = -1; } catch { }
                }

                if (!headerOk)
                {
                    try { row1.Range.Font.Bold = -1; } catch { }
                    if (hdrFg.HasValue)
                    {
                        try { row1.Range.Font.Color = hdrFg.Value; } catch { }
                    }

                    if (hdrBg.HasValue)
                    {
                        try { row1.Shading.BackgroundPatternColor = hdrBg.Value; }
                        catch
                        {
                            for (var c = 1; c <= totalCols; c++)
                            {
                                ScriptKeepAlive.Pulse();
                                try { table.Cell(1, c).Shading.BackgroundPatternColor = hdrBg.Value; } catch { }
                            }
                        }
                    }
                }
            }
            catch { }
        }

        if (stripeBg is { } stripe && !stripesOk)
        {
            // Fallback: one call per striped row — Word re-lays out the table each time.
            for (var r = 3; r <= totalRows; r += 2)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic row = GetComItem((object)table.Rows, r);
                    row.Shading.BackgroundPatternColor = stripe;
                }
                catch
                {
                    for (var c = 1; c <= totalCols; c++)
                    {
                        ScriptKeepAlive.Pulse();
                        try { table.Cell(r, c).Shading.BackgroundPatternColor = stripe; } catch { }
                    }
                }
            }
        }

        try { NotifyWritten((object)table.Range); } catch { }
    }

    /// <summary>
    /// Applies the table style "OfficeAI bảng {header bg}-{header text}-{stripe}" (made once per document): borders,
    /// a bold coloured header row, and row banding below it so rows 3, 5, … get the stripe. Says which parts really
    /// show (direct formatting already in the table overrides a style), so the caller sets only the rest directly.
    /// </summary>
    private static (bool Borders, bool Header, bool Stripes) TryApplyTableStyle(object tableObj, int? hdrBg, int? hdrFg, int? stripeBg)
    {
        static string Hex(int? bgr) => bgr is { } v ? MarkdownWordXml.BgrToHex(v) : "-";
        dynamic table = tableObj;
        try
        {
            dynamic d = table.Range.Document;
            var name = $"OfficeAI bảng {Hex(hdrBg)}-{Hex(hdrFg)}-{Hex(stripeBg)}";
            dynamic style;
            try
            {
                style = d.Styles[name];
            }
            catch
            {
                style = d.Styles.Add(name, 3 /* wdStyleTypeTable */);
                dynamic ts = style.Table;
                foreach (var b in new[] { -1, -2, -3, -4, -5, -6 }) // top, left, bottom, right, inside horizontal, inside vertical
                {
                    try { ts.Borders[b].LineStyle = 1; } catch { }
                }

                dynamic firstRow = ts.Condition(0 /* wdFirstRow */);
                firstRow.Font.Bold = -1;
                if (hdrFg.HasValue) firstRow.Font.Color = hdrFg.Value;
                if (hdrBg.HasValue) firstRow.Shading.BackgroundPatternColor = hdrBg.Value;
                if (stripeBg.HasValue)
                {
                    ts.RowStripe = 1;
                    ts.Condition(3 /* wdEvenRowBanding: rows 3, 5, … below the header */).Shading.BackgroundPatternColor = stripeBg.Value;
                }
            }

            if (!string.Equals(SafeString(() => table.Style.NameLocal), name, StringComparison.Ordinal))
            {
                table.Style = name;
            }

            // Every change re-lays out the table: set only the options that differ.
            dynamic t = table;
            if (!(bool)t.ApplyStyleHeadingRows) t.ApplyStyleHeadingRows = true;
            if (!(bool)t.ApplyStyleRowBands) t.ApplyStyleRowBands = true;
            if ((bool)t.ApplyStyleFirstColumn) t.ApplyStyleFirstColumn = false;
            if ((bool)t.ApplyStyleLastRow) t.ApplyStyleLastRow = false;
            if ((bool)t.ApplyStyleLastColumn) t.ApplyStyleLastColumn = false;

            bool borders = SafeInt(() => table.Borders.Enable, 0) != 0;
            bool header = SafeInt(() => table.Cell(1, 1).Range.Font.Bold, 0) == -1 &&
                          (!hdrBg.HasValue || SafeInt(() => table.Cell(1, 1).Shading.BackgroundPatternColor, 0) == hdrBg.Value) &&
                          (!hdrFg.HasValue || SafeInt(() => table.Cell(1, 1).Range.Font.Color, 0) == hdrFg.Value);
            bool stripes = !stripeBg.HasValue ||
                           (SafeInt(() => table.Cell(3, 1).Shading.BackgroundPatternColor, 0) == stripeBg.Value &&
                            SafeInt(() => table.Cell(2, 1).Shading.BackgroundPatternColor, 0) != stripeBg.Value);
            return (borders, header, stripes);
        }
        catch
        {
            return (false, false, false);
        }
    }

    public int ReplaceAll(
        string findText,
        string replaceText,
        bool matchCase = false,
        bool matchWholeWord = false,
        dynamic? scopeRange = null)
    {
        EnsureWritable(nameof(ReplaceAll));
        if (string.IsNullOrEmpty(findText))
        {
            throw new ArgumentException("Chuỗi cần tìm không được để trống.", nameof(findText));
        }

        if (findText.Length > MaxFindTextLength)
        {
            throw new ArgumentException(
                $"Chuỗi cần tìm dài {findText.Length} ký tự; Word chỉ tìm được tối đa {MaxFindTextLength} ký tự. Hãy tìm một đoạn đặc trưng ngắn hơn.",
                nameof(findText));
        }

        var replacement = (replaceText ?? string.Empty).Replace("\r\n", "\r").Replace('\n', '\r');

        dynamic scope = scopeRange ?? Document.Content;
        int start = (int)scope.Start;
        int end = (int)scope.End;

        // Find each match, then write the replacement as plain text. Word's own "replace all" caps the replacement at
        // 255 characters and reads ^ codes in it (^p = new paragraph, ^2 = auto-number...), which mangled user text.
        // In the search text, ^ is escaped as ^^ so it is matched literally.
        // Matches are replaced from the END backwards, and the next search covers only the text BEFORE the last
        // match: neither the inserted text nor, with Track Changes on, the deleted text (which stays in the
        // document as a revision) is ever searched again, and the positions still to search never move.
        var pattern = findText.Replace("^", "^^");

        // Fast path (one Word call instead of ~5 per match, rule R2): Word's own replace-all is safe when the
        // replacement is short plain text — no ^ codes, no paragraph breaks, at most 255 characters — and Track
        // Changes is off (then deleted text could be searched again). The count comes from the scope's text.
        if (replacement.Length <= MaxFindTextLength && replacement.IndexOfAny(['^', '\r', '\a', '\v', '\f']) < 0 &&
            !SafeBool(() => Document.TrackRevisions))
        {
            var expected = CountMatches(Convert.ToString((object?)scope.Text) ?? string.Empty, findText, matchCase, matchWholeWord);
            if (expected == 0)
            {
                return 0;
            }

            dynamic all = scope.Duplicate;
            dynamic replaceFind = all.Find;
            try { replaceFind.ClearFormatting(); } catch { }
            try { replaceFind.Replacement.ClearFormatting(); } catch { }

            // FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Forward,
            // Wrap (0 = wdFindStop: only this scope), Format, ReplaceWith, Replace (2 = wdReplaceAll).
            if (Convert.ToBoolean((object?)replaceFind.Execute(
                    pattern, matchCase, matchWholeWord, false, false, false, true, 0, false, replacement, 2)))
            {
                NotifyWritten((object)scope);
                return expected;
            }
        }

        var count = 0;
        while (start < end && count < MaxReplacements)
        {
            dynamic hit = scope.Duplicate;
            hit.SetRange(start, end);
            dynamic find = hit.Find;
            try { find.ClearFormatting(); } catch { }

            // Positional Find.Execute: FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike,
            // MatchAllWordForms, Forward (false = from the end), Wrap (0 = wdFindStop), Format, ReplaceWith,
            // Replace (0 = wdReplaceNone).
            bool found = Convert.ToBoolean((object?)find.Execute(
                pattern, matchCase, matchWholeWord, false, false, false, false, 0, false, string.Empty, 0));
            if (!found)
            {
                break;
            }

            int hitStart = (int)hit.Start;
            int hitEnd = (int)hit.End;
            if (hitStart < start || hitEnd > end || hitEnd <= hitStart)
            {
                break;
            }

            hit.Text = replacement;
            count++;
            end = hitStart;
        }

        if (count > 0)
        {
            NotifyWritten((object)scope);
        }

        return count;
    }

    private const int MaxFindTextLength = 255;

    /// <summary>Occurrences of <paramref name="find"/> as Word's Find counts them (case, whole word).</summary>
    internal static int CountMatches(string text, string find, bool matchCase, bool matchWholeWord)
    {
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.CurrentCultureIgnoreCase;
        var count = 0;
        for (var i = text.IndexOf(find, comparison); i >= 0; i = text.IndexOf(find, i + Math.Max(1, find.Length), comparison))
        {
            if (matchWholeWord &&
                ((i > 0 && char.IsLetterOrDigit(text[i - 1])) || (i + find.Length < text.Length && char.IsLetterOrDigit(text[i + find.Length]))))
            {
                continue;
            }

            count++;
        }

        return count;
    }

    private static bool SafeBool(Func<object?> read)
    {
        try { return Convert.ToBoolean(read()); }
        catch { return false; }
    }
    private const int MaxReplacements = 10_000;

    public void SetHeaderFooter(
        string? headerText = null,
        string? footerText = null,
        bool addPageNumbers = false,
        int pageNumberAlignment = 2,
        bool differentFirstPage = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(SetHeaderFooter));

        dynamic d = doc ?? Document;
        int secCount = Convert.ToInt32((object?)d.Sections.Count);
        int align = Math.Clamp(pageNumberAlignment, 0, 4);

        for (var s = 1; s <= secCount; s++)
        {
            ScriptKeepAlive.Pulse();
            dynamic sec = GetComItem((object)d.Sections, s);

            if (headerText is not null)
            {
                dynamic hdr = GetComItem((object)sec.Headers, 1); // wdHeaderFooterPrimary = 1
                hdr.Range.Text = headerText;
            }

            if (footerText is not null || addPageNumbers)
            {
                dynamic ftr = GetComItem((object)sec.Footers, 1);
                if (footerText is not null)
                {
                    ftr.Range.Text = footerText;
                }

                if (addPageNumbers)
                {
                    AddPageNumberField(ftr, align);
                }
            }

            // Last: PageNumbers.Add (used before) silently reset "different first page". 0 = first page shows the
            // same header/footer; -1 = the first page (e.g. a cover) has its own, empty one.
            try { sec.PageSetup.DifferentFirstPageHeaderFooter = differentFirstPage ? -1 : 0; } catch { }
        }
    }

    /// <summary>
    /// A PAGE field in its own paragraph at the end of the footer, aligned like the old PageNumbers alignment
    /// (0 left, 1 center, 2 right, 3 inside, 4 outside → right). Skipped when the footer already has one.
    /// </summary>
    private static void AddPageNumberField(dynamic footer, int pageNumberAlignment)
    {
        dynamic story = footer.Range;
        int fieldCount = SafeInt(() => story.Fields.Count, 0);
        for (var i = 1; i <= fieldCount; i++)
        {
            ScriptKeepAlive.Pulse();
            if (SafeInt(() => story.Fields[i].Type, 0) == 33 /* wdFieldPage */)
            {
                return;
            }
        }

        string existing = Convert.ToString((object?)story.Text) ?? string.Empty;
        if (existing.Trim('\r', '\n', ' ', '\t').Length > 0)
        {
            story.InsertParagraphAfter();
        }

        dynamic lastPara = footer.Range.Paragraphs[(int)footer.Range.Paragraphs.Count].Range;
        lastPara.ParagraphFormat.Alignment = pageNumberAlignment switch { 0 => 0, 1 => 1, _ => 2 };
        dynamic at = lastPara.Duplicate;
        at.Collapse(1); // wdCollapseStart
        footer.Range.Fields.Add(at, 33 /* wdFieldPage */);
    }

    public void InsertToc(
        dynamic range,
        int upperLevel = 1,
        int lowerLevel = 3,
        bool includePageNumbers = true)
    {
        EnsureWritable(nameof(InsertToc));
        if (range is null) throw new ArgumentNullException(nameof(range));

        int upper = Math.Clamp(upperLevel, 1, 9);
        int lower = Math.Clamp(lowerLevel, upper, 9);

        dynamic toc = Document.TablesOfContents.Add(
            range,
            true,
            upper,
            lower,
            false,
            string.Empty,
            true,
            includePageNumbers,
            string.Empty,
            true,
            true,
            true);
        try { toc.Update(); } catch { }
        NotifyWritten((object)range);
    }

    /// <summary>
    /// Writes Markdown content into the document with real Word formatting: # headings → built-in Heading styles,
    /// paragraphs → Normal, - / 1. items → bullet / numbered lists (indent = level), &gt; quotes, | pipe tables |
    /// (styled like <see cref="CreateStyledTable"/>), **bold**, *italic*, and a line <c>\pagebreak</c>.
    /// Default: appends at the end of the document. <paramref name="after"/>: inserts right after that range's paragraph.
    /// <paramref name="replaceDocument"/>: clears the document first. Returns a short summary for verification.
    /// </summary>
    public string InsertMarkdown(
        string markdown,
        dynamic? after = null,
        bool replaceDocument = false,
        string? fontName = null,
        float? fontSize = null,
        string? textColorHex = null,
        string? headingColorHex = null,
        float? lineSpacingMultiple = null,
        float? spaceAfterPt = null,
        bool justify = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(InsertMarkdown));
        var blocks = MarkdownBlockParser.Parse(markdown);
        if (blocks.Count == 0)
        {
            return "Không có nội dung Markdown để chèn.";
        }

        dynamic d = doc ?? Document;
        int? textColor = TryParseColorOrNull(textColorHex);
        int? headingColor = TryParseColorOrNull(headingColorHex);

        // pos = start of an EMPTY paragraph that the next block is written into.
        int pos;
        if (replaceDocument)
        {
            d.Content.Delete();
            pos = (int)d.Content.Start;
        }
        else if (after is not null)
        {
            dynamic anchorPara = after.Paragraphs[(int)after.Paragraphs.Count].Range;
            pos = (int)anchorPara.End;
            if (pos >= (int)d.Content.End)
            {
                d.Content.InsertParagraphAfter();
                pos = (int)d.Paragraphs.Last.Range.Start;
            }
            else
            {
                d.Range(pos, pos).InsertBefore("\r");
            }
        }
        else
        {
            dynamic lastPara = d.Paragraphs.Last.Range;
            var lastText = Convert.ToString((object?)lastPara.Text) ?? string.Empty;
            if (lastText.Trim('\r', '\n', ' ', '\a').Length == 0 && (int)lastPara.Tables.Count == 0)
            {
                pos = (int)lastPara.Start;
            }
            else
            {
                d.Content.InsertParagraphAfter();
                pos = (int)d.Paragraphs.Last.Range.Start;
            }
        }

        int startPos = pos;
        int headings = 0, paragraphs = 0, listItems = 0, tables = 0, codeBlocks = 0, inlineCode = 0;
        bool pageBreakBeforeNext = false;
        var listRun = new List<(int Start, int Level)>();
        var warnings = new List<string>();
        MarkdownBlockKind? listKind = null;

        // Fast path: the whole content in one InsertXML call. Falls back to the paragraph-by-paragraph writer below
        // only when Word refuses the XML before anything was written.
        var xmlResult = DisableXmlInsertForTests ? null : TryInsertMarkdownXml(
            d,
            pos,
            blocks,
            new MarkdownWordOptions(fontName, fontSize, textColor, headingColor, lineSpacingMultiple, spaceAfterPt, justify));
        if (xmlResult is not null)
        {
            return xmlResult;
        }

        void FlushList()
        {
            if (listRun.Count == 0) return;
            ApplyListFormat(d, listRun, listKind == MarkdownBlockKind.Numbered, warnings);
            listRun.Clear();
            listKind = null;
        }

        for (var i = 0; i < blocks.Count; i++)
        {
            ScriptKeepAlive.Pulse();
            var block = blocks[i];
            if (block.Kind == MarkdownBlockKind.PageBreak)
            {
                pageBreakBeforeNext = true;
                continue;
            }

            var isList = block.Kind is MarkdownBlockKind.Bullet or MarkdownBlockKind.Numbered;
            if (!isList || listKind != block.Kind)
            {
                FlushList();
            }

            if (block.Kind == MarkdownBlockKind.Table)
            {
                dynamic tbl = CreateStyledTable(d.Range(pos, pos), block.Headers!, block.Rows ?? [], fontName: fontName, fontSize: fontSize);
                if (pageBreakBeforeNext)
                {
                    try { tbl.Rows[1].Range.ParagraphFormat.PageBreakBefore = -1; } catch { }
                    pageBreakBeforeNext = false;
                }

                tables++;
                pos = (int)tbl.Range.End;
                if (i < blocks.Count - 1)
                {
                    dynamic next = d.Range(pos, pos).Paragraphs[1].Range;
                    var nextText = Convert.ToString((object?)next.Text) ?? string.Empty;
                    // Word keeps a paragraph after every table; reuse it when empty, otherwise open a new one.
                    bool reusable = nextText.Trim('\r', '\n', '\a').Length == 0 && (int)next.Tables.Count == 0;
                    if (!reusable)
                    {
                        d.Range(pos, pos).InsertBefore("\r");
                    }
                }

                continue;
            }

            if (block.Kind == MarkdownBlockKind.CodeBlock)
            {
                pos = WriteCodeBlock(d, pos, block.Text, fontSize, pageBreakBeforeNext);
                pageBreakBeforeNext = false;
                codeBlocks++;
                if (blocks.Skip(i + 1).Any(b => b.Kind != MarkdownBlockKind.PageBreak))
                {
                    d.Range(pos, pos).InsertAfter("\r");
                    pos += 1;
                    // The new paragraph inherits the code look: give it back the body formatting.
                    try
                    {
                        dynamic nextPara = d.Range(pos, pos).Paragraphs[1].Range;
                        nextPara.Style = -1;
                        nextPara.ParagraphFormat.Reset();
                        nextPara.Font.Reset();
                    }
                    catch { }
                }

                continue;
            }

            // Write the block into the empty paragraph at pos.
            var text = block.Text.Replace("\r", string.Empty).Replace("\n", "\v");
            dynamic r = d.Range(pos, pos);
            if (text.Length > 0) r.InsertAfter(text);
            r = d.Range(pos, pos + text.Length);
            dynamic para = r.Paragraphs[1].Range;

            try { para.ListFormat.RemoveNumbers(); } catch { }
            if (block.Kind == MarkdownBlockKind.Heading)
            {
                para.Style = -(Math.Clamp(block.Level, 1, 9) + 1); // wdStyleHeading1..9
                try { r.Font.Reset(); } catch { }
                if (!string.IsNullOrWhiteSpace(fontName)) r.Font.Name = fontName.Trim();
                if (headingColor.HasValue) r.Font.Color = headingColor.Value;
                headings++;
            }
            else
            {
                para.Style = -1; // wdStyleNormal
                try { para.ParagraphFormat.Reset(); } catch { }
                try { r.Font.Reset(); } catch { }
                if (!string.IsNullOrWhiteSpace(fontName)) r.Font.Name = fontName.Trim();
                if (fontSize is > 0) r.Font.Size = fontSize.Value;
                if (textColor.HasValue) r.Font.Color = textColor.Value;
                dynamic pf = para.ParagraphFormat;
                if (lineSpacingMultiple is > 0)
                {
                    pf.LineSpacingRule = 5; // wdLineSpaceMultiple
                    pf.LineSpacing = 12f * lineSpacingMultiple.Value;
                }

                if (spaceAfterPt.HasValue) pf.SpaceAfter = Math.Max(0f, spaceAfterPt.Value);
                if (justify && block.Kind is MarkdownBlockKind.Paragraph or MarkdownBlockKind.Quote) pf.Alignment = 3;
                if (block.Kind == MarkdownBlockKind.Quote)
                {
                    pf.LeftIndent = 1f * PointsPerCm;
                    r.Font.Italic = -1;
                }

                if (isList)
                {
                    listKind = block.Kind;
                    listRun.Add((pos, block.Level));
                    listItems++;
                }
                else
                {
                    paragraphs++;
                }
            }

            foreach (var span in block.Spans)
            {
                ScriptKeepAlive.Pulse();
                dynamic sr = d.Range(pos + span.Start, pos + span.Start + span.Length);
                if (span.Bold) sr.Font.Bold = -1;
                if (span.Italic) sr.Font.Italic = -1;
                if (span.Code)
                {
                    try
                    {
                        SetCodeFont(sr.Font);
                        sr.Font.Color = CodeTextColor;
                        sr.Font.Shading.BackgroundPatternColor = CodeBackgroundColor;
                        inlineCode++;
                    }
                    catch { }
                }
            }

            if (pageBreakBeforeNext)
            {
                para.ParagraphFormat.PageBreakBefore = -1;
                pageBreakBeforeNext = false;
            }

            pos += text.Length;
            bool hasMoreContent = blocks.Skip(i + 1).Any(b => b.Kind != MarkdownBlockKind.PageBreak);
            if (hasMoreContent)
            {
                d.Range(pos, pos).InsertAfter("\r"); // split: the next empty paragraph starts after this mark
                pos += 1;
            }
        }

        FlushList();
        NotifyWritten((object)d.Range(startPos, Math.Max(startPos, pos)));
        var summary = $"Đã chèn Markdown: {headings} heading, {paragraphs} đoạn, {listItems} mục danh sách, {tables} bảng" +
                      (codeBlocks > 0 ? $", {codeBlocks} khối code" : string.Empty) +
                      (inlineCode > 0 ? $", {inlineCode} đoạn code ngắn" : string.Empty) + ".";
        return warnings.Count == 0 ? summary : summary + " Cảnh báo: " + string.Join("; ", warnings.Distinct()) + ".";
    }

    /// <summary>
    /// Writes <paramref name="blocks"/> into the empty paragraph at <paramref name="pos"/> with one Range.InsertXML
    /// call, then applies what XML alone does not give the same result for: Word's list commands (numbering that
    /// restarts per list, nested levels) and <see cref="StyleTable"/> (header colours, stripes, fit to window), plus a
    /// check that every heading got its Heading style. Returns null when Word refused the XML (nothing written).
    /// </summary>
    private string? TryInsertMarkdownXml(dynamic d, int pos, IReadOnlyList<MarkdownBlock> blocks, MarkdownWordOptions options)
    {
        var prefix = "_OfficeAiMd" + Guid.NewGuid().ToString("N")[..6];
        var built = MarkdownWordXml.Build(blocks, options, prefix);

        int before = (int)d.Content.End;
        try
        {
            d.Range(pos, pos).InsertXML(built.Xml);
        }
        catch
        {
            if ((int)d.Content.End != before)
            {
                throw; // something was written: do not write it a second time
            }

            return null;
        }

        ScriptKeepAlive.Pulse();
        int end = pos + ((int)d.Content.End - before);
        var warnings = new List<string>();
        var bookmarks = d.Bookmarks;

        dynamic? Bookmark(string name)
        {
            try { return (bool)bookmarks.Exists(name) ? bookmarks.Item(name) : null; }
            catch { return null; }
        }

        // Headings: the styles part maps "heading N" to the document's own style; re-apply it if a document lacked it.
        foreach (var (name, level) in built.HeadingBookmarks)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic? bm = Bookmark(name);
                if (bm is null) continue;
                dynamic para = bm.Range.Paragraphs[1];
                if (Convert.ToInt32((object?)para.OutlineLevel) != level)
                {
                    para.Style = -(level + 1);
                }
            }
            catch { }
        }

        // Lists: one run per list, as in the paragraph writer (numbering restarts at each new list).
        foreach (var run in built.ListItems.GroupBy(item => item.Run))
        {
            ScriptKeepAlive.Pulse();
            var items = new List<(int Start, int Level)>();
            foreach (var item in run)
            {
                ScriptKeepAlive.Pulse();
                dynamic? bm = Bookmark(item.Bookmark);
                if (bm is not null) items.Add(((int)bm.Range.Start, item.Level));
            }

            if (items.Count > 0)
            {
                ApplyListFormat(d, items, run.First().Numbered, warnings);
            }
        }

        // Tables: the same styling CreateStyledTable gives a table.
        foreach (var name in built.TableBookmarks)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic? bm = Bookmark(name);
                if (bm is null) continue;
                dynamic tbl = bm.Range.Tables[1];
                StyleTable(tbl, fontName: options.FontName, fontSize: options.FontSize, repeatHeader: true, autoFitWindow: true);
            }
            catch (Exception ex)
            {
                warnings.Add($"không định dạng được bảng ({ex.GetType().Name}: {ex.Message})");
            }
        }

        foreach (var name in built.HeadingBookmarks.Select(h => h.Bookmark)
                     .Concat(built.ListItems.Select(l => l.Bookmark))
                     .Concat(built.TableBookmarks))
        {
            try { Bookmark(name)?.Delete(); } catch { }
        }

        NotifyWritten((object)d.Range(pos, Math.Max(pos, end)));
        var summary = $"Đã chèn Markdown: {built.Headings} heading, {built.Paragraphs} đoạn, {built.ListItems.Count} mục danh sách, {built.Tables} bảng" +
                      (built.CodeBlocks > 0 ? $", {built.CodeBlocks} khối code" : string.Empty) +
                      (built.InlineCode > 0 ? $", {built.InlineCode} đoạn code ngắn" : string.Empty) + ".";
        return warnings.Count == 0 ? summary : summary + " Cảnh báo: " + string.Join("; ", warnings.Distinct()) + ".";
    }

    /// <summary>Bullet / number formatting of one list (the paragraphs starting at the given positions).</summary>
    private static void ApplyListFormat(dynamic d, IReadOnlyList<(int Start, int Level)> listRun, bool numbered, List<string> warnings)
    {
        try
        {
            dynamic listRange = d.Range(listRun[0].Start, listRun[^1].Start);
            listRange.End = (int)d.Range(listRun[^1].Start, listRun[^1].Start).Paragraphs[1].Range.End;
            if (listRun.All(item => item.Level <= 1))
            {
                if (numbered) listRange.ListFormat.ApplyNumberDefault();
                else listRange.ListFormat.ApplyBulletDefault();
            }
            else
            {
                // The default bullet/number templates have a single level, so nested items need an outline template.
                listRange.ListFormat.ApplyListTemplate(CreateMultiLevelListTemplate(d, numbered), false, 2 /* wdListApplyToSelection */);
                foreach (var (start, level) in listRun)
                {
                    ScriptKeepAlive.Pulse();
                    try { d.Range(start, start).Paragraphs[1].Range.ListFormat.ListLevelNumber = level; } catch { }
                }
            }
        }
        catch (Exception ex)
        {
            // Text is already in place; report so the agent can fix the list formatting itself.
            warnings.Add($"không áp dụng được định dạng danh sách ({ex.GetType().Name}: {ex.Message})");
        }
    }

    private const string CodeFontName = "Consolas";
    private const int CodeTextColor = 0x3B291E;        // #1E293B (BGR)
    private const int CodeBackgroundColor = 0xF9F5F1;  // #F1F5F9 (BGR)

    /// <summary>
    /// Consolas for every font slot: Word files box-drawing characters (├── │ └──, used in folder trees) under the East
    /// Asian slot, so setting only Font.Name left them in the body font and the line mixed.
    /// </summary>
    private static void SetCodeFont(dynamic font)
    {
        font.Name = CodeFontName;
        try { font.NameAscii = CodeFontName; } catch { }
        try { font.NameOther = CodeFontName; } catch { }
        try { font.NameFarEast = CodeFontName; } catch { }
    }

    /// <summary>
    /// Writes a fenced code block into the empty paragraph at <paramref name="pos"/>: one paragraph per code line,
    /// Consolas on a light grey background, single spacing, indentation kept, the block kept on one page when it fits.
    /// Returns the position right after the last code line (before its paragraph mark).
    /// </summary>
    private static int WriteCodeBlock(dynamic d, int pos, string code, float? bodyFontSize, bool pageBreakBefore)
    {
        // Leading spaces matter in code; tabs become 4 spaces so the indentation looks the same in Word.
        var lines = code.Replace("\t", "    ").Split('\n');
        var text = string.Join("\r", lines.Select(l => l.Replace("\v", string.Empty)));
        dynamic r = d.Range(pos, pos);
        r.InsertAfter(text);
        dynamic block = d.Range(pos, pos + text.Length);
        int count;
        try { count = (int)block.Paragraphs.Count; } catch { count = lines.Length; }

        try { block.ListFormat.RemoveNumbers(); } catch { }
        block.Style = -1; // wdStyleNormal
        try { block.ParagraphFormat.Reset(); } catch { }
        try { block.Font.Reset(); } catch { }

        dynamic font = block.Font;
        SetCodeFont(font);
        font.Size = Math.Max(8f, (bodyFontSize is > 0 ? bodyFontSize.Value : 11f) - 1.5f);
        font.Color = CodeTextColor;

        dynamic pf = block.ParagraphFormat;
        pf.Alignment = 0;
        pf.LineSpacingRule = 0; // single
        pf.SpaceBefore = 0f;
        pf.SpaceAfter = 0f;
        pf.LeftIndent = 6f;
        pf.RightIndent = 6f;
        pf.KeepTogether = -1;
        pf.KeepWithNext = -1;
        pf.Shading.BackgroundPatternColor = CodeBackgroundColor;

        try
        {
            dynamic first = block.Paragraphs[1].Range.ParagraphFormat;
            first.SpaceBefore = 4f;
            if (pageBreakBefore) first.PageBreakBefore = -1;
            dynamic last = block.Paragraphs[count].Range.ParagraphFormat;
            last.SpaceAfter = 8f;
            last.KeepWithNext = 0; // the block stays together, but need not stick to what follows
        }
        catch { }

        return pos + text.Length;
    }

    /// <summary>9-level list template: bullets • ◦ ▪ or numbers 1. a. i., each level indented 0.63 cm more.</summary>
    private static dynamic CreateMultiLevelListTemplate(dynamic doc, bool numbered)
    {
        const float step = 18f; // points per level
        string[] bullets = ["•", "◦", "▪"];
        int[] numberStyles = [0 /* arabic */, 4 /* lowercase letter */, 2 /* lowercase roman */];
        dynamic template = Step("ListTemplates.Add", () => doc.ListTemplates.Add(true))!;
        for (var lvl = 1; lvl <= 9; lvl++)
        {
            ScriptKeepAlive.Pulse();
            dynamic level = template.ListLevels[lvl];
            var n = lvl;
            if (numbered)
            {
                Step("NumberFormat", () => level.NumberFormat = $"%{n}.");
                Step("NumberStyle", () => level.NumberStyle = numberStyles[(n - 1) % 3]);
            }
            else
            {
                Step("NumberFormat", () => level.NumberFormat = bullets[(n - 1) % 3]);
                Step("NumberStyle", () => level.NumberStyle = 23); // wdListNumberStyleBullet
            }

            Step("TrailingCharacter", () => level.TrailingCharacter = 0); // tab
            Step("Alignment", () => level.Alignment = 0);
            Step("TextPosition", () => level.TextPosition = step * n);
            Step("TabPosition", () => level.TabPosition = step * n);
            Step("NumberPosition", () => level.NumberPosition = step * (n - 1));
            try { level.StartAt = 1; } catch { }
        }

        return template;

        static object? Step(string name, Func<object?> action)
        {
            try { return action(); }
            catch (Exception ex) { throw new InvalidOperationException($"{name}: {ex.Message}", ex); }
        }
    }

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
