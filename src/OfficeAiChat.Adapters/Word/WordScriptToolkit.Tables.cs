using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Performance;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class WordScriptToolkit
{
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
}
