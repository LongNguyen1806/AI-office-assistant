using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class ExcelScriptToolkit
{
    /// <summary>
    /// Inspects a sheet or range as a normalized database table (flattening merged headers,
    /// inferring SQL types, mapping Excel column letters, and returning real sample rows with _excel_row).
    /// </summary>
    public string InspectSchema(dynamic rangeOrSheet, int? headerRows = null)
    {
        NormalizedExcelTable table = ExtractNormalizedTable("data", (object)rangeOrSheet, headerRows);
        var sb = new StringBuilder();
        sb.AppendLine($"Bảng: {table.SheetName}!{table.Address} | Tổng số dòng dữ liệu: {table.Rows.Count} (từ hàng {table.FirstDataExcelRow} đến {table.LastDataExcelRow})");
        foreach (var note in table.Notes)
        {
            ScriptKeepAlive.Pulse();
            sb.AppendLine(note);
        }

        sb.AppendLine("Cấu trúc cột (Schema):");
        sb.AppendLine("SQL_Column | Excel_Col | Type | Header_Label");
        foreach (var col in table.Columns)
        {
            ScriptKeepAlive.Pulse();
            sb.AppendLine($"{col.SqlName} | {col.ExcelCol} | {col.SqlType} | {col.DisplayHeader}");
        }

        if (table.Rows.Count > 0)
        {
            var sampleCount = Math.Min(5, table.Rows.Count);
            sb.AppendLine();
            sb.AppendLine($"Mẫu {sampleCount} dòng đầu (kèm _excel_row):");
            sb.AppendLine("_excel_row | " + string.Join(" | ", table.Columns.Select(c => c.SqlName)));
            for (var i = 0; i < sampleCount; i++)
            {
                ScriptKeepAlive.Pulse();
                var row = table.Rows[i];
                var cells = row.Values.Select(v => FormatScalar(v));
                sb.AppendLine($"{row.ExcelRow} | {string.Join(" | ", cells)}");
            }
        }

        return sb.ToString().TrimEnd();
    }

    private NormalizedExcelTable ExtractNormalizedTable(string tableName, dynamic rangeOrSheet, int? explicitHeaderRows)
    {
        dynamic rng = ResolveRange(rangeOrSheet);
        dynamic sheet = rng.Worksheet;
        string sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
        string address = Convert.ToString((object?)rng.Address[false, false]) ?? "A1";

        int startRow = (int)rng.Row;
        int startCol = (int)rng.Column;
        int totalRows = (int)rng.Rows.Count;
        int totalCols = (int)rng.Columns.Count;
        int rawCols = Math.Min(MaxTableCols, totalCols);
        int rawRows = (int)Math.Min(Math.Min(MaxTableRows, totalRows), MaxScanCells / Math.Max(1, rawCols));
        var notes = new List<string>();
        if (rawRows < totalRows || rawCols < totalCols)
        {
            notes.Add($"⚠ Vùng quá lớn: chỉ nạp {rawRows:N0}/{totalRows:N0} dòng, {rawCols}/{totalCols} cột — kết quả (COUNT/SUM...) KHÔNG đầy đủ; hãy truy vấn từng vùng nhỏ hơn.");
        }

        object?[,] values = ReadRange2D(rng, rawRows, rawCols, useFormula: false);

        var (firstNonEmpty, lastNonEmpty) = FindNonEmptyRowBounds(values, rawRows, rawCols);
        if (firstNonEmpty < 0)
        {
            return new NormalizedExcelTable(tableName, sheetName, address, 0, 0, [], []);
        }

        // Titles above the table ("BẢNG TỶ GIÁ…", "Nguồn: … | Ngày: …") are not column headers.
        int headerStart = firstNonEmpty;
        if (!explicitHeaderRows.HasValue)
        {
            headerStart = SkipTitleRows(values, firstNonEmpty, lastNonEmpty, rawCols);
            if (headerStart > firstNonEmpty)
            {
                notes.Add($"Bỏ qua {CountNonEmptyRows(values, firstNonEmpty, headerStart - 1, rawCols)} dòng tiêu đề/ghi chú phía trên (hàng {startRow + firstNonEmpty}–{startRow + headerStart - 1}).");
            }
        }

        int headerCount = explicitHeaderRows.HasValue
            ? DetermineHeaderRowCount(values, firstNonEmpty, lastNonEmpty, rawCols, explicitHeaderRows)
            : CountHeaderRows(sheet, values, headerStart, lastNonEmpty, startRow, startCol, rawCols);

        var headerEndRow = headerStart + headerCount - 1;
        var dataStartRow = headerEndRow + 1;
        notes.Add(headerCount == 1
            ? $"Dòng tiêu đề cột: hàng {startRow + headerStart}. Nếu sai, truyền headerRows hoặc một vùng chính xác."
            : $"Dòng tiêu đề cột: hàng {startRow + headerStart}–{startRow + headerEndRow} (tiêu đề nhiều cấp). Nếu sai, truyền headerRows hoặc một vùng chính xác.");

        // Notes under the table ("Lưu ý: …" in one cell of a wide table) are not data rows.
        int lastDataRow = lastNonEmpty;
        int width = TableWidth(values, headerStart, lastNonEmpty, rawCols);
        while (lastDataRow > dataStartRow && width >= 3 && IsTitleLikeRow(values, lastDataRow, rawCols, width))
        {
            lastDataRow--;
            while (lastDataRow > dataStartRow && NonEmptyCount(values, lastDataRow, rawCols) == 0) lastDataRow--;
        }

        if (lastDataRow < lastNonEmpty)
        {
            notes.Add($"Bỏ qua dòng ghi chú cuối bảng (hàng {startRow + lastDataRow + 1}–{startRow + lastNonEmpty}).");
        }

        lastNonEmpty = lastDataRow;

        // Build flattened header labels, propagating horizontal merged header values if needed.
        var displayHeaders = new string[rawCols];
        var sqlNames = new string[rawCols];
        var usedSqlNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "_excel_row" };

        for (var c = 0; c < rawCols; c++)
        {
            ScriptKeepAlive.Pulse();
            var parts = new List<string>();
            for (var hr = headerStart; hr <= headerEndRow; hr++)
            {
                ScriptKeepAlive.Pulse();
                var cellText = FormatScalar(values[hr, c]);
                if (string.IsNullOrWhiteSpace(cellText))
                {
                    cellText = (string)TryReadMergedHeaderText(sheet, startRow + hr, startCol + c);
                }

                if (!string.IsNullOrWhiteSpace(cellText) && !parts.Contains(cellText, StringComparer.OrdinalIgnoreCase))
                {
                    parts.Add(cellText);
                }
            }

            var excelCol = ColName(startCol + c);
            var display = parts.Count > 0 ? string.Join(" / ", parts) : $"Col_{excelCol}";
            displayHeaders[c] = display;

            var baseSql = SanitizeIdentifier(display, $"col_{excelCol}");
            var uniqueSql = baseSql;
            var suffix = 2;
            while (!usedSqlNames.Add(uniqueSql))
            {
                uniqueSql = $"{baseSql}_{suffix}";
                suffix++;
            }

            sqlNames[c] = uniqueSql;
        }

        // Collect non-empty data rows & infer SQL column types.
        var rows = new List<NormalizedExcelRow>();
        var colAllNumeric = new bool[rawCols];
        var colHasValue = new bool[rawCols];
        Array.Fill(colAllNumeric, true);

        for (var r = dataStartRow; r <= lastNonEmpty; r++)
        {
            ScriptKeepAlive.Pulse();
            var rowVals = new object?[rawCols];
            var hasAny = false;
            for (var c = 0; c < rawCols; c++)
            {
                ScriptKeepAlive.Pulse();
                var v = values[r, c];
                if (!IsEmptyCell(v))
                {
                    hasAny = true;
                    colHasValue[c] = true;
                    if (!IsNumericValue(v))
                    {
                        colAllNumeric[c] = false;
                    }
                }

                rowVals[c] = IsEmptyCell(v) ? null : v;
            }

            if (hasAny)
            {
                rows.Add(new NormalizedExcelRow(startRow + r, rowVals));
            }
        }

        var columns = new List<NormalizedColumn>(rawCols);
        for (var c = 0; c < rawCols; c++)
        {
            ScriptKeepAlive.Pulse();
            var sqlType = colHasValue[c] && colAllNumeric[c] ? "REAL" : "TEXT";
            columns.Add(new NormalizedColumn(sqlNames[c], ColName(startCol + c), displayHeaders[c], sqlType));
        }

        var firstDataExcelRow = rows.Count > 0 ? rows[0].ExcelRow : startRow + dataStartRow;
        var lastDataExcelRow = rows.Count > 0 ? rows[^1].ExcelRow : firstDataExcelRow;
        return new NormalizedExcelTable(tableName, sheetName, address, firstDataExcelRow, lastDataExcelRow, columns, rows)
        {
            Notes = notes
        };
    }

    private static int NonEmptyCount(object?[,] values, int row, int cols)
    {
        var n = 0;
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            if (!IsEmptyCell(values[row, c])) n++;
        }

        return n;
    }

    private static int CountNonEmptyRows(object?[,] values, int from, int to, int cols)
    {
        var n = 0;
        for (var r = from; r <= to; r++)
        {
            ScriptKeepAlive.Pulse();
            if (NonEmptyCount(values, r, cols) > 0) n++;
        }

        return n;
    }

    /// <summary>The table's width: the most filled cells in any of the first 50 non-empty rows.</summary>
    private static int TableWidth(object?[,] values, int from, int to, int cols)
    {
        var width = 0;
        var seen = 0;
        for (var r = from; r <= to && seen < 50; r++)
        {
            ScriptKeepAlive.Pulse();
            var n = NonEmptyCount(values, r, cols);
            if (n == 0) continue;
            seen++;
            width = Math.Max(width, n);
        }

        return width;
    }

    /// <summary>A title, subtitle or note line: text only, and far fewer filled cells than the table is wide.</summary>
    private static bool IsTitleLikeRow(object?[,] values, int row, int cols, int width)
    {
        var n = NonEmptyCount(values, row, cols);
        return n > 0 && width >= 2 && n < width && (n == 1 || n * 3 <= width) && IsLikelyHeaderRow(values, row, cols);
    }

    /// <summary>Skips leading title/subtitle rows (and the blank rows around them); at most 6 rows.</summary>
    private static int SkipTitleRows(object?[,] values, int firstNonEmpty, int lastNonEmpty, int cols)
    {
        int width = TableWidth(values, firstNonEmpty, lastNonEmpty, cols);
        int r = firstNonEmpty;
        int skipped = 0;
        while (r < lastNonEmpty && skipped < 6)
        {
            if (NonEmptyCount(values, r, cols) == 0)
            {
                r++;
                continue;
            }

            if (!IsTitleLikeRow(values, r, cols, width))
            {
                break;
            }

            r++;
            skipped++;
        }

        while (r < lastNonEmpty && NonEmptyCount(values, r, cols) == 0) r++;
        return skipped == 0 ? firstNonEmpty : r;
    }

    /// <summary>
    /// One header row, unless it groups columns with horizontally merged cells (e.g. "Quý 1" over "T1 | T2 | T3"):
    /// then the text-only rows below it are header levels too (at most 3 rows in all). A text-only data row is never
    /// taken for a header just because it has no numbers.
    /// </summary>
    private static int CountHeaderRows(dynamic sheet, object?[,] values, int headerStart, int lastNonEmpty, int startRow, int startCol, int cols)
    {
        var hasGroupedHeader = false;
        for (var c = 0; c < cols && !hasGroupedHeader; c++)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic cell = sheet.Cells[startRow + headerStart, startCol + c];
                hasGroupedHeader = (bool)cell.MergeCells && (int)cell.MergeArea.Columns.Count > 1;
            }
            catch
            {
                // Unreadable cell: treat as not merged.
            }
        }

        if (!hasGroupedHeader)
        {
            return 1;
        }

        var count = 1;
        for (var r = headerStart + 1; r <= Math.Min(lastNonEmpty, headerStart + 2); r++)
        {
            ScriptKeepAlive.Pulse();
            if (IsLikelyHeaderRow(values, r, cols) && !IsLikelyDataRow(values, r, cols))
            {
                count++;
            }
            else
            {
                break;
            }
        }

        return Math.Min(count, Math.Max(1, lastNonEmpty - headerStart));
    }

    private static (int FirstNonEmpty, int LastNonEmpty) FindNonEmptyRowBounds(object?[,] values, int rawRows, int rawCols)
    {
        var firstNonEmpty = -1;
        var lastNonEmpty = -1;
        for (var r = 0; r < rawRows; r++)
        {
            ScriptKeepAlive.Pulse();
            var hasAny = false;
            for (var c = 0; c < rawCols; c++)
            {
                ScriptKeepAlive.Pulse();
                if (!IsEmptyCell(values[r, c]))
                {
                    hasAny = true;
                    break;
                }
            }

            if (hasAny)
            {
                if (firstNonEmpty < 0)
                {
                    firstNonEmpty = r;
                }

                lastNonEmpty = r;
            }
        }

        return (firstNonEmpty, lastNonEmpty);
    }

    private static int DetermineHeaderRowCount(object?[,] values, int firstNonEmpty, int lastNonEmpty, int rawCols, int? explicitHeaderRows)
    {
        if (explicitHeaderRows.HasValue)
        {
            return Math.Clamp(explicitHeaderRows.Value, 1, Math.Max(1, lastNonEmpty - firstNonEmpty + 1));
        }

        var headerCount = 1;
        var maxProbe = Math.Min(3, lastNonEmpty - firstNonEmpty);
        for (var offset = 1; offset <= maxProbe; offset++)
        {
            ScriptKeepAlive.Pulse();
            var rowIdx = firstNonEmpty + offset;
            if (IsLikelyHeaderRow(values, rowIdx, rawCols) && !IsLikelyDataRow(values, rowIdx, rawCols))
            {
                headerCount = offset + 1;
            }
            else
            {
                break;
            }
        }

        return headerCount;
    }

    private static bool IsLikelyHeaderRow(object?[,] values, int rowIdx, int cols)
    {
        var nonEmpty = 0;
        var textCells = 0;
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            var v = values[rowIdx, c];
            if (IsEmptyCell(v))
            {
                continue;
            }

            nonEmpty++;
            if (!IsNumericValue(v))
            {
                textCells++;
            }
        }

        return nonEmpty > 0 && textCells == nonEmpty;
    }

    private static bool IsLikelyDataRow(object?[,] values, int rowIdx, int cols)
    {
        var numeric = 0;
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            if (IsNumericValue(values[rowIdx, c]))
            {
                numeric++;
            }
        }

        return numeric >= 2;
    }

    private static string TryReadMergedHeaderText(dynamic sheet, int row, int col)
    {
        try
        {
            dynamic cell = sheet.Cells[row, col];
            if (!(bool)cell.MergeCells)
            {
                return string.Empty;
            }

            dynamic topLeft = cell.MergeArea.Cells[1, 1];
            // Only propagate horizontal merges (same row) or top-left header labels, avoiding row-below bleed.
            if ((int)topLeft.Row <= row)
            {
                return FormatScalar((object?)topLeft.Value2);
            }

            return string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    private sealed record NormalizedColumn(string SqlName, string ExcelCol, string DisplayHeader, string SqlType);
    private sealed record NormalizedExcelRow(int ExcelRow, object?[] Values);
    private sealed record NormalizedExcelTable(
        string TableName,
        string SheetName,
        string Address,
        int FirstDataExcelRow,
        int LastDataExcelRow,
        IReadOnlyList<NormalizedColumn> Columns,
        IReadOnlyList<NormalizedExcelRow> Rows)
    {
        /// <summary>How the table was read (header row used, skipped title/note rows, truncation) — shown to the agent.</summary>
        public IReadOnlyList<string> Notes { get; init; } = [];
    }
}
