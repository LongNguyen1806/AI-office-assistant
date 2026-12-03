using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class ExcelScriptToolkit
{
    /// <summary>
    /// Scans a sheet or range (all areas) for Excel formula errors (#DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A, #NULL!).
    /// </summary>
    public string FindFormulaErrors(dynamic rangeOrSheet)
    {
        dynamic rng = ResolveRange((object)rangeOrSheet);
        int areaCount = 1;
        try { areaCount = Math.Max(1, (int)rng.Areas.Count); } catch { areaCount = 1; }

        string sheetName = "Sheet1";
        try { sheetName = Convert.ToString((object?)rng.Worksheet.Name) ?? "Sheet1"; } catch { }

        var errors = new List<string>();
        var notScanned = new List<string>();
        long budget = MaxScanCells;
        for (var a = 1; a <= areaCount; a++)
        {
            ScriptKeepAlive.Pulse();
            dynamic area = areaCount > 1 ? rng.Areas[a] : rng;
            dynamic sheet = area.Worksheet;
            string areaSheetName = Convert.ToString((object?)sheet.Name) ?? sheetName;
            int startRow = (int)area.Row;
            int startCol = (int)area.Column;
            int totalRows = (int)area.Rows.Count;
            int totalCols = (int)area.Columns.Count;
            int rawCols = Math.Min(totalCols, MaxScanCols);
            int rawRows = (int)Math.Min(totalRows, Math.Max(0, budget / Math.Max(1, rawCols)));
            if (rawRows < totalRows || rawCols < totalCols)
            {
                notScanned.Add(rawRows == 0
                    ? $"{areaSheetName}!{Convert.ToString((object?)area.Address[false, false])}"
                    : $"{areaSheetName}: chỉ quét {rawRows:N0}/{totalRows:N0} dòng, {rawCols}/{totalCols} cột");
            }

            if (rawRows == 0)
            {
                continue;
            }

            budget -= (long)rawRows * rawCols;
            object?[,] values = ReadRange2D(area, rawRows, rawCols, useFormula: false);
            object?[,] formulas = ReadRange2D(area, rawRows, rawCols, useFormula: true);

            for (var r = 0; r < rawRows; r++)
            {
                ScriptKeepAlive.Pulse();
                for (var c = 0; c < rawCols; c++)
                {
                    ScriptKeepAlive.Pulse();
                    var addr = $"{areaSheetName}!{ColName(startCol + c)}{startRow + r}";
                    var errCode = TryGetExcelErrorCode(values[r, c]);
                    if (errCode is not null)
                    {
                        errors.Add($"{addr} (_excel_row={startRow + r}) | {errCode} | Công thức: {FormatScalar(formulas[r, c])}");
                    }
                    else if (IsFormulaStoredAsText(values[r, c]))
                    {
                        // A formula that Excel kept as text (cell formatted as Text, or written as a string array):
                        // it shows "=A1+B1" instead of a result.
                        errors.Add($"{addr} (_excel_row={startRow + r}) | CÔNG THỨC DẠNG CHỮ (không tính) | Nội dung: {FormatScalar(values[r, c])} → đặt NumberFormat=\"General\" rồi ghi lại bằng .Formula");
                    }
                }
            }
        }

        var scanNote = notScanned.Count == 0
            ? string.Empty
            : $"\n⚠ Vùng quá lớn, phần chưa quét: {string.Join("; ", notScanned)}. Hãy gọi lại cho từng vùng nhỏ hơn.";
        if (errors.Count == 0)
        {
            return $"Không phát hiện lỗi công thức nào trong {sheetName}!{Convert.ToString((object?)rng.Address[false, false]) ?? "A1"}.{scanNote}";
        }

        var sb = new StringBuilder();
        sb.AppendLine($"Phát hiện {errors.Count} ô lỗi công thức trong {sheetName}:");
        foreach (var line in errors.Take(MaxQueryResultRows))
        {
            ScriptKeepAlive.Pulse();
            sb.AppendLine("- " + line);
        }

        if (errors.Count > MaxQueryResultRows)
        {
            sb.AppendLine($"... (còn {errors.Count - MaxQueryResultRows} ô lỗi khác).");
        }

        return sb.ToString().TrimEnd() + scanNote;
    }

    /// <summary>
    /// Detects hardcoded static values inside predominantly formula-driven columns.
    /// </summary>
    public string FindHardcodedInFormulaColumns(dynamic rangeOrSheet, int? headerRows = null)
    {
        dynamic rng = ResolveRange((object)rangeOrSheet);
        dynamic sheet = rng.Worksheet;
        string sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
        int startRow = (int)rng.Row;
        int startCol = (int)rng.Column;
        int totalRows = (int)rng.Rows.Count;
        int totalCols = (int)rng.Columns.Count;
        int rawCols = Math.Min(MaxScanCols, totalCols);
        int rawRows = (int)Math.Min(totalRows, MaxScanCells / 2 / Math.Max(1, rawCols)); // values + formulas
        var truncatedNote = rawRows < totalRows || rawCols < totalCols
            ? $"\n⚠ Vùng quá lớn: chỉ quét {rawRows:N0}/{totalRows:N0} dòng, {rawCols}/{totalCols} cột."
            : string.Empty;

        object?[,] values = ReadRange2D(rng, rawRows, rawCols, useFormula: false);
        object?[,] formulas = ReadRange2D(rng, rawRows, rawCols, useFormula: true);

        var (firstNonEmpty, lastNonEmpty) = FindNonEmptyRowBounds(values, rawRows, rawCols);
        if (firstNonEmpty < 0)
        {
            return $"Vùng {sheetName} không có dữ liệu.";
        }

        var headerStart = headerRows.HasValue ? firstNonEmpty : SkipTitleRows(values, firstNonEmpty, lastNonEmpty, rawCols);
        var headerCount = headerRows.HasValue
            ? DetermineHeaderRowCount(values, firstNonEmpty, lastNonEmpty, rawCols, headerRows)
            : CountHeaderRows(sheet, values, headerStart, lastNonEmpty, startRow, startCol, rawCols);
        var dataStart = headerStart + headerCount;
        if (dataStart > lastNonEmpty)
        {
            return $"Vùng {sheetName} không có dòng dữ liệu dưới tiêu đề.";
        }

        var findings = new List<string>();
        for (var c = 0; c < rawCols; c++)
        {
            ScriptKeepAlive.Pulse();
            var formulaCount = 0;
            var staticRows = new List<(int RowIdx, string Val)>();

            for (var r = dataStart; r <= lastNonEmpty; r++)
            {
                ScriptKeepAlive.Pulse();
                if (IsEmptyCell(values[r, c]) && IsEmptyCell(formulas[r, c]))
                {
                    continue;
                }

                var fText = FormatScalar(formulas[r, c]);
                if (fText.StartsWith('='))
                {
                    formulaCount++;
                }
                else
                {
                    staticRows.Add((r, FormatScalar(values[r, c])));
                }
            }

            if (formulaCount >= 3 && formulaCount > staticRows.Count && staticRows.Count > 0)
            {
                var colLetter = ColName(startCol + c);
                foreach (var (rowIdx, val) in staticRows)
                {
                    ScriptKeepAlive.Pulse();
                    var excelRow = startRow + rowIdx;
                    findings.Add($"{sheetName}!{colLetter}{excelRow} (_excel_row={excelRow}) | Cột {colLetter} có {formulaCount} công thức nhưng ô này là giá trị tĩnh: \"{val}\"");
                }
            }
        }

        if (findings.Count == 0)
        {
            return $"Không phát hiện ô nhập tĩnh bất thường trong các cột công thức của {sheetName}.{truncatedNote}";
        }

        var sb = new StringBuilder();
        sb.AppendLine($"Phát hiện {findings.Count} ô giá trị tĩnh nằm trong cột công thức ({sheetName}):");
        foreach (var line in findings.Take(MaxQueryResultRows))
        {
            ScriptKeepAlive.Pulse();
            sb.AppendLine("- " + line);
        }

        return sb.ToString().TrimEnd() + truncatedNote;
    }

    /// <summary>
    /// Reconciles two Excel sheets or ranges by a key column, reporting missing rows and value mismatches with _excel_row.
    /// </summary>
    public string ReconcileTables(
        dynamic leftRangeOrSheet,
        dynamic rightRangeOrSheet,
        string keyColumn,
        string[]? compareColumns = null,
        double numericTolerance = 1e-6)
    {
        NormalizedExcelTable left = ExtractNormalizedTable("left", (object)leftRangeOrSheet, null);
        NormalizedExcelTable right = ExtractNormalizedTable("right", (object)rightRangeOrSheet, null);

        int leftKeyIdx = FindColumnIndex(left.Columns, keyColumn);
        int rightKeyIdx = FindColumnIndex(right.Columns, keyColumn);
        if (leftKeyIdx < 0 || rightKeyIdx < 0)
        {
            throw new ArgumentException($"Không tìm thấy cột khóa '{keyColumn}' trên cả hai bảng ({left.SheetName}, {right.SheetName}).");
        }

        var comparePairs = new List<(int LeftIdx, int RightIdx, string ColName)>();
        if (compareColumns is { Length: > 0 })
        {
            foreach (var col in compareColumns)
            {
                ScriptKeepAlive.Pulse();
                int lIdx = FindColumnIndex(left.Columns, col);
                int rIdx = FindColumnIndex(right.Columns, col);
                if (lIdx >= 0 && rIdx >= 0)
                {
                    comparePairs.Add((lIdx, rIdx, left.Columns[lIdx].SqlName));
                }
            }
        }
        else
        {
            for (var li = 0; li < left.Columns.Count; li++)
            {
                ScriptKeepAlive.Pulse();
                if (li == leftKeyIdx)
                {
                    continue;
                }

                var col = left.Columns[li];
                var ri = FindColumnIndex(right.Columns, col.SqlName);
                if (ri >= 0 && ri != rightKeyIdx)
                {
                    comparePairs.Add((li, ri, col.SqlName));
                }
            }
        }

        var leftMap = new Dictionary<string, NormalizedExcelRow>(StringComparer.OrdinalIgnoreCase);
        var leftDuplicates = new List<string>();
        foreach (var row in left.Rows)
        {
            ScriptKeepAlive.Pulse();
            var key = FormatScalar(row.Values[leftKeyIdx]);
            if (string.IsNullOrWhiteSpace(key))
            {
                continue;
            }

            if (!leftMap.TryAdd(key, row))
            {
                leftDuplicates.Add($"{key} (_excel_row={row.ExcelRow})");
            }
        }

        var rightMap = new Dictionary<string, NormalizedExcelRow>(StringComparer.OrdinalIgnoreCase);
        var rightDuplicates = new List<string>();
        foreach (var row in right.Rows)
        {
            ScriptKeepAlive.Pulse();
            var key = FormatScalar(row.Values[rightKeyIdx]);
            if (string.IsNullOrWhiteSpace(key))
            {
                continue;
            }

            if (!rightMap.TryAdd(key, row))
            {
                rightDuplicates.Add($"{key} (_excel_row={row.ExcelRow})");
            }
        }

        var onlyLeft = new List<string>();
        var onlyRight = new List<string>();
        var mismatches = new List<string>();
        var exactMatches = 0;

        foreach (var (key, lRow) in leftMap)
        {
            ScriptKeepAlive.Pulse();
            if (!rightMap.TryGetValue(key, out var rRow))
            {
                onlyLeft.Add($"Key=\"{key}\" ({left.SheetName} _excel_row={lRow.ExcelRow})");
                continue;
            }

            var diffs = new List<string>();
            foreach (var (li, ri, colName) in comparePairs)
            {
                ScriptKeepAlive.Pulse();
                var lv = lRow.Values[li];
                var rv = rRow.Values[ri];
                if (!AreCellValuesEqual(lv, rv, numericTolerance))
                {
                    diffs.Add($"{colName}: {FormatScalar(lv)} != {FormatScalar(rv)}");
                }
            }

            if (diffs.Count > 0)
            {
                mismatches.Add($"Key=\"{key}\" ({left.SheetName} _excel_row={lRow.ExcelRow} vs {right.SheetName} _excel_row={rRow.ExcelRow}): {string.Join("; ", diffs)}");
            }
            else
            {
                exactMatches++;
            }
        }

        foreach (var (key, rRow) in rightMap)
        {
            ScriptKeepAlive.Pulse();
            if (!leftMap.ContainsKey(key))
            {
                onlyRight.Add($"Key=\"{key}\" ({right.SheetName} _excel_row={rRow.ExcelRow})");
            }
        }

        var sb = new StringBuilder();
        sb.AppendLine($"Đối chiếu {left.SheetName}!{left.Address} ({left.Rows.Count} dòng) vs {right.SheetName}!{right.Address} ({right.Rows.Count} dòng) theo khóa '{keyColumn}':");
        sb.AppendLine($"- Khớp hoàn toàn: {exactMatches} | Lệch giá trị: {mismatches.Count} | Chỉ có ở {left.SheetName}: {onlyLeft.Count} | Chỉ có ở {right.SheetName}: {onlyRight.Count}");

        if (leftDuplicates.Count > 0 || rightDuplicates.Count > 0)
        {
            sb.AppendLine($"- Cảnh báo khóa trùng: {left.SheetName}={leftDuplicates.Count}, {right.SheetName}={rightDuplicates.Count}");
        }

        AppendSection(sb, $"Dòng lệch giá trị ({mismatches.Count})", mismatches);
        AppendSection(sb, $"Chỉ có ở {left.SheetName} ({onlyLeft.Count})", onlyLeft);
        AppendSection(sb, $"Chỉ có ở {right.SheetName} ({onlyRight.Count})", onlyRight);

        return sb.ToString().TrimEnd();
    }

    private static string? TryGetExcelErrorCode(object? val)
    {
        if (val is int code)
        {
            return code switch
            {
                -2146826288 => "#NULL!",
                -2146826281 => "#DIV/0!",
                -2146826273 => "#VALUE!",
                -2146826265 => "#REF!",
                -2146826259 => "#NAME?",
                -2146826252 => "#NUM!",
                -2146826246 => "#N/A",
                _ => null
            };
        }

        if (val is string s)
        {
            var trimmed = s.Trim();
            if (trimmed is "#NULL!" or "#DIV/0!" or "#VALUE!" or "#REF!" or "#NAME?" or "#NUM!" or "#N/A")
            {
                return trimmed;
            }
        }

        return null;
    }

    private static int FindColumnIndex(IReadOnlyList<NormalizedColumn> columns, string columnKey)
    {
        var sanitized = SanitizeIdentifier(columnKey, columnKey);
        for (var i = 0; i < columns.Count; i++)
        {
            ScriptKeepAlive.Pulse();
            var col = columns[i];
            if (string.Equals(col.SqlName, columnKey, StringComparison.OrdinalIgnoreCase)
                || string.Equals(col.SqlName, sanitized, StringComparison.OrdinalIgnoreCase)
                || string.Equals(col.DisplayHeader, columnKey, StringComparison.OrdinalIgnoreCase)
                || string.Equals(col.ExcelCol, columnKey, StringComparison.OrdinalIgnoreCase))
            {
                return i;
            }
        }

        return -1;
    }

    private static bool AreCellValuesEqual(object? a, object? b, double numericTolerance)
    {
        if (IsEmptyCell(a) && IsEmptyCell(b))
        {
            return true;
        }

        if (IsNumericValue(a) && IsNumericValue(b))
        {
            var da = Convert.ToDouble(a, CultureInfo.InvariantCulture);
            var db = Convert.ToDouble(b, CultureInfo.InvariantCulture);
            return Math.Abs(da - db) <= numericTolerance;
        }

        return string.Equals(FormatScalar(a), FormatScalar(b), StringComparison.OrdinalIgnoreCase);
    }

    private static void AppendSection(StringBuilder sb, string title, IReadOnlyList<string> items)
    {
        if (items.Count == 0)
        {
            return;
        }

        sb.AppendLine();
        sb.AppendLine($"{title}:");
        foreach (var item in items.Take(50))
        {
            ScriptKeepAlive.Pulse();
            sb.AppendLine("  * " + item);
        }

        if (items.Count > 50)
        {
            sb.AppendLine($"  * ... (còn {items.Count - 50} dòng khác).");
        }
    }
}
