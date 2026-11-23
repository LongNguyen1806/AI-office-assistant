using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// High-performance Excel COM and in-memory SQLite (:memory:) read-only query toolkit
/// exposed as <c>xl</c> inside AI-generated Office scripts.
/// </summary>
public sealed partial class ExcelScriptToolkit
{
    private const int XlUp = -4162;

    /// <summary>Cells read at most per scan (FindFormulaErrors, QuerySql, InspectSchema...); beyond it the result says what was skipped.</summary>
    private const long MaxScanCells = 3_000_000;
    private const int MaxScanCols = 250;

    /// <summary>Rows/columns loaded into SQL; larger tables are reported as truncated, never silently cut.</summary>
    private const int MaxTableRows = 200_000;
    private const int MaxTableCols = MaxScanCols;
    private const int MaxQueryResultRows = 200;
    private const int MaxQueryScanRows = 10000;

    private readonly dynamic _excelApp;
    private readonly Action<object>? _onBeforeRangeWrite;
    private readonly bool _isReadOnly;
    private readonly object? _workbook;

    [GeneratedRegex(@"/\*[\s\S]*?\*/|--[^\r\n]*|'(?:''|[^'])*'", RegexOptions.Compiled)]
    private static partial Regex SqlCommentsAndLiteralsRegex();

    // REPLACE is refused only as a statement ("REPLACE INTO"); replace(x, a, b) is SQLite's string function.
    [GeneratedRegex(@"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|REPLACE(?!\s*\()|TRUNCATE|ATTACH|DETACH|PRAGMA|VACUUM|REINDEX|LOAD_EXTENSION)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled)]
    private static partial Regex ForbiddenSqlKeywordsRegex();

    public ExcelScriptToolkit(dynamic excelApp, Action<object>? onBeforeRangeWrite = null, bool isReadOnly = false, object? workbook = null)
    {
        _excelApp = excelApp ?? throw new ArgumentNullException(nameof(excelApp));
        _onBeforeRangeWrite = onBeforeRangeWrite;
        _isReadOnly = isReadOnly;
        _workbook = workbook;
    }

    /// <summary>Workbook this toolkit is bound to (the pane's own workbook), falling back to the active one.</summary>
    private dynamic Workbook => _workbook ?? _excelApp.ActiveWorkbook;

    /// <summary>
    /// Cell content that would make Excel act outside the workbook: a formula that runs a program is refused, one that
    /// fetches from outside (WEBSERVICE, IMAGE, another workbook...) waits for the user's decision. Plain text that
    /// merely mentions such functions is not a formula and passes. Arrays are checked (and, for "ghi dạng chữ",
    /// rewritten with a leading apostrophe) in place.
    /// </summary>
    private static T EnsureSafeCellContent<T>(T value)
    {
        switch (value)
        {
            case string text:
                return (T)(object)OfficeAiChat.Core.Scripting.ActiveContentGate.Inspect(text, OfficeAiChat.Core.Scripting.ActiveContentContext.Cell);
            case Array array:
                OfficeAiChat.Core.Scripting.ActiveContentGate.InspectArray(array, OfficeAiChat.Core.Scripting.ActiveContentContext.Cell);
                return value;
            default:
                return value;
        }
    }

    private void EnsureWritable(string operation)
    {
        if (_isReadOnly)
        {
            throw new InvalidOperationException(
                $"Không được phép gọi '{operation}' trong chế độ chỉ đọc (<office_query>). Dùng <office_script> khi cần chỉnh sửa.");
        }
    }

    public string ColName(int columnIndex)
    {
        if (columnIndex <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(columnIndex), "Chỉ số cột Excel phải >= 1.");
        }

        var dividend = columnIndex;
        var colName = string.Empty;
        while (dividend > 0)
        {
            var modulo = (dividend - 1) % 26;
            colName = Convert.ToChar('A' + modulo) + colName;
            dividend = (dividend - modulo) / 26;
        }

        return colName;
    }

    public int ColIndex(string columnName)
    {
        if (string.IsNullOrWhiteSpace(columnName))
        {
            throw new ArgumentException("Tên cột không được để trống.");
        }

        var sum = 0;
        foreach (var ch in columnName.Trim().ToUpperInvariant())
        {
            ScriptKeepAlive.Pulse();
            if (ch is < 'A' or > 'Z')
            {
                throw new ArgumentException($"Tên cột không hợp lệ: {columnName}");
            }

            sum = sum * 26 + (ch - 'A' + 1);
        }

        return sum;
    }

    public int LastUsedRow(dynamic sheet, int column = 1)
    {
        try
        {
            int totalRows = (int)sheet.Rows.Count;
            dynamic lastCell = sheet.Cells[totalRows, column];
            return (int)lastCell.End[XlUp].Row;
        }
        catch
        {
            return 1;
        }
    }

    public object?[,] ReadValues(dynamic range)
    {
        dynamic firstArea = (int)range.Areas.Count > 1 ? range.Areas[1] : range;
        int rows = (int)firstArea.Rows.Count;
        int cols = (int)firstArea.Columns.Count;
        return ReadRange2D(firstArea, rows, cols, useFormula: false);
    }

    public object?[,] ReadFormulas(dynamic range)
    {
        dynamic firstArea = (int)range.Areas.Count > 1 ? range.Areas[1] : range;
        int rows = (int)firstArea.Rows.Count;
        int cols = (int)firstArea.Columns.Count;
        return ReadRange2D(firstArea, rows, cols, useFormula: true);
    }

    public int WriteValues(dynamic rangeOrTopLeft, object?[,] data)
    {
        EnsureWritable(nameof(WriteValues));
        EnsureSafeCellContent(data);
        int rows = data.GetLength(0);
        int cols = data.GetLength(1);
        if (rows == 0 || cols == 0)
        {
            return 0;
        }

        dynamic topLeft = rangeOrTopLeft.Cells[1, 1];
        dynamic dest = rows == 1 && cols == 1 ? topLeft : topLeft.Resize[rows, cols];
        _onBeforeRangeWrite?.Invoke((object)dest);

        if (!HasAnyMergedCell(dest))
        {
            dest.Value2 = rows == 1 && cols == 1 ? data[0, 0] : ToVariantArray(data);
            ApplyDateFormats(dest, data);
            return rows * cols;
        }

        var written = WriteAroundMerges((object)dest, rows, cols, (r, c) => data[r, c], (target, value) => target.Value2 = value);
        ApplyDateFormats(dest, data);
        return written;
    }

    /// <summary>
    /// Value2 stores a DateTime as its serial number (46355) and leaves the cell "General", so it would show as a
    /// number: give such cells a date format (with time when there is one), unless the cell already has a format.
    /// </summary>
    private static void ApplyDateFormats(dynamic dest, Array data)
    {
        int rows = data.GetLength(0);
        int cols = data.GetLength(1);
        int r0 = data.GetLowerBound(0);
        int c0 = data.GetLowerBound(1);
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            // One COM call per run of consecutive date cells in the column (a whole date column is one call).
            var r = 0;
            while (r < rows)
            {
                if (data.GetValue(r0 + r, c0 + c) is not DateTime)
                {
                    r++;
                    continue;
                }

                var start = r;
                var hasTime = false;
                while (r < rows && data.GetValue(r0 + r, c0 + c) is DateTime d)
                {
                    hasTime |= d.TimeOfDay != TimeSpan.Zero;
                    r++;
                }

                try
                {
                    dynamic run = dest.Worksheet.Range[dest.Cells[start + 1, c + 1], dest.Cells[r, c + 1]];
                    object? current = run.NumberFormat; // DBNull/null when the run mixes formats
                    if (current is string fmt && (fmt.Length == 0 || string.Equals(fmt, "General", StringComparison.OrdinalIgnoreCase)))
                    {
                        run.NumberFormat = hasTime ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
                    }
                }
                catch
                {
                    // Formatting is cosmetic: never fail the write over it.
                }
            }
        }
    }

    /// <summary>
    /// Writes text that must stay text — code samples, lines starting with = + - @ (decorators, diff lines, formulas
    /// shown as examples) — into cells formatted as Text ("@"), so Excel never turns them into formulas or #NAME?.
    /// </summary>
    public int WriteText(dynamic rangeOrTopLeft, string?[,] texts)
    {
        EnsureWritable(nameof(WriteText));
        int rows = texts.GetLength(0);
        int cols = texts.GetLength(1);
        if (rows == 0 || cols == 0)
        {
            return 0;
        }

        dynamic topLeft = rangeOrTopLeft.Cells[1, 1];
        dynamic dest = rows == 1 && cols == 1 ? topLeft : topLeft.Resize[rows, cols];
        _onBeforeRangeWrite?.Invoke((object)dest);
        dest.NumberFormat = "@";

        if (!HasAnyMergedCell(dest))
        {
            dest.Value2 = rows == 1 && cols == 1 ? (object)(texts[0, 0] ?? string.Empty) : ToVariantArray(texts);
            return rows * cols;
        }

        return WriteAroundMerges((object)dest, rows, cols, (r, c) => texts[r, c] ?? string.Empty, (target, value) => target.Value2 = value);
    }

    /// <summary>Writes each line of <paramref name="multiLineText"/> into its own cell down one column, as text.</summary>
    public int WriteText(dynamic topLeft, string multiLineText)
    {
        var lines = (multiLineText ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var block = new string?[lines.Length, 1];
        for (var i = 0; i < lines.Length; i++)
        {
            ScriptKeepAlive.Pulse();
            block[i, 0] = lines[i];
        }

        return WriteText(topLeft, block);
    }

    public int WriteFormulas(dynamic rangeOrTopLeft, string?[,] formulas, bool useFormula2 = true)
    {
        EnsureWritable(nameof(WriteFormulas));
        EnsureSafeCellContent(formulas);
        int rows = formulas.GetLength(0);
        int cols = formulas.GetLength(1);
        if (rows == 0 || cols == 0)
        {
            return 0;
        }

        dynamic topLeft = rangeOrTopLeft.Cells[1, 1];
        dynamic dest = rows == 1 && cols == 1 ? topLeft : topLeft.Resize[rows, cols];
        _onBeforeRangeWrite?.Invoke((object)dest);

        if (!HasAnyMergedCell(dest))
        {
            object? payload = rows == 1 && cols == 1 ? formulas[0, 0] : ToVariantArray(formulas);
            AssignFormulaPayload(dest, payload, useFormula2);
            return rows * cols;
        }

        return WriteAroundMerges((object)dest, rows, cols, (r, c) => formulas[r, c] ?? string.Empty, (target, value) => AssignFormulaPayload(target, value, useFormula2));
    }

    public void SetFormula2(dynamic cellOrRange, string formula)
    {
        EnsureWritable(nameof(SetFormula2));
        formula = EnsureSafeCellContent(formula);
        _onBeforeRangeWrite?.Invoke((object)cellOrRange);
        AssignFormulaPayload(cellOrRange, formula, useFormula2: true);
    }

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

    /// <summary>
    /// Returns an existing worksheet by name or creates a new one at the end of the active workbook.
    /// </summary>
    public dynamic GetOrCreateSheet(string name, bool clearIfExists = false)
    {
        EnsureWritable(nameof(GetOrCreateSheet));
        var safeName = CleanSheetName(name);
        dynamic wb = Workbook;
        int count = (int)wb.Worksheets.Count;
        for (var i = 1; i <= count; i++)
        {
            ScriptKeepAlive.Pulse();
            dynamic existing = wb.Worksheets[i];
            string existingName = Convert.ToString((object?)existing.Name) ?? string.Empty;
            if (string.Equals(existingName, safeName, StringComparison.OrdinalIgnoreCase))
            {
                if (clearIfExists)
                {
                    try { _onBeforeRangeWrite?.Invoke((object)existing.UsedRange); } catch { }
                    existing.Cells.Clear();
                }

                return existing;
            }
        }

        dynamic lastSheet = wb.Worksheets[count];
        dynamic created = wb.Worksheets.Add(Type.Missing, lastSheet);
        created.Name = safeName;
        return created;
    }

    /// <summary>
    /// A name Excel accepts for a sheet: ": \ / ? * [ ]" replaced by "_", no leading/trailing apostrophe, at most 31
    /// characters, not the reserved "History". With <paramref name="unique"/> (default) a name already used by another
    /// sheet of the workbook gets " (2)", " (3)"... so <c>ws.Name = xl.SafeSheetName(...)</c> never fails.
    /// </summary>
    public string SafeSheetName(string name, bool unique = true)
    {
        var safeName = CleanSheetName(name);
        if (!unique)
        {
            return safeName;
        }

        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            dynamic sheets = Workbook.Sheets;
            int count = (int)sheets.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                taken.Add(Convert.ToString((object?)sheets[i].Name) ?? string.Empty);
            }
        }
        catch
        {
            return safeName;
        }

        if (!taken.Contains(safeName))
        {
            return safeName;
        }

        for (var n = 2; n < 1000; n++)
        {
            ScriptKeepAlive.Pulse();
            var suffix = $" ({n})";
            var candidate = (safeName.Length + suffix.Length > 31 ? safeName[..(31 - suffix.Length)].TrimEnd() : safeName) + suffix;
            if (!taken.Contains(candidate))
            {
                return candidate;
            }
        }

        return safeName;
    }

    private static string CleanSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            throw new ArgumentException("Tên sheet không được để trống.", nameof(name));
        }

        // Excel sheet names: no : \ / ? * [ ], not starting/ending with an apostrophe, at most 31 characters,
        // and "History" is reserved.
        var safeName = Regex.Replace(name.Trim(), @"[:\\/?*\[\]]", "_").Trim('\'').Trim();
        if (safeName.Length > 31)
        {
            safeName = safeName[..31].TrimEnd('\'').TrimEnd();
        }

        if (safeName.Length == 0)
        {
            throw new ArgumentException($"Tên sheet '{name}' không hợp lệ.", nameof(name));
        }

        if (string.Equals(safeName, "History", StringComparison.OrdinalIgnoreCase))
        {
            safeName += "_";
        }

        return safeName;
    }

    /// <summary>
    /// Creates a PivotTable from a validated source range with non-empty column headers.
    /// </summary>
    public dynamic CreatePivotTable(
        dynamic sourceRange,
        dynamic destCell,
        string[]? rowFields = null,
        string[]? colFields = null,
        string[]? valueFields = null,
        string? tableName = null)
    {
        EnsureWritable(nameof(CreatePivotTable));
        sourceRange = ResolveRange((object)sourceRange);
        int cols = (int)sourceRange.Columns.Count;
        int startCol = (int)sourceRange.Column;
        object?[,] headerRow = ReadRange2D(sourceRange, 1, cols, useFormula: false);
        var headerNames = new List<string>(cols);
        for (var c = 0; c < cols; c++)
        {
            ScriptKeepAlive.Pulse();
            if (IsEmptyCell(headerRow[0, c]))
            {
                throw new ArgumentException($"Vùng nguồn PivotTable phải có tiêu đề không rỗng ở tất cả các cột (cột {ColName(startCol + c)} đang trống).");
            }

            headerNames.Add(FormatScalar(headerRow[0, c]));
        }

        // Excel only says "Unable to get the PivotFields property" for a wrong name: name it and list the valid ones.
        var unknown = (rowFields ?? []).Concat(colFields ?? []).Concat(valueFields ?? [])
            .Where(f => !headerNames.Contains(f?.Trim() ?? string.Empty, StringComparer.OrdinalIgnoreCase))
            .ToList();
        if (unknown.Count > 0)
        {
            throw new ArgumentException(
                $"Không có trường {string.Join(", ", unknown.Select(f => $"'{f}'"))} trong dòng tiêu đề của vùng nguồn. Các trường có: {string.Join(", ", headerNames.Select(h => $"'{h}'"))}.");
        }

        dynamic wb = sourceRange.Worksheet.Parent;
        dynamic cache = wb.PivotCaches().Create(1, sourceRange); // 1 = xlDatabase
        string safeName = string.IsNullOrWhiteSpace(tableName)
            ? "Pivot_" + Guid.NewGuid().ToString("N")[..6]
            : tableName.Trim();
        dynamic pt = cache.CreatePivotTable(destCell, safeName);

        if (rowFields is not null)
        {
            foreach (var f in rowFields)
            {
                ScriptKeepAlive.Pulse();
                dynamic pf = pt.PivotFields(f);
                pf.Orientation = 1; // xlRowField
            }
        }

        if (colFields is not null)
        {
            foreach (var f in colFields)
            {
                ScriptKeepAlive.Pulse();
                dynamic pf = pt.PivotFields(f);
                pf.Orientation = 2; // xlColumnField
            }
        }

        if (valueFields is not null)
        {
            foreach (var f in valueFields)
            {
                ScriptKeepAlive.Pulse();
                dynamic pf = pt.PivotFields(f);
                pt.AddDataField(pf, $"Tổng {f}", -4157); // -4157 = xlSum
            }
        }

        return pt;
    }

    public void SortRange(dynamic range, int columnIndex = 1, bool ascending = true, bool hasHeader = true)
    {
        EnsureWritable(nameof(SortRange));
        if (columnIndex <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(columnIndex), "Chỉ số cột sắp xếp phải >= 1.");
        }

        dynamic keyRange = range.Columns[columnIndex];
        int order = ascending ? 1 : 2; // 1 = xlAscending, 2 = xlDescending
        int headerOpt = hasHeader ? 1 : 2; // 1 = xlYes, 2 = xlNo
        range.Sort(keyRange, order, Type.Missing, Type.Missing, 1, Type.Missing, 1, headerOpt);
    }

    public void FilterRange(dynamic range, int columnIndex, string criteria)
    {
        EnsureWritable(nameof(FilterRange));
        if (columnIndex <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(columnIndex), "Chỉ số cột lọc phải >= 1.");
        }

        range.AutoFilter(columnIndex, criteria);
    }

    public void ClearFilter(dynamic sheet)
    {
        EnsureWritable(nameof(ClearFilter));
        try
        {
            if ((bool)sheet.AutoFilterMode)
            {
                sheet.AutoFilterMode = false;
            }
        }
        catch
        {
            // Ignore if sheet has no AutoFilter active.
        }
    }

    public void SetupPrintPage(
        dynamic sheet,
        bool landscape = true,
        int fitToWidth = 1,
        int fitToHeight = 0,
        string? titleRows = null)
    {
        EnsureWritable(nameof(SetupPrintPage));
        dynamic ps = sheet.PageSetup;
        ps.Orientation = landscape ? 2 : 1; // 2 = xlLandscape, 1 = xlPortrait
        try
        {
            ps.PaperSize = 9; // 9 = xlPaperA4
        }
        catch
        {
            // Some virtual/missing printer drivers reject PaperSize assignment.
        }

        ps.Zoom = false;
        ps.FitToPagesWide = fitToWidth <= 0 ? (object)false : fitToWidth;
        ps.FitToPagesTall = fitToHeight <= 0 ? (object)false : fitToHeight;

        if (!string.IsNullOrWhiteSpace(titleRows))
        {
            ps.PrintTitleRows = titleRows;
        }
    }

    /// <summary>"#1F4E79" → the OLE BGR int Excel colors take.</summary>
    public int HexColor(string hex) => ParseHexToOleBgr(hex);

    /// <summary>
    /// Styles a table in a handful of COM calls (a real run spent ~150 generated lines and a per-row loop on this):
    /// header row colored/bold/centered, banded body rows (one conditional-format rule, no loop), thin borders,
    /// optional bold total row, column auto-fit. Returns the range.
    /// </summary>
    public dynamic StyleTable(
        dynamic range,
        string headerBgHex = "#1F4E79",
        string headerTextHex = "#FFFFFF",
        string? stripeBgHex = "#F4F7FA",
        bool totalRow = false,
        string? fontName = null,
        double? fontSize = null,
        string borderHex = "#D7DEE8",
        bool autoFitColumns = true)
    {
        EnsureWritable(nameof(StyleTable));
        _onBeforeRangeWrite?.Invoke((object)range);
        int rows = (int)range.Rows.Count;
        int cols = (int)range.Columns.Count;

        if (!string.IsNullOrWhiteSpace(fontName)) range.Font.Name = fontName;
        if (fontSize is > 0) range.Font.Size = fontSize.Value;
        range.VerticalAlignment = -4108; // xlCenter
        range.Borders.LineStyle = 1;     // xlContinuous
        range.Borders.Color = HexColor(borderHex);

        dynamic header = range.Rows[1];
        header.Interior.Color = HexColor(headerBgHex);
        header.Font.Color = HexColor(headerTextHex);
        header.Font.Bold = true;
        header.HorizontalAlignment = -4108;
        header.WrapText = true;

        int bodyRows = rows - 1 - (totalRow ? 1 : 0);
        if (bodyRows > 1 && !string.IsNullOrWhiteSpace(stripeBgHex))
        {
            dynamic body = range.Worksheet.Range(range.Cells[2, 1], range.Cells[1 + bodyRows, cols]);
            int firstBodyRow = (int)body.Row;
            dynamic band = body.FormatConditions.Add(2, Type.Missing, $"=MOD(ROW()-{firstBodyRow},2)=1"); // xlExpression
            band.Interior.Color = HexColor(stripeBgHex);
        }

        if (totalRow && rows > 1)
        {
            dynamic total = range.Rows[rows];
            total.Font.Bold = true;
            total.Interior.Color = HexColor("#EBF1FA");
            total.Borders[8].LineStyle = 1;   // xlEdgeTop
            total.Borders[9].LineStyle = -4119; // xlEdgeBottom: xlDouble
        }

        if (autoFitColumns)
        {
            range.Columns.AutoFit();
        }

        return range;
    }

    /// <summary>
    /// Title (and optional subtitle) merged across <paramref name="columns"/> columns from <paramref name="topLeft"/>:
    /// banner colors, centered. Use above a table on a new sheet. Returns the title cell.
    /// </summary>
    public dynamic AddTitle(dynamic topLeft, string title, string? subtitle = null, int columns = 6, string bgHex = "#182B49", string textHex = "#FFFFFF")
    {
        EnsureWritable(nameof(AddTitle));
        dynamic ws = topLeft.Worksheet;
        int row = (int)topLeft.Row, col = (int)topLeft.Column;
        dynamic block = ws.Range(ws.Cells[row, col], ws.Cells[row + (string.IsNullOrWhiteSpace(subtitle) ? 0 : 1), col + Math.Max(1, columns) - 1]);
        _onBeforeRangeWrite?.Invoke((object)block);

        dynamic titleRange = ws.Range(ws.Cells[row, col], ws.Cells[row, col + Math.Max(1, columns) - 1]);
        titleRange.Merge();
        titleRange.Value2 = title;
        titleRange.Font.Bold = true;
        titleRange.Font.Size = 14;
        titleRange.Font.Color = HexColor(textHex);
        titleRange.Interior.Color = HexColor(bgHex);
        titleRange.HorizontalAlignment = -4108;
        titleRange.VerticalAlignment = -4108;
        titleRange.RowHeight = 30;

        if (!string.IsNullOrWhiteSpace(subtitle))
        {
            dynamic sub = ws.Range(ws.Cells[row + 1, col], ws.Cells[row + 1, col + Math.Max(1, columns) - 1]);
            sub.Merge();
            sub.Value2 = subtitle;
            sub.Font.Italic = true;
            sub.Font.Color = HexColor(bgHex);
            sub.Interior.Color = HexColor("#D9E1F2");
            sub.HorizontalAlignment = -4108;
        }

        return ws.Cells[row, col];
    }

    public dynamic CreateChart(
        dynamic sheet,
        int chartType = 75,
        double left = 240,
        double top = 20,
        double width = 480,
        double height = 320,
        string? title = null)
    {
        EnsureWritable(nameof(CreateChart));
        dynamic co = sheet.ChartObjects().Add(left, top, width, height);
        dynamic chart = co.Chart;
        chart.ChartType = chartType;
        if (!string.IsNullOrWhiteSpace(title))
        {
            chart.HasTitle = true;
            chart.ChartTitle.Text = title;
        }

        return chart;
    }

    public dynamic AddSeries(
        dynamic chart,
        string name,
        dynamic xRange,
        dynamic yRange,
        bool secondaryAxis = false)
    {
        EnsureWritable(nameof(AddSeries));
        dynamic sc = chart.SeriesCollection();
        dynamic ser = sc.NewSeries();
        ser.Name = name;
        ser.XValues = xRange;
        ser.Values = yRange;
        if (secondaryAxis)
        {
            ser.AxisGroup = 2; // xlSecondary
        }

        return ser;
    }

    public void ConfigureAxis(
        dynamic chart,
        bool isValueAxis,
        bool isSecondary = false,
        bool reverseOrder = false,
        double? min = null,
        double? max = null,
        double? majorUnit = null,
        bool crossesAtMax = false,
        string? title = null)
    {
        EnsureWritable(nameof(ConfigureAxis));
        int axisType = isValueAxis ? 2 : 1; // 2 = xlValue, 1 = xlCategory
        int axisGroup = isSecondary ? 2 : 1; // 2 = xlSecondary, 1 = xlPrimary

        bool hasAxis = false;
        try
        {
            hasAxis = (bool)chart.HasAxis[axisType, axisGroup];
        }
        catch { }

        if (!hasAxis)
        {
            throw new InvalidOperationException($"Loại biểu đồ hiện tại không hỗ trợ trục {(isValueAxis ? "Value (Y)" : "Category (X)")} {(isSecondary ? "phụ" : "chính")}.");
        }

        dynamic axis;
        try
        {
            axis = chart.Axes(axisType, axisGroup);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException($"Không thể cấu hình trục {(isValueAxis ? "Value (Y)" : "Category (X)")} {(isSecondary ? "phụ" : "chính")}: {ex.Message}", ex);
        }

        axis.ReversePlotOrder = reverseOrder;
        if (min.HasValue)
        {
            axis.MinimumScale = min.Value;
        }

        if (max.HasValue)
        {
            axis.MaximumScale = max.Value;
        }

        if (majorUnit.HasValue)
        {
            axis.MajorUnit = majorUnit.Value;
        }

        if (crossesAtMax)
        {
            axis.Crosses = 2; // xlAxisCrossesMaximum
        }

        if (!string.IsNullOrWhiteSpace(title))
        {
            axis.HasTitle = true;
            axis.AxisTitle.Text = title;
        }
    }

    public string InspectChart(dynamic chart)
    {
        var sb = new StringBuilder();
        int chartType = 0;
        try { chartType = (int)chart.ChartType; } catch { }

        var title = string.Empty;
        try
        {
            if ((bool)chart.HasTitle)
            {
                title = FormatScalar((object?)chart.ChartTitle.Text);
            }
        }
        catch { }

        sb.AppendLine($"Biểu đồ ChartType={chartType} | Tiêu đề=\"{title}\"");

        try
        {
            dynamic sc = chart.SeriesCollection();
            int count = (int)sc.Count;
            sb.AppendLine($"Số chuỗi (Series): {count}");
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic ser = chart.SeriesCollection(i);
                string sName = FormatScalar((object?)ser.Name);
                string sFormula = FormatScalar((object?)ser.Formula);
                int sGroup = 1;
                try { sGroup = (int)ser.AxisGroup; } catch { }
                sb.AppendLine($"- Series {i} ({sName}, AxisGroup={sGroup}): {sFormula}");
            }
        }
        catch { }

        AppendAxisSummary(sb, chart, "Trục X chính", 1, 1);
        AppendAxisSummary(sb, chart, "Trục Y chính", 2, 1);
        AppendAxisSummary(sb, chart, "Trục Y phụ", 2, 2);

        return sb.ToString().TrimEnd();
    }

    private static void AppendAxisSummary(StringBuilder sb, dynamic chart, string label, int axisType, int axisGroup)
    {
        try
        {
            if (!(bool)chart.HasAxis[axisType, axisGroup])
            {
                return;
            }

            dynamic axis = chart.Axes(axisType, axisGroup);
            var min = FormatScalar((object?)axis.MinimumScale);
            var max = FormatScalar((object?)axis.MaximumScale);
            var unit = FormatScalar((object?)axis.MajorUnit);
            bool rev = (bool)axis.ReversePlotOrder;
            int crosses = Convert.ToInt32((object?)axis.Crosses, CultureInfo.InvariantCulture);
            var axisTitle = string.Empty;
            try
            {
                if ((bool)axis.HasTitle)
                {
                    axisTitle = FormatScalar((object?)axis.AxisTitle.Text);
                }
            }
            catch { }

            sb.AppendLine($"- {label}: Min={min}, Max={max}, MajorUnit={unit}, ReverseOrder={rev}, Crosses={crosses}, Title=\"{axisTitle}\"");
        }
        catch { }
    }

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

    /// <summary>
    /// Loads the provided sheet/range into an in-memory read-only SQLite database as table 'data'
    /// and executes a read-only SELECT query.
    /// </summary>
    public string QuerySql(string sql, dynamic rangeOrSheet, int? headerRows = null)
    {
        var tables = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase)
        {
            ["data"] = (object)rangeOrSheet
        };
        return QuerySqlInternal(sql, tables, headerRows);
    }

    /// <summary>
    /// Loads named sheets/ranges (pairs: "table1", range1, "table2", range2, ...) into SQLite :memory:
    /// and executes a read-only SELECT/JOIN/GROUP BY query.
    /// </summary>
    public string QuerySql(string sql, params object[] namedTables)
    {
        if (namedTables is null || namedTables.Length == 0)
        {
            return QuerySql(sql, Workbook.ActiveSheet, null);
        }

        if (namedTables.Length == 1 && namedTables[0] is IDictionary<string, object> dict)
        {
            return QuerySqlInternal(sql, dict, null);
        }

        if (namedTables.Length == 1)
        {
            return QuerySql(sql, namedTables[0], null);
        }

        if (namedTables.Length % 2 != 0)
        {
            throw new ArgumentException("Danh sách bảng phải truyền theo cặp (tênBảng, sheetHoặcRange).");
        }

        var map = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < namedTables.Length; i += 2)
        {
            ScriptKeepAlive.Pulse();
            var name = Convert.ToString(namedTables[i]) ?? $"t{(i / 2) + 1}";
            map[name] = namedTables[i + 1];
        }

        return QuerySqlInternal(sql, map, null);
    }

    public static bool IsReadOnlySelectSql(string? sql, out string? error)
    {
        if (string.IsNullOrWhiteSpace(sql))
        {
            error = "Câu lệnh SQL không được để trống.";
            return false;
        }

        var stripped = SqlCommentsAndLiteralsRegex().Replace(sql, " ").Trim();
        if (stripped.EndsWith(';'))
        {
            stripped = stripped[..^1].TrimEnd();
        }

        if (stripped.Contains(';'))
        {
            error = "Chỉ cho phép 1 câu lệnh SELECT duy nhất (không cho phép nhiều câu lệnh ngăn cách bởi ';').";
            return false;
        }

        if (!Regex.IsMatch(stripped, @"^(SELECT|WITH)\b", RegexOptions.IgnoreCase))
        {
            error = "Chỉ cho phép truy vấn chỉ đọc (SELECT hoặc WITH ... SELECT).";
            return false;
        }

        var match = ForbiddenSqlKeywordsRegex().Match(stripped);
        if (match.Success)
        {
            error = $"Từ khóa SQL '{match.Value.ToUpperInvariant()}' bị cấm trong chế độ truy vấn chỉ đọc.";
            return false;
        }

        error = null;
        return true;
    }

    private string QuerySqlInternal(string sql, IDictionary<string, object> tableInputs, int? headerRows)
    {
        if (!IsReadOnlySelectSql(sql, out var validationError))
        {
            throw new InvalidOperationException(validationError);
        }

        var normalizedTables = new List<NormalizedExcelTable>();
        var usedTableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in tableInputs)
        {
            ScriptKeepAlive.Pulse();
            var baseName = SanitizeIdentifier(kv.Key, $"table_{normalizedTables.Count + 1}");
            var uniqueName = baseName;
            var suffix = 2;
            while (!usedTableNames.Add(uniqueName))
            {
                uniqueName = $"{baseName}_{suffix++}";
            }

            normalizedTables.Add(ExtractNormalizedTable(uniqueName, kv.Value, headerRows));
        }

        if (NativeSqlite.Open(ToUtf8Null(":memory:"), out var db) != NativeSqlite.SqliteOk || db == IntPtr.Zero)
        {
            throw new InvalidOperationException("Không thể khởi tạo SQLite :memory: (winsqlite3.dll).");
        }

        try
        {
            foreach (var tbl in normalizedTables)
            {
                ScriptKeepAlive.Pulse();
                var colDefs = new List<string> { "\"_excel_row\" INTEGER" };
                foreach (var col in tbl.Columns)
                {
                    ScriptKeepAlive.Pulse();
                    colDefs.Add($"\"{col.SqlName}\" {col.SqlType}");
                }

                ExecNonQuery(db, $"CREATE TABLE \"{tbl.TableName}\" ({string.Join(", ", colDefs)});");

                if (tbl.Rows.Count == 0)
                {
                    continue;
                }

                ExecNonQuery(db, "BEGIN TRANSACTION;");
                var placeholders = string.Join(", ", Enumerable.Repeat("?", tbl.Columns.Count + 1));
                var insertSql = $"INSERT INTO \"{tbl.TableName}\" VALUES ({placeholders});";
                PrepareStatement(db, insertSql, out var insertStmt);
                try
                {
                    foreach (var row in tbl.Rows)
                    {
                        ScriptKeepAlive.Pulse();
                        NativeSqlite.Reset(insertStmt);
                        NativeSqlite.ClearBindings(insertStmt);
                        NativeSqlite.BindInt64(insertStmt, 1, row.ExcelRow);

                        for (var c = 0; c < tbl.Columns.Count; c++)
                        {
                            ScriptKeepAlive.Pulse();
                            var val = row.Values[c];
                            BindCellValue(insertStmt, c + 2, val, tbl.Columns[c].SqlType);
                        }

                        var stepRc = NativeSqlite.Step(insertStmt);
                        if (stepRc != NativeSqlite.SqliteDone)
                        {
                            throw new InvalidOperationException($"Lỗi nạp dữ liệu vào SQLite: {ReadError(db)}");
                        }
                    }
                }
                finally
                {
                    NativeSqlite.Finalize(insertStmt);
                }

                ExecNonQuery(db, "COMMIT;");
            }

            // Lock database to read-only before executing AI SQL.
            ExecNonQuery(db, "PRAGMA query_only = ON;");

            PrepareStatement(db, sql, out var queryStmt);
            try
            {
                int colCount = NativeSqlite.ColumnCount(queryStmt);
                var colNames = new string[colCount];
                for (var c = 0; c < colCount; c++)
                {
                    ScriptKeepAlive.Pulse();
                    var namePtr = NativeSqlite.ColumnName(queryStmt, c);
                    colNames[c] = namePtr == IntPtr.Zero ? $"col_{c + 1}" : Marshal.PtrToStringUTF8(namePtr) ?? $"col_{c + 1}";
                }

                var rowsOut = new List<string>();
                var totalRows = 0;
                var truncated = false;
                var scanCapped = false;
                while (true)
                {
                    var rc = NativeSqlite.Step(queryStmt);
                    if (rc == NativeSqlite.SqliteRow)
                    {
                        totalRows++;
                        if (rowsOut.Count >= MaxQueryResultRows)
                        {
                            truncated = true;
                            if (totalRows >= MaxQueryScanRows)
                            {
                                scanCapped = true;
                                break;
                            }

                            continue;
                        }

                        var vals = new string[colCount];
                        for (var c = 0; c < colCount; c++)
                        {
                            ScriptKeepAlive.Pulse();
                            vals[c] = ReadSqliteColumn(queryStmt, c);
                        }

                        rowsOut.Add(string.Join(" | ", vals));
                    }
                    else if (rc == NativeSqlite.SqliteDone)
                    {
                        break;
                    }
                    else
                    {
                        throw new InvalidOperationException($"Lỗi thực thi SQL: {ReadError(db)}");
                    }
                }

                var sb = new StringBuilder();
                var totalLabel = scanCapped ? $"{totalRows}+" : totalRows.ToString(CultureInfo.InvariantCulture);
                foreach (var tbl in normalizedTables)
                {
                    ScriptKeepAlive.Pulse();
                    foreach (var note in tbl.Notes.Where(n => n.StartsWith('⚠') || !n.StartsWith("Dòng tiêu đề", StringComparison.Ordinal)))
                    {
                        ScriptKeepAlive.Pulse();
                        sb.AppendLine($"[{tbl.TableName}] {note}");
                    }
                }

                sb.AppendLine($"Kết quả SQL ({totalLabel} dòng):");
                if (colCount > 0)
                {
                    sb.AppendLine(string.Join(" | ", colNames));
                }

                foreach (var line in rowsOut)
                {
                    ScriptKeepAlive.Pulse();
                    sb.AppendLine(line);
                }

                if (truncated)
                {
                    sb.AppendLine($"... (đã hiển thị {MaxQueryResultRows}/{totalLabel} dòng; hãy dùng LIMIT/OFFSET hoặc GROUP BY để thu gọn).");
                }

                return sb.ToString().TrimEnd();
            }
            finally
            {
                NativeSqlite.Finalize(queryStmt);
            }
        }
        finally
        {
            NativeSqlite.Close(db);
        }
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

    private static dynamic ResolveRange(dynamic rangeOrSheet)
    {
        try
        {
            return rangeOrSheet.UsedRange;
        }
        catch
        {
            return rangeOrSheet;
        }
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

    private static bool HasAnyMergedCell(dynamic range)
    {
        try
        {
            object? merged = range.MergeCells;
            return merged is not false;
        }
        catch
        {
            return true;
        }
    }

    private static bool IsNonTopLeftMergedCell(dynamic cell)
    {
        try
        {
            if (!(bool)cell.MergeCells)
            {
                return false;
            }

            dynamic topLeft = cell.MergeArea.Cells[1, 1];
            return (int)cell.Row != (int)topLeft.Row || (int)cell.Column != (int)topLeft.Column;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Copies any 2D array into a fresh object[,]. Excel reads a typed string[,] (a SAFEARRAY of BSTR) as literal
    /// text — "=F5-E5" stays a string and "12.5" stays text — while an object[,] (SAFEARRAY of VARIANT) is parsed
    /// like typed input: formulas become formulas and numeric text becomes numbers. (C# array covariance lets a
    /// string[,] arrive typed as object?[,], so the runtime type has to be checked, not the declared one.)
    /// </summary>
    /// <summary>
    /// Writes a rows×cols block that contains merged cells: halves of rows without a merged cell are written in one
    /// call each, only single rows that hold one are written cell by cell (skipping the covered part of a merge).
    /// One merged cell in 2000 rows: ~20 calls instead of 10 000. Returns the number of cells written.
    /// </summary>
    private static int WriteAroundMerges(object destObj, int rows, int cols, Func<int, int, object?> valueAt, Action<dynamic, object?> assign)
    {
        dynamic dest = destObj;
        dynamic sheet = dest.Worksheet;
        int top = (int)dest.Row;
        int left = (int)dest.Column;
        var written = 0;

        void Part(int r0, int n)
        {
            ScriptKeepAlive.Pulse();
            dynamic block = sheet.Cells[top + r0, left].Resize[n, cols];
            if (!HasAnyMergedCell(block))
            {
                var values = new object?[n, cols];
                for (var r = 0; r < n; r++)
                {
                    for (var c = 0; c < cols; c++) values[r, c] = valueAt(r0 + r, c);
                }

                assign(block, n == 1 && cols == 1 ? values[0, 0] : values);
                written += n * cols;
                return;
            }

            if (n > 1)
            {
                Part(r0, n / 2);
                Part(r0 + n / 2, n - n / 2);
                return;
            }

            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                dynamic cell = sheet.Cells[top + r0, left + c];
                if (IsNonTopLeftMergedCell(cell))
                {
                    continue;
                }

                assign(cell, valueAt(r0, c));
                written++;
            }
        }

        Part(0, rows);
        return written;
    }

    internal static object?[,] ToVariantArray(Array source)
    {
        if (source.Rank != 2)
        {
            throw new ArgumentException("Dữ liệu ghi vào Excel phải là mảng 2 chiều [hàng, cột].");
        }

        if (source.GetType() == typeof(object[,]) && source.GetLowerBound(0) == 0 && source.GetLowerBound(1) == 0)
        {
            return (object?[,])source;
        }

        int rows = source.GetLength(0);
        int cols = source.GetLength(1);
        int r0 = source.GetLowerBound(0);
        int c0 = source.GetLowerBound(1);
        var result = new object?[rows, cols];
        for (var r = 0; r < rows; r++)
        {
            ScriptKeepAlive.Pulse();
            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                result[r, c] = source.GetValue(r0 + r, c0 + c);
            }
        }

        return result;
    }

    private static void AssignFormulaPayload(dynamic target, object? payload, bool useFormula2)
    {
        if (useFormula2)
        {
            try
            {
                target.Formula2 = payload;
                return;
            }
            catch
            {
                // Fallback to .Formula on older Excel builds.
            }
        }

        target.Formula = payload;
    }

    /// <summary>
    /// Inspects non-cell structural metadata of a worksheet or workbook: sheet visibility/protection,
    /// PivotTables, ListObjects, AutoFilter, Comments/ThreadedComments, Named Ranges, FormatConditions, Hyperlinks, Shapes/TextBoxes.
    /// </summary>
    public string InspectSheetMetadata(dynamic sheetOrWorkbook)
    {
        var sb = new StringBuilder();
        object targetObj = (object)sheetOrWorkbook;
        dynamic? wb = null;
        dynamic? targetSheet = null;

        try
        {
            dynamic probe = targetObj;
            _ = probe.Worksheets;
            wb = probe;
        }
        catch
        {
            try
            {
                dynamic probe = targetObj;
                targetSheet = probe.Worksheet;
            }
            catch
            {
                targetSheet = targetObj;
            }
        }

        if (wb is null && targetSheet is not null)
        {
            try { wb = targetSheet.Parent; } catch { }
        }

        if (wb is not null)
        {
            try
            {
                int wsCount = (int)wb.Worksheets.Count;
                sb.AppendLine($"Workbook có {wsCount} sheet:");
                for (var s = 1; s <= Math.Min(40, wsCount); s++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic ws = wb.Worksheets[s];
                        string sName = Convert.ToString((object?)ws.Name) ?? $"Sheet{s}";
                        var flags = new List<string>();
                        try
                        {
                            dynamic used = ws.UsedRange;
                            flags.Add($"{(int)used.Rows.Count}x{(int)used.Columns.Count}");
                        }
                        catch { }

                        try
                        {
                            int vis = (int)ws.Visible;
                            if (vis == 0) flags.Add("ẨN");
                            else if (vis == 2) flags.Add("ẨN SÂU");
                        }
                        catch { }

                        try { if ((bool)ws.ProtectContents) flags.Add("KHÓA"); } catch { }
                        try { int c = (int)ws.ChartObjects().Count; if (c > 0) flags.Add($"{c} chart"); } catch { }
                        try { int p = (int)ws.PivotTables().Count; if (p > 0) flags.Add($"{p} pivot"); } catch { }
                        try { int l = (int)ws.ListObjects.Count; if (l > 0) flags.Add($"{l} table"); } catch { }

                        sb.AppendLine($"- {sName}{(flags.Count > 0 ? $" ({string.Join(", ", flags)})" : string.Empty)}");
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int csCount = (int)wb.Charts.Count;
                if (csCount > 0)
                {
                    var names = new List<string>();
                    for (var i = 1; i <= Math.Min(15, csCount); i++)
                    {
                        ScriptKeepAlive.Pulse();
                        try { names.Add(Convert.ToString((object?)wb.Charts[i].Name) ?? $"Chart{i}"); } catch { }
                    }

                    if (names.Count > 0) sb.AppendLine($"Chart Sheet độc lập ({csCount}): {string.Join(", ", names)}");
                }
            }
            catch { }

            if (targetSheet is null)
            {
                try { targetSheet = wb.ActiveSheet; } catch { }
            }
        }

        if (targetSheet is not null)
        {
            string sName = Convert.ToString((object?)targetSheet.Name) ?? "Sheet1";
            sb.AppendLine($"Chi tiết sheet {sName}:");

            try
            {
                bool afMode = (bool)targetSheet.AutoFilterMode;
                bool fMode = false;
                try { fMode = (bool)targetSheet.FilterMode; } catch { }
                if (afMode || fMode)
                {
                    string afAddr = string.Empty;
                    try { afAddr = Convert.ToString((object?)targetSheet.AutoFilter.Range.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- AutoFilter: {(string.IsNullOrEmpty(afAddr) ? "Bật" : afAddr)}, FilterMode={fMode}");
                }
            }
            catch { }

            try
            {
                int ptCount = (int)targetSheet.PivotTables().Count;
                for (var p = 1; p <= Math.Min(10, ptCount); p++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic pt = targetSheet.PivotTables(p);
                    string ptName = Convert.ToString((object?)pt.Name) ?? $"Pivot{p}";
                    string ptAddr = string.Empty;
                    try { ptAddr = Convert.ToString((object?)pt.TableRange2.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- PivotTable: {ptName} ({ptAddr})");
                }
            }
            catch { }

            try
            {
                int loCount = (int)targetSheet.ListObjects.Count;
                for (var i = 1; i <= Math.Min(12, loCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic lo = targetSheet.ListObjects.Item(i);
                    string loName = Convert.ToString((object?)lo.Name) ?? $"Table{i}";
                    string loAddr = string.Empty;
                    try { loAddr = Convert.ToString((object?)lo.Range.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- ListObject: {loName} ({loAddr})");
                }
            }
            catch { }

            try
            {
                int cCount = (int)targetSheet.Comments.Count;
                for (var i = 1; i <= Math.Min(15, cCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic cm = targetSheet.Comments.Item(i);
                    string addr = Convert.ToString((object?)cm.Parent.Address[false, false]) ?? "?";
                    string text = (Convert.ToString((object?)cm.Text()) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                    sb.AppendLine($"- Note {addr}: {text}");
                }
            }
            catch { }

            try
            {
                int tcCount = (int)targetSheet.CommentsThreaded.Count;
                for (var i = 1; i <= Math.Min(15, tcCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic tc = targetSheet.CommentsThreaded.Item(i);
                    string addr = Convert.ToString((object?)tc.Parent.Address[false, false]) ?? "?";
                    string text = (Convert.ToString((object?)tc.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                    sb.AppendLine($"- ThreadedComment {addr}: {text}");
                }
            }
            catch { }

            try
            {
                int fcCount = (int)targetSheet.UsedRange.FormatConditions.Count;
                if (fcCount > 0) sb.AppendLine($"- Conditional Formatting: {fcCount} quy tắc");
            }
            catch { }

            try
            {
                int hlCount = (int)targetSheet.Hyperlinks.Count;
                if (hlCount > 0) sb.AppendLine($"- Hyperlinks: {hlCount} liên kết");
            }
            catch { }

            try
            {
                int shpCount = (int)targetSheet.Shapes.Count;
                if (shpCount > 0) sb.AppendLine($"- Shapes/Drawings: {shpCount} đối tượng");
            }
            catch { }
        }

        if (wb is not null)
        {
            try
            {
                int nmCount = (int)wb.Names.Count;
                var names = new List<string>();
                for (var i = 1; i <= nmCount && names.Count < 20; i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic nm = wb.Names.Item(i);
                    string nName = Convert.ToString((object?)nm.Name) ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(nName) &&
                        !nName.StartsWith("_OfficeAiPin_", StringComparison.OrdinalIgnoreCase) &&
                        !nName.StartsWith("_OfficeAiHL_", StringComparison.OrdinalIgnoreCase))
                    {
                        names.Add($"{nName}={Convert.ToString((object?)nm.RefersTo)}");
                    }
                }

                if (names.Count > 0)
                {
                    sb.AppendLine($"Named Ranges: {string.Join("; ", names)}");
                }
            }
            catch { }
        }

        return sb.ToString().Trim();
    }

    /// <summary>A cell whose VALUE is text starting with '=' (e.g. "=F5-E5"): Excel did not parse it as a formula.</summary>
    private static bool IsFormulaStoredAsText(object? value) =>
        value is string s && s.Length > 1 && s[0] == '=' && (char.IsLetter(s[1]) || s[1] is '(' or '-' or '+' or '$' || char.IsDigit(s[1]));

    private static bool IsEmptyCell(object? val)
    {
        if (val is null || val is DBNull)
        {
            return true;
        }

        return val is string s && string.IsNullOrWhiteSpace(s);
    }

    private static bool IsNumericValue(object? val)
    {
        if (TryGetExcelErrorCode(val) is not null)
        {
            return false;
        }

        return val is double or float or int or long or decimal or short;
    }

    internal static string FormatScalar(object? val)
    {
        if (val is null || val is DBNull)
        {
            return string.Empty;
        }

        var errorCode = TryGetExcelErrorCode(val);
        if (errorCode is not null)
        {
            return errorCode;
        }

        string text;
        if (val is DateTime dt)
        {
            text = dt.TimeOfDay == TimeSpan.Zero
                ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }
        else if (val is decimal m)
        {
            text = m.ToString("G29", CultureInfo.InvariantCulture);
        }
        else if (val is double d)
        {
            text = d.ToString("G15", CultureInfo.InvariantCulture);
        }
        else
        {
            text = Convert.ToString(val, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        return text.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ").Trim();
    }

    private static string SanitizeIdentifier(string raw, string fallback)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return fallback;
        }

        var normalized = raw.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        var lastUnderscore = false;

        foreach (var ch in normalized)
        {
            ScriptKeepAlive.Pulse();
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark)
            {
                continue;
            }

            var mapped = ch switch
            {
                'đ' => 'd',
                'Đ' => 'D',
                '+' => 'p',
                _ => ch
            };

            if ((mapped is >= 'a' and <= 'z') || (mapped is >= 'A' and <= 'Z') || (mapped is >= '0' and <= '9'))
            {
                sb.Append(char.ToLowerInvariant(mapped));
                lastUnderscore = false;
            }
            else if (!lastUnderscore && sb.Length > 0)
            {
                sb.Append('_');
                lastUnderscore = true;
            }
        }

        var result = sb.ToString().Trim('_');
        if (string.IsNullOrEmpty(result))
        {
            return fallback;
        }

        if (char.IsDigit(result[0]))
        {
            result = "c_" + result;
        }

        return result;
    }

    private static void BindCellValue(IntPtr stmt, int paramIndex, object? val, string sqlType)
    {
        if (val is null || val is DBNull)
        {
            NativeSqlite.BindNull(stmt, paramIndex);
            return;
        }

        var errorCode = TryGetExcelErrorCode(val);
        if (errorCode is not null)
        {
            if (sqlType == "REAL")
            {
                NativeSqlite.BindNull(stmt, paramIndex);
                return;
            }

            var errBytes = Encoding.UTF8.GetBytes(errorCode);
            NativeSqlite.BindText(stmt, paramIndex, errBytes, errBytes.Length, NativeSqlite.TransientDestructor);
            return;
        }

        if (sqlType == "REAL" && IsNumericValue(val))
        {
            NativeSqlite.BindDouble(stmt, paramIndex, Convert.ToDouble(val, CultureInfo.InvariantCulture));
            return;
        }

        var text = FormatScalar(val);
        var bytes = Encoding.UTF8.GetBytes(text);
        NativeSqlite.BindText(stmt, paramIndex, bytes, bytes.Length, NativeSqlite.TransientDestructor);
    }

    private static string ReadSqliteColumn(IntPtr stmt, int colIndex)
    {
        var type = NativeSqlite.ColumnType(stmt, colIndex);
        return type switch
        {
            NativeSqlite.SqliteNull => string.Empty,
            NativeSqlite.SqliteInteger => NativeSqlite.ColumnInt64(stmt, colIndex).ToString(CultureInfo.InvariantCulture),
            NativeSqlite.SqliteFloat => NativeSqlite.ColumnDouble(stmt, colIndex).ToString("G15", CultureInfo.InvariantCulture),
            _ => ReadColumnUtf8(stmt, colIndex)
        };
    }

    private static void ExecNonQuery(IntPtr db, string sql)
    {
        PrepareStatement(db, sql, out var stmt);
        try
        {
            var rc = NativeSqlite.Step(stmt);
            if (rc != NativeSqlite.SqliteDone && rc != NativeSqlite.SqliteOk)
            {
                throw new InvalidOperationException($"SQLite error ({rc}): {ReadError(db)}");
            }
        }
        finally
        {
            NativeSqlite.Finalize(stmt);
        }
    }

    private static void PrepareStatement(IntPtr db, string sql, out IntPtr stmt)
    {
        var bytes = ToUtf8Null(sql);
        var rc = NativeSqlite.PrepareV2(db, bytes, -1, out stmt, IntPtr.Zero);
        if (rc != NativeSqlite.SqliteOk || stmt == IntPtr.Zero)
        {
            throw new InvalidOperationException($"Lỗi cú pháp SQLite: {ReadError(db)}");
        }
    }

    private static byte[] ToUtf8Null(string value) => Encoding.UTF8.GetBytes(value + "\0");

    private static string ReadColumnUtf8(IntPtr stmt, int colIndex)
    {
        var ptr = NativeSqlite.ColumnText(stmt, colIndex);
        return ptr == IntPtr.Zero ? string.Empty : Marshal.PtrToStringUTF8(ptr) ?? string.Empty;
    }

    private static string ReadError(IntPtr db)
    {
        var ptr = NativeSqlite.ErrMsg(db);
        return ptr == IntPtr.Zero ? "Unknown SQLite error" : Marshal.PtrToStringUTF8(ptr) ?? "Unknown SQLite error";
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

    private static class NativeSqlite
    {
        internal const int SqliteOk = 0;
        internal const int SqliteRow = 100;
        internal const int SqliteDone = 101;
        internal const int SqliteInteger = 1;
        internal const int SqliteFloat = 2;
        internal const int SqliteNull = 5;
        internal static readonly IntPtr TransientDestructor = new(-1);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_open", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Open(byte[] filename, out IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_close", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Close(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_prepare_v2", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int PrepareV2(IntPtr db, byte[] sql, int nByte, out IntPtr stmt, IntPtr pzTail);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_reset", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Reset(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_clear_bindings", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ClearBindings(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_null", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindNull(IntPtr stmt, int index);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_int64", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindInt64(IntPtr stmt, int index, long val);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_double", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindDouble(IntPtr stmt, int index, double val);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindText(IntPtr stmt, int index, byte[] val, int n, IntPtr destructor);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_step", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Step(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_count", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ColumnCount(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_name", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ColumnName(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_type", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ColumnType(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_int64", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern long ColumnInt64(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_double", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern double ColumnDouble(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ColumnText(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_errmsg", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ErrMsg(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_finalize", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Finalize(IntPtr stmt);
    }
}
