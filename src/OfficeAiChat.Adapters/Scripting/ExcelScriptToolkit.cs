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

    private readonly dynamic _excelApp;
    private readonly Action<object>? _onBeforeRangeWrite;
    private readonly bool _isReadOnly;
    private readonly object? _workbook;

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
}
