using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Excel COM adapter running all Office Interop calls on the host STA UI thread.
/// Tracks pinned ranges, exposes worksheet context, highlights edited cells, and supports Undo.
/// </summary>
public sealed partial class ExcelAdapter : IOfficeAdapter
{
    private const int SoftYellowOleColor = 254 + (249 << 8) + (195 << 16); // #FEF9C3
    private const int XlColorIndexNone = -4142;
    private const int MaxCaptureCells = 8000;
    private const int MaxCaptureRows = 500;
    private const int MaxCaptureCols = 50;
    private const int MaxUndoRows = 200;
    private const int MaxUndoCols = 30;
    private const int MaxHighlightSnapshotCells = 2000;

    private sealed record UndoAreaSnapshot(
        string SheetName,
        int StartRow,
        int StartCol,
        int Rows,
        int Cols,
        object?[,] PrevFormulas);

    /// <summary>
    /// Undo entry: cell formulas captured before an edit, plus (for scripts) the sheet/chart identities that
    /// existed before and the post-script used area per sheet so newly written cells can be cleared.
    /// </summary>
    private sealed record UndoSnapshot(
        object Workbook,
        IReadOnlyList<UndoAreaSnapshot> Areas,
        HashSet<nint>? ExistingSheetIds = null,
        HashSet<nint>? ExistingChartIds = null,
        IReadOnlyList<UsedRect>? PreUsed = null,
        IReadOnlyList<UsedRect>? PostUsed = null,
        IReadOnlyList<FormatSnapshot>? Formats = null);

    private sealed record UsedRect(string SheetName, int Row1, int Col1, int Row2, int Col2);

    /// <summary>Full copy (values, formulas, formats, merges, validation) of a range kept in the hidden snapshot workbook.</summary>
    private sealed record FormatSnapshot(string SheetName, string SnapSheetName, string Address);

    /// <summary>How many script undo entries keep a full-format copy (older ones fall back to values/formulas).</summary>
    private const int MaxFormatSnapshots = 3;

    private object? _snapshotWorkbook;
    private readonly Queue<IReadOnlyList<FormatSnapshot>> _formatSnapshotOrder = new();

    private sealed record CellFillState(int Row, int Col, int ColorIndex, int Color);

    private sealed record HighlightSnapshot(
        object Workbook,
        string SheetName,
        string Address,
        IReadOnlyList<CellFillState>? OriginalFills);

    /// <summary>
    /// Pinned range bound to its own workbook and to a hidden workbook Name, so it survives row/column inserts
    /// and can never be written into a different workbook that happens to have the same sheet name.
    /// </summary>
    private sealed record PinTarget(object Workbook, string SheetName, string Address, string NameId);

    /// <summary>Max cells captured for a full pre-script snapshot (all sheets combined).</summary>
    /// <summary>
    /// Cells whose values/formulas are copied before every script (target sheet first). 200,000 cost ~0.35 s and the
    /// format copy below ~1 s per script on a 30-sheet workbook (B2); edits through xl.* are recorded exactly anyway,
    /// and a background file backup covers the rest.
    /// </summary>
    private const int MaxFullSnapshotCells = 100_000;

    /// <summary>Cells whose formats are copied (Range.Copy to a hidden workbook) before every script, target sheet first.</summary>
    private const int MaxFormatSnapshotCells = 40_000;

    private static readonly TimeSpan BackupInterval = TimeSpan.FromMinutes(10);
    private static readonly Dictionary<string, DateTime> LastBackupUtc = new(StringComparer.OrdinalIgnoreCase);

    private readonly dynamic _excelApp;
    private readonly Control _uiDispatcher;
    private readonly object? _boundWindow;
    private readonly Dictionary<string, PinTarget> _pinnedRanges = new();
    private readonly Stack<UndoSnapshot> _undoStack = new();

    /// <summary>Undo keeps the latest edits only: older snapshots (and the workbook references they hold) are dropped.</summary>
    private const int MaxUndoDepth = 20;

    private void PushUndo(UndoSnapshot snapshot)
    {
        _undoStack.Push(snapshot);
        if (_undoStack.Count <= MaxUndoDepth)
        {
            return;
        }

        var keep = _undoStack.Take(MaxUndoDepth).Reverse().ToList();
        _undoStack.Clear();
        foreach (var item in keep)
        {
            ScriptKeepAlive.Pulse();
            _undoStack.Push(item);
        }
    }
    private HighlightSnapshot? _lastHighlighted;

    /// <param name="boundWindow">
    /// The Excel Window that hosts this adapter's task pane. When given, every read/write targets that
    /// window's workbook/sheet/selection instead of whatever workbook happens to be active.
    /// </param>
    public ExcelAdapter(object excelApplication, Control uiDispatcher, object? boundWindow = null)
    {
        _excelApp = excelApplication ?? throw new ArgumentNullException(nameof(excelApplication));
        _uiDispatcher = uiDispatcher ?? throw new ArgumentNullException(nameof(uiDispatcher));
        _boundWindow = boundWindow;
    }

    public string? LinkedFolder { get; set; }

    public string? SandboxOutputFolder { get; set; }


    public OfficeAppType AppType => OfficeAppType.Excel;

    /// <summary>The workbook this adapter works on, or null when it is closed / none is open.</summary>
    private dynamic? TryGetWorkbook()
    {
        try
        {
            if (_boundWindow is not null)
            {
                return ((dynamic)_boundWindow).Parent;
            }

            return (int)_excelApp.Workbooks.Count == 0 ? null : _excelApp.ActiveWorkbook;
        }
        catch
        {
            return null;
        }
    }

    private dynamic GetActiveSheet(dynamic wb)
    {
        if (_boundWindow is not null)
        {
            try
            {
                return ((dynamic)_boundWindow).ActiveSheet;
            }
            catch
            {
                // Fall back to the workbook's own active sheet.
            }
        }

        return wb.ActiveSheet;
    }

    private dynamic GetSelection()
    {
        if (_boundWindow is not null)
        {
            try
            {
                return ((dynamic)_boundWindow).Selection;
            }
            catch
            {
                // Fall back to the application selection.
            }
        }

        return _excelApp.Selection;
    }

    private static bool IsSameComObject(object? a, object? b)
    {
        if (a is null || b is null)
        {
            return false;
        }

        if (ReferenceEquals(a, b))
        {
            return true;
        }

        try
        {
            return GetComIdentity(a) == GetComIdentity(b);
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Resolves a pin to its live range in its own workbook (following the hidden Name through row/column
    /// inserts). Returns null when the workbook was closed or is not the workbook this adapter works on.
    /// </summary>
    private (dynamic Workbook, dynamic Range, string SheetName, string Address)? ResolvePinnedRange(PinTarget pin)
    {
        dynamic wb = pin.Workbook;
        try
        {
            _ = Convert.ToString((object?)wb.Name); // throws if the workbook was closed
        }
        catch
        {
            return null;
        }

        var current = TryGetWorkbook();
        if (current is null || !IsSameComObject(pin.Workbook, (object)current))
        {
            return null;
        }

        try
        {
            dynamic range = wb.Names.Item(pin.NameId).RefersToRange;
            string sheetName = Convert.ToString((object?)range.Worksheet.Name) ?? pin.SheetName;
            string address = Convert.ToString((object?)range.Address[false, false]) ?? pin.Address;
            return (wb, range, sheetName, address);
        }
        catch
        {
            // Name missing (e.g. deleted by the user): fall back to the original sheet/address in the same workbook.
        }

        try
        {
            dynamic range = wb.Worksheets[pin.SheetName].Range[pin.Address];
            return (wb, range, pin.SheetName, pin.Address);
        }
        catch
        {
            return null;
        }
    }

    private static void TryDeletePinName(PinTarget pin)
    {
        try
        {
            ((dynamic)pin.Workbook).Names.Item(pin.NameId).Delete();
        }
        catch
        {
            // Workbook closed or name already removed.
        }
    }

    private static string BuildRefersTo(dynamic range, string sheetName)
    {
        var quotedSheet = "'" + sheetName.Replace("'", "''") + "'!";
        var parts = new List<string>();
        int areaCount = (int)range.Areas.Count;
        for (var a = 1; a <= areaCount; a++)
        {
            ScriptKeepAlive.Pulse();
            string areaAddr = Convert.ToString((object?)range.Areas[a].Address[true, true]) ?? string.Empty;
            if (!string.IsNullOrEmpty(areaAddr))
            {
                parts.Add(quotedSheet + areaAddr);
            }
        }

        return "=" + string.Join(",", parts);
    }

    public string GetActiveDocumentPath()
    {
        return InvokeOnUi(() =>
        {
            try
            {
                var wb = TryGetWorkbook();
                if (wb is null)
                {
                    return "unsaved://Excel";
                }

                string? fullName = Convert.ToString((object?)wb.FullName);
                string? path = Convert.ToString((object?)wb.Path);
                if (string.IsNullOrWhiteSpace(fullName))
                {
                    return "unsaved://Excel";
                }

                // Unsaved workbooks ("Book1") get a per-instance id so different blank workbooks never share history.
                return string.IsNullOrWhiteSpace(path) ? $"unsaved://Excel/{fullName}/{_instanceId}" : fullName;
            }
            catch
            {
                return "unsaved://Excel";
            }
        });
    }

    private readonly string _instanceId = Guid.NewGuid().ToString("N")[..8];

    public Task<bool> ReplacePinnedSelectionAsync(string pinId, string newText)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (!_pinnedRanges.TryGetValue(pinId, out var target) || ResolvePinnedRange(target) is not { } live)
                {
                    return false;
                }

                var normalized = newText.Trim();
                if (ContainsDangerousCellText(normalized))
                {
                    return false;
                }

                ClearLastHighlightInternal();

                dynamic wb = live.Workbook;
                dynamic range = live.Range;
                SaveUndoSnapshot(wb, live.SheetName, range);

                if (CountRangeCells(range) == 1)
                {
                    range.Value2 = normalized;
                }
                else
                {
                    dynamic writeTarget = (int)range.Areas.Count > 1 ? range.Areas[1] : range;
                    var rows = normalized.Replace("\r\n", "\n").Split('\n');
                    if (rows.Length == 1 && !rows[0].Contains('\t'))
                    {
                        writeTarget.Cells[1, 1].Value2 = rows[0];
                    }
                    else
                    {
                        var maxRows = Math.Min(rows.Length, (int)writeTarget.Rows.Count);
                        var maxCols = (int)writeTarget.Columns.Count;
                        object? merged = null;
                        try { merged = (object?)writeTarget.MergeCells; } catch { merged = null; }
                        if (merged is false)
                        {
                            // No merged cells: each run of rows with the same number of cells is one write
                            // (cell by cell, 1000×5 took ~13 s); cells a shorter row lacks stay as they were.
                            var cells = rows.Take(maxRows).Select(line => line.Split('\t')).ToArray();
                            for (var start = 0; start < maxRows;)
                            {
                                ScriptKeepAlive.Pulse();
                                var width = Math.Min(cells[start].Length, maxCols);
                                var end = start + 1;
                                while (end < maxRows && Math.Min(cells[end].Length, maxCols) == width) end++;
                                var block = new object?[end - start, width];
                                for (var r = start; r < end; r++)
                                {
                                    for (var c = 0; c < width; c++) block[r - start, c] = cells[r][c];
                                }

                                writeTarget.Cells[start + 1, 1].Resize[end - start, width].Value2 = block;
                                start = end;
                            }
                        }
                        else
                        for (var r = 0; r < maxRows; r++)
                        {
                            ScriptKeepAlive.Pulse();
                            var cols = rows[r].Split('\t');
                            var colCount = Math.Min(cols.Length, maxCols);
                            for (var c = 0; c < colCount; c++)
                            {
                                ScriptKeepAlive.Pulse();
                                dynamic cell = writeTarget.Cells[r + 1, c + 1];
                                if (!IsNonTopLeftMergedCell(cell))
                                {
                                    cell.Value2 = cols[c];
                                }
                            }
                        }
                    }
                }

                ApplySoftYellowHighlight(wb, range, live.SheetName, live.Address);
                _pinnedRanges.Remove(pinId);
                TryDeletePinName(target);
                return true;
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task<bool> InsertAfterPinnedOrCursorAsync(string? pinId, string newText)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                var wbOrNull = TryGetWorkbook();
                if (wbOrNull is null || ContainsDangerousCellText(newText.Trim()))
                {
                    return false;
                }

                dynamic wb = wbOrNull;
                ClearLastHighlightInternal();

                string sheetName;
                dynamic sheet;
                dynamic targetRange;
                if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.TryGetValue(pinId, out var target))
                {
                    if (ResolvePinnedRange(target) is not { } live)
                    {
                        return false;
                    }

                    sheetName = live.SheetName;
                    targetRange = live.Range;
                    sheet = targetRange.Worksheet;
                }
                else
                {
                    sheet = GetActiveSheet(wb);
                    sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
                    targetRange = GetSelection();
                }

                int areaCount = (int)targetRange.Areas.Count;
                dynamic lastArea = areaCount > 1 ? targetRange.Areas[areaCount] : targetRange;
                int afterRow = (int)lastArea.Row + (int)lastArea.Rows.Count;
                int startCol = (int)lastArea.Column;
                if (afterRow > (int)sheet.Rows.Count)
                {
                    return false;
                }

                dynamic dest = sheet.Cells[afterRow, startCol];
                string destAddr = Convert.ToString((object?)dest.Address[false, false]) ?? "A1";
                SaveUndoSnapshot(wb, sheetName, dest);

                dest.Value2 = newText.Trim();
                ApplySoftYellowHighlight(wb, dest, sheetName, destAddr);
                return true;
            }
            catch
            {
                return false;
            }
        }));
    }

    public Task ReleasePinAsync(string pinId)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            if (_pinnedRanges.Remove(pinId, out var pin))
            {
                TryDeletePinName(pin);
            }

            return true;
        }));
    }

    public Task<bool> ClearLastHighlightAsync()
    {
        return Task.FromResult(InvokeOnUi(ClearLastHighlightInternal));
    }

    public Task<bool> UndoLastActionAsync()
    {
        return Task.FromResult(InvokeOnUi(UndoLastActionInternal));
    }

    private static string GetColumnName(int columnIndex)
    {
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

    internal static string FormatCellValue(object? val, bool singleLine)
    {
        if (val is null || val is DBNull)
        {
            return string.Empty;
        }

        if (val is int errCode)
        {
            var err = errCode switch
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
            if (err is not null)
            {
                return err;
            }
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

        if (singleLine)
        {
            text = text.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ").Trim();
        }

        return text;
    }

    private static bool AreFormulaValuesEqual(object? a, object? b)
    {
        var strA = Convert.ToString(a, CultureInfo.InvariantCulture) ?? string.Empty;
        var strB = Convert.ToString(b, CultureInfo.InvariantCulture) ?? string.Empty;
        return string.Equals(strA, strB, StringComparison.Ordinal);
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

    private static long CountRangeCells(dynamic range)
    {
        try
        {
            int areaCount = (int)range.Areas.Count;
            long total = 0;
            for (var a = 1; a <= areaCount; a++)
            {
                ScriptKeepAlive.Pulse();
                dynamic area = range.Areas[a];
                total += (long)(int)area.Rows.Count * (int)area.Columns.Count;
            }

            return total;
        }
        catch
        {
            return 0;
        }
    }

    private T InvokeOnUi<T>(Func<T> action)
    {
        if (_uiDispatcher.IsHandleCreated)
        {
            return _uiDispatcher.InvokeRequired
                ? (T)_uiDispatcher.Invoke(action)
                : action();
        }

        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA && !_uiDispatcher.IsDisposed)
        {
            return action();
        }

        throw new InvalidOperationException("UI dispatcher chưa sẵn sàng để thực thi thao tác Excel COM trên STA thread.");
    }
}
