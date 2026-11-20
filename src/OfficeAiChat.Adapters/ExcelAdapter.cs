using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Excel COM adapter running all Office Interop calls on the host STA UI thread.
/// Tracks pinned ranges, exposes worksheet context, highlights edited cells, and supports Undo.
/// </summary>
public sealed class ExcelAdapter : IOfficeAdapter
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
    private const int MaxFullSnapshotCells = 200_000;

    private static readonly TimeSpan BackupInterval = TimeSpan.FromMinutes(10);
    private static readonly Dictionary<string, DateTime> LastBackupUtc = new(StringComparer.OrdinalIgnoreCase);

    private readonly dynamic _excelApp;
    private readonly Control _uiDispatcher;
    private readonly object? _boundWindow;
    private readonly Dictionary<string, PinTarget> _pinnedRanges = new();
    private readonly Stack<UndoSnapshot> _undoStack = new();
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

    public Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                var wbOrNull = TryGetWorkbook();
                if (wbOrNull is null)
                {
                    return string.Empty;
                }

                dynamic wb = wbOrNull;
                dynamic sheet = GetActiveSheet(wb);
                string wbName = Convert.ToString((object?)wb.Name) ?? "Workbook";
                string sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";

                var sb = new StringBuilder();
                sb.AppendLine($"Workbook: {wbName} | Sheet đang mở: {sheetName}");

                var sheetNames = new List<string>();
                try
                {
                    int wsCount = Math.Min(20, (int)wb.Worksheets.Count);
                    for (var s = 1; s <= wsCount; s++)
                    {
                        dynamic ws = wb.Worksheets[s];
                        string? n = Convert.ToString((object?)ws.Name);
                        if (!string.IsNullOrWhiteSpace(n))
                        {
                            try
                            {
                                dynamic wsUsed = ws.UsedRange;
                                int wsRows = (int)wsUsed.Rows.Count;
                                int wsCols = (int)wsUsed.Columns.Count;
                                sheetNames.Add($"{n} ({wsRows}x{wsCols})");
                            }
                            catch
                            {
                                sheetNames.Add(n);
                            }
                        }
                    }
                }
                catch { }

                if (sheetNames.Count > 0)
                {
                    sb.AppendLine($"Danh sách Sheet: {string.Join(", ", sheetNames)}");
                }

                dynamic used = sheet.UsedRange;
                int totalRows = (int)used.Rows.Count;
                int totalCols = (int)used.Columns.Count;
                int startRow = (int)used.Row;
                int startCol = (int)used.Column;
                string usedAddr = string.Empty;
                try { usedAddr = Convert.ToString((object?)used.Address[false, false]) ?? string.Empty; } catch { }
                sb.AppendLine($"UsedRange ({usedAddr}): {totalRows} hàng x {totalCols} cột (xem trước tối đa 15 hàng đầu):");

                int rows = Math.Min(15, totalRows);
                int cols = Math.Min(15, totalCols);
                if (rows > 0 && cols > 0)
                {
                    var preview = ReadRange2D(used, rows, cols, useFormula: false);
                    var colHeaders = Enumerable.Range(0, cols).Select(c => GetColumnName(startCol + c));
                    sb.AppendLine($"Cột: {string.Join(" | ", colHeaders)}");
                    for (var r = 0; r < rows; r++)
                    {
                        var rowVals = new List<string>(cols);
                        var hasAny = false;
                        for (var c = 0; c < cols; c++)
                        {
                            var text = FormatCellValue(preview[r, c], singleLine: true);
                            if (!string.IsNullOrWhiteSpace(text))
                            {
                                hasAny = true;
                            }

                            rowVals.Add(text);
                        }

                        if (hasAny)
                        {
                            sb.AppendLine($"Hàng {startRow + r}: {string.Join(" | ", rowVals)}");
                        }
                    }
                }

                if (!string.IsNullOrEmpty(activePinId) && _pinnedRanges.TryGetValue(activePinId, out var pinned))
                {
                    try
                    {
                        var resolved = ResolvePinnedRange(pinned);
                        if (resolved is { } live)
                        {
                            dynamic firstCell = live.Range.Cells[1, 1];
                            string? formula = Convert.ToString((object?)firstCell.Formula);
                            if (!string.IsNullOrWhiteSpace(formula) && formula.StartsWith('='))
                            {
                                sb.AppendLine($"Công thức ô đầu vùng ghim ({live.SheetName}!{live.Address}): {formula}");
                            }
                        }
                    }
                    catch { }
                }

                AppendSheetChartsContext(sb, sheet, sheetName);

                return sb.ToString().Trim();
            }
            catch
            {
                return string.Empty;
            }
        }));
    }

    private static void AppendSheetChartsContext(StringBuilder sb, dynamic sheet, string sheetName)
    {
        try
        {
            dynamic chartObjects = sheet.ChartObjects();
            int chartCount = (int)chartObjects.Count;
            if (chartCount <= 0)
            {
                return;
            }

            sb.AppendLine($"Biểu đồ trên sheet {sheetName} ({chartCount} biểu đồ):");
            var maxCharts = Math.Min(6, chartCount);
            for (var c = 1; c <= maxCharts; c++)
            {
                try
                {
                    dynamic co = sheet.ChartObjects(c);
                    dynamic chart = co.Chart;
                    string coName = Convert.ToString((object?)co.Name) ?? $"Chart {c}";
                    string title = string.Empty;
                    try
                    {
                        if ((bool)chart.HasTitle)
                        {
                            title = Convert.ToString((object?)chart.ChartTitle.Text) ?? string.Empty;
                        }
                    }
                    catch { }

                    int chartType = 0;
                    try { chartType = (int)chart.ChartType; } catch { }

                    var header = string.IsNullOrWhiteSpace(title)
                        ? $"- [Biểu đồ {c}] {coName} (ChartType={chartType})"
                        : $"- [Biểu đồ {c}] {coName} — Tiêu đề: \"{title.Replace("\r", " ").Replace("\n", " ").Trim()}\" (ChartType={chartType})";
                    sb.AppendLine(header);

                    dynamic seriesCol = chart.SeriesCollection();
                    int seriesCount = (int)seriesCol.Count;
                    var maxSeries = Math.Min(25, seriesCount);
                    for (var s = 1; s <= maxSeries; s++)
                    {
                        try
                        {
                            dynamic ser = chart.SeriesCollection(s);
                            string sName = Convert.ToString((object?)ser.Name) ?? $"Series {s}";
                            string sFormula = Convert.ToString((object?)ser.Formula) ?? string.Empty;
                            sb.AppendLine($"  * Series {s} ({sName}): {sFormula}");
                        }
                        catch { }
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    public Task<PinnedSelection?> CaptureCurrentSelectionAsync()
    {
        return Task.FromResult(InvokeOnUi<PinnedSelection?>(() =>
        {
            try
            {
                var wbOrNull = TryGetWorkbook();
                if (wbOrNull is null)
                {
                    return null;
                }

                dynamic wb = wbOrNull;
                dynamic sel = GetSelection();
                dynamic sheet = GetActiveSheet(wb);
                string sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
                string address = Convert.ToString((object?)sel.Address[false, false]) ?? "A1";

                int areaCount = (int)sel.Areas.Count;
                long totalCells = 0;
                int capturedCells = 0;
                int remainingBudget = MaxCaptureCells;
                bool truncated = false;
                int firstAreaRows = 0;
                int firstAreaCols = 0;
                var lines = new List<string>();

                for (var a = 1; a <= areaCount; a++)
                {
                    dynamic area = sel.Areas[a];
                    int areaRows = (int)area.Rows.Count;
                    int areaCols = (int)area.Columns.Count;
                    int startRow = (int)area.Row;
                    int startCol = (int)area.Column;
                    if (a == 1)
                    {
                        firstAreaRows = areaRows;
                        firstAreaCols = areaCols;
                    }

                    totalCells += (long)areaRows * areaCols;
                    if (remainingBudget <= 0)
                    {
                        truncated = true;
                        continue;
                    }

                    int readCols = Math.Min(areaCols, MaxCaptureCols);
                    int maxRowsForBudget = Math.Max(1, remainingBudget / Math.Max(1, readCols));
                    int readRows = Math.Min(areaRows, Math.Min(MaxCaptureRows, maxRowsForBudget));
                    if (readRows < areaRows || readCols < areaCols)
                    {
                        truncated = true;
                    }

                    var values = ReadRange2D(area, readRows, readCols, useFormula: false);
                    capturedCells += readRows * readCols;
                    remainingBudget -= readRows * readCols;

                    if (areaCount == 1 && areaRows == 1 && areaCols == 1)
                    {
                        var singleText = FormatCellValue(values[0, 0], singleLine: false);
                        if (!string.IsNullOrWhiteSpace(singleText))
                        {
                            lines.Add(singleText);
                        }
                    }
                    else if (readCols == 1)
                    {
                        var colName = GetColumnName(startCol);
                        for (var r = 0; r < readRows; r++)
                        {
                            var cellText = FormatCellValue(values[r, 0], singleLine: true);
                            if (!string.IsNullOrWhiteSpace(cellText))
                            {
                                lines.Add($"{colName}{startRow + r}: {cellText}");
                            }
                        }
                    }
                    else
                    {
                        string areaAddr = Convert.ToString((object?)area.Address[false, false]) ?? address;
                        var colHeaders = Enumerable.Range(0, readCols).Select(c => GetColumnName(startCol + c));
                        lines.Add($"[Vùng {areaAddr}] Cột: {string.Join(" | ", colHeaders)}");

                        for (var r = 0; r < readRows; r++)
                        {
                            var rowVals = new List<string>(readCols);
                            var hasAny = false;
                            for (var c = 0; c < readCols; c++)
                            {
                                var cellText = FormatCellValue(values[r, c], singleLine: true);
                                if (!string.IsNullOrWhiteSpace(cellText))
                                {
                                    hasAny = true;
                                }

                                rowVals.Add(cellText);
                            }

                            if (hasAny)
                            {
                                lines.Add($"Hàng {startRow + r}: {string.Join(" | ", rowVals)}");
                            }
                        }
                    }
                }

                if (lines.Count == 0)
                {
                    return null;
                }

                if (truncated)
                {
                    lines.Add($"... (đã hiển thị {capturedCells}/{totalCells} ô; vùng ghim đầy đủ là {sheetName}!{address}, có thể dùng <office_query> để đọc phần còn lại)");
                }

                var cleaned = string.Join(Environment.NewLine, lines).Trim();
                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    return null;
                }

                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                try
                {
                    // Hidden workbook Name tracks the cells through row/column inserts and deletes.
                    wb.Names.Add(pinId, BuildRefersTo(sel, sheetName), false);
                }
                catch
                {
                    // Protected workbook structure: fall back to sheet + address in this same workbook.
                }

                _pinnedRanges[pinId] = new PinTarget((object)wb, sheetName, address, pinId);

                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                var formatSummary = areaCount == 1
                    ? $"Excel {sheetName}!{address} ({firstAreaRows} hàng x {firstAreaCols} cột)"
                    : $"Excel {sheetName}!{address} ({areaCount} vùng chọn, {totalCells} ô)";
                return new PinnedSelection(pinId, OfficeAppType.Excel, cleaned, $"{sheetName}!{address}", words, formatSummary);
            }
            catch
            {
                return null;
            }
        }));
    }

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
                        for (var r = 0; r < maxRows; r++)
                        {
                            var cols = rows[r].Split('\t');
                            var colCount = Math.Min(cols.Length, maxCols);
                            for (var c = 0; c < colCount; c++)
                            {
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

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = wbOrNull;
            var scriptUndoAreas = new List<UndoAreaSnapshot>();
            var snapshottedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var existingSheetIds = CaptureWorksheetIdentities(wb);
            var existingChartIds = CaptureChartIdentities(wb);
            List<FormatSnapshot>? formatSnapshots = null;
            IReadOnlyList<UsedRect>? preUsed = null;

            bool origScreenUpdating = true;
            bool origEnableEvents = true;
            int origCalculation = -4105; // xlCalculationAutomatic
            try { origScreenUpdating = (bool)_excelApp.ScreenUpdating; } catch { }
            try { origEnableEvents = (bool)_excelApp.EnableEvents; } catch { }
            try { origCalculation = (int)_excelApp.Calculation; } catch { }

            try
            {
                var (sheetName, address, targetRange, isRangeTarget) = ResolveTargetRange(wb, pinId);
                ClearLastHighlightInternal();
                TryCreateSafeBackup(wb);

                // Full pre-script snapshot of used cells (within budget) so Undo also restores cells the script
                // wrote directly through COM, not only the target range and xl.* writes.
                preUsed = CaptureFullWorkbookSnapshot(wb, sheetName, scriptUndoAreas, snapshottedKeys);

                // Excel clears its own Ctrl+Z stack after any add-in edit, so also keep a full copy (incl. formats).
                formatSnapshots = CaptureFormatSnapshots(wb, preUsed);

                if (isRangeTarget)
                {
                    TryCollectUndoAreas(sheetName, address, targetRange, snapshottedKeys, scriptUndoAreas);
                }

                var printLog = new StringBuilder();

                void HighlightFn(object target)
                {
                    ApplySoftYellowHighlight(wb, target, sheetName, address);
                }

                void OnBeforeRangeWrite(object targetRangeObj)
                {
                    try
                    {
                        dynamic rng = targetRangeObj;
                        string wSheet = Convert.ToString((object?)rng.Worksheet.Name) ?? sheetName;
                        string wAddr = Convert.ToString((object?)rng.Address[false, false]) ?? string.Empty;
                        TryCollectUndoAreas(wSheet, wAddr, rng, snapshottedKeys, scriptUndoAreas);
                    }
                    catch { }
                }

                object selectionObj;
                try
                {
                    selectionObj = GetSelection();
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, OnBeforeRangeWrite, workbook: wb)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);

                var postUsed = preUsed is null ? null : CaptureUsedRects(wb, preUsed.Select(p => p.SheetName));
                _undoStack.Push(new UndoSnapshot(
                    wb,
                    scriptUndoAreas,
                    existingSheetIds,
                    existingChartIds,
                    preUsed,
                    postUsed,
                    formatSnapshots));
                RegisterFormatSnapshot(formatSnapshots);

                if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.Remove(pinId, out var usedPin))
                {
                    TryDeletePinName(usedPin);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                // Roll back exactly like Undo: first clear cells the script wrote outside the old used ranges.
                if (preUsed is not null)
                {
                    try
                    {
                        var postUsedOnFailure = CaptureUsedRects(wb, preUsed.Select(p => p.SheetName));
                        ClearGrownAreas(wb, preUsed, postUsedOnFailure);
                    }
                    catch { }
                }

                if (formatSnapshots is not null)
                {
                    RestoreFormatSnapshots(wb, formatSnapshots);
                    DeleteFormatSheets(formatSnapshots);
                }

                RollbackCreatedCharts(wb, existingChartIds);
                RollbackCreatedWorksheets(wb, existingSheetIds);
                if (scriptUndoAreas.Count > 0)
                {
                    try { RestoreUndoAreas(wb, scriptUndoAreas); } catch { }
                }

                var inner = ex.InnerException ?? ex;
                if (IsActiveSheetProtected(wb))
                {
                    return new ScriptExecutionResult(false, $"Sheet đang được khóa bảo vệ (Protect Sheet), không thể chỉnh sửa: {inner.Message}");
                }

                return new ScriptExecutionResult(false, $"{inner.GetType().Name}: {inner.Message}");
            }
            finally
            {
                try { _excelApp.ScreenUpdating = origScreenUpdating; } catch { }
                try { _excelApp.EnableEvents = origEnableEvents; } catch { }
                try { _excelApp.Calculation = origCalculation; } catch { }
            }
        }));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode, readOnlyQuery: true);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = wbOrNull;
            try
            {
                var (_, _, targetRange, _) = ResolveTargetRange(wb, pinId);
                var printLog = new StringBuilder();

                object selectionObj;
                try
                {
                    selectionObj = GetSelection();
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, isReadOnly: true, workbook: wb)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals, OfficeScriptRunner.QueryTimeBudget);
                var output = OfficeScriptRunner.FormatOutput(printLog, retVal, OfficeScriptRunner.DefaultQueryMaxOutputLength);
                return new ScriptExecutionResult(
                    true,
                    null,
                    string.IsNullOrEmpty(output) ? "(Script truy vấn hoàn tất nhưng không trả về nội dung nào.)" : output);
            }
            catch (Exception ex)
            {
                var inner = ex.InnerException ?? ex;
                return new ScriptExecutionResult(false, $"{inner.GetType().Name}: {inner.Message}");
            }
        }));
    }

    private (string SheetName, string Address, dynamic TargetRange, bool IsRangeTarget) ResolveTargetRange(object workbookObj, string? pinId)
    {
        dynamic wb = workbookObj;
        if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.TryGetValue(pinId, out var target)
            && ResolvePinnedRange(target) is { } live)
        {
            return (live.SheetName, live.Address, live.Range, true);
        }

        dynamic activeSheet = GetActiveSheet(wb);
        string activeSheetName = Convert.ToString((object?)activeSheet.Name) ?? "Sheet1";
        try
        {
            dynamic sel = GetSelection();
            string addr = Convert.ToString((object?)sel.Address[false, false]) ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(addr))
            {
                return (activeSheetName, addr, sel, true);
            }
        }
        catch
        {
            // Selection may be a Chart or Shape rather than a cell Range.
        }

        dynamic fallback = activeSheet.UsedRange;
        string fallbackAddr = "A1";
        try { fallbackAddr = Convert.ToString((object?)fallback.Address[false, false]) ?? "A1"; } catch { }
        return (activeSheetName, fallbackAddr, fallback, false);
    }

    /// <summary>
    /// Snapshots the UsedRange formulas of the target sheet first, then the other worksheets, while the
    /// total stays within <see cref="MaxFullSnapshotCells"/>. Returns the pre-script used rectangles, or null
    /// when even the target sheet is too large (Undo then falls back to target/xl snapshots + file backup).
    /// </summary>
    private static List<UsedRect>? CaptureFullWorkbookSnapshot(
        dynamic wb,
        string preferredSheet,
        List<UndoAreaSnapshot> areas,
        HashSet<string> snapshottedKeys)
    {
        var sheetNames = new List<string> { preferredSheet };
        try
        {
            int count = (int)wb.Worksheets.Count;
            for (var i = 1; i <= count; i++)
            {
                string name = Convert.ToString((object?)wb.Worksheets[i].Name) ?? string.Empty;
                if (!string.IsNullOrEmpty(name) && !sheetNames.Contains(name, StringComparer.OrdinalIgnoreCase))
                {
                    sheetNames.Add(name);
                }
            }
        }
        catch { }

        var rects = new List<UsedRect>();
        long budget = MaxFullSnapshotCells;
        foreach (var name in sheetNames)
        {
            try
            {
                dynamic used = wb.Worksheets[name].UsedRange;
                int rows = (int)used.Rows.Count;
                int cols = (int)used.Columns.Count;
                long cells = (long)rows * cols;
                if (cells > budget)
                {
                    continue;
                }

                int row1 = (int)used.Row;
                int col1 = (int)used.Column;
                var formulas = ReadRange2D(used, rows, cols, useFormula: true);
                areas.Add(new UndoAreaSnapshot(name, row1, col1, rows, cols, formulas));
                snapshottedKeys.Add($"{name}!*");
                rects.Add(new UsedRect(name, row1, col1, row1 + rows - 1, col1 + cols - 1));
                budget -= cells;
            }
            catch { }
        }

        return rects.Count == 0 ? null : rects;
    }

    private static List<UsedRect> CaptureUsedRects(dynamic wb, IEnumerable<string> sheetNames)
    {
        var rects = new List<UsedRect>();
        foreach (var name in sheetNames)
        {
            try
            {
                dynamic used = wb.Worksheets[name].UsedRange;
                int row1 = (int)used.Row;
                int col1 = (int)used.Column;
                rects.Add(new UsedRect(name, row1, col1, row1 + (int)used.Rows.Count - 1, col1 + (int)used.Columns.Count - 1));
            }
            catch { }
        }

        return rects;
    }

    /// <summary>
    /// Clears cells a script wrote outside the pre-script UsedRange (the area grown by the script),
    /// which the formula snapshot cannot restore on its own.
    /// </summary>
    private static void ClearGrownAreas(dynamic wb, IReadOnlyList<UsedRect> preUsed, IReadOnlyList<UsedRect> postUsed)
    {
        foreach (var post in postUsed)
        {
            var pre = preUsed.FirstOrDefault(p => string.Equals(p.SheetName, post.SheetName, StringComparison.OrdinalIgnoreCase));
            if (pre is null)
            {
                continue;
            }

            try
            {
                dynamic sheet = wb.Worksheets[post.SheetName];
                void ClearRect(int r1, int c1, int r2, int c2)
                {
                    if (r1 > r2 || c1 > c2)
                    {
                        return;
                    }

                    sheet.Range[sheet.Cells[r1, c1], sheet.Cells[r2, c2]].ClearContents();
                }

                ClearRect(post.Row1, post.Col1, Math.Min(post.Row2, pre.Row1 - 1), post.Col2);   // above
                ClearRect(Math.Max(post.Row1, pre.Row2 + 1), post.Col1, post.Row2, post.Col2);   // below
                var midTop = Math.Max(post.Row1, pre.Row1);
                var midBottom = Math.Min(post.Row2, pre.Row2);
                ClearRect(midTop, post.Col1, midBottom, Math.Min(post.Col2, pre.Col1 - 1));      // left
                ClearRect(midTop, Math.Max(post.Col1, pre.Col2 + 1), midBottom, post.Col2);      // right
            }
            catch { }
        }
    }

    /// <summary>
    /// Hidden, never-saved workbook that holds full range copies for Undo. Marked Saved so Excel never
    /// prompts for it on exit; it lives only in memory.
    /// </summary>
    private dynamic? EnsureSnapshotWorkbook(dynamic userWb)
    {
        if (_snapshotWorkbook is not null)
        {
            try
            {
                _ = Convert.ToString((object?)((dynamic)_snapshotWorkbook).Name);
                return _snapshotWorkbook;
            }
            catch
            {
                _snapshotWorkbook = null; // closed by the user
            }
        }

        try
        {
            dynamic snap = _excelApp.Workbooks.Add();
            try { snap.Windows[1].Visible = false; } catch { }
            snap.Saved = true;
            _snapshotWorkbook = snap;
            ReactivateUserWindow(userWb);
            return snap;
        }
        catch
        {
            return null;
        }
    }

    private void ReactivateUserWindow(dynamic userWb)
    {
        try
        {
            if (_boundWindow is not null)
            {
                ((dynamic)_boundWindow).Activate();
            }
            else
            {
                userWb.Activate();
            }
        }
        catch { }
    }

    /// <summary>Runs a range copy with alerts off and without dragging shapes/charts along (avoids duplicates).</summary>
    private void WithQuietCopy(Action action)
    {
        bool origAlerts = true;
        bool origCopyObjects = true;
        bool origScreen = true;
        try { origAlerts = (bool)_excelApp.DisplayAlerts; } catch { }
        try { origCopyObjects = (bool)_excelApp.CopyObjectsWithCells; } catch { }
        try { origScreen = (bool)_excelApp.ScreenUpdating; } catch { }
        try
        {
            try { _excelApp.DisplayAlerts = false; } catch { }
            try { _excelApp.CopyObjectsWithCells = false; } catch { }
            try { _excelApp.ScreenUpdating = false; } catch { }
            action();
        }
        finally
        {
            try { _excelApp.DisplayAlerts = origAlerts; } catch { }
            try { _excelApp.CopyObjectsWithCells = origCopyObjects; } catch { }
            try { _excelApp.ScreenUpdating = origScreen; } catch { }
        }
    }

    private List<FormatSnapshot>? CaptureFormatSnapshots(dynamic wb, IReadOnlyList<UsedRect>? preUsed)
    {
        if (preUsed is null || preUsed.Count == 0)
        {
            return null;
        }

        var result = new List<FormatSnapshot>();
        try
        {
            WithQuietCopy(() =>
            {
                var snapOrNull = EnsureSnapshotWorkbook(wb);
                if (snapOrNull is null)
                {
                    return;
                }

                dynamic snap = snapOrNull;
                foreach (var rect in preUsed)
                {
                    try
                    {
                        dynamic src = wb.Worksheets[rect.SheetName];
                        dynamic srcRange = src.Range[src.Cells[rect.Row1, rect.Col1], src.Cells[rect.Row2, rect.Col2]];
                        string address = Convert.ToString((object?)srcRange.Address[false, false]) ?? string.Empty;
                        dynamic dstSheet = snap.Worksheets.Add();
                        var snapSheetName = "u" + Guid.NewGuid().ToString("N")[..20];
                        dstSheet.Name = snapSheetName;
                        srcRange.Copy(dstSheet.Range[address]);
                        result.Add(new FormatSnapshot(rect.SheetName, snapSheetName, address));
                    }
                    catch { }
                }

                try { snap.Saved = true; } catch { }
                ReactivateUserWindow(wb);
            });
        }
        catch { }

        return result.Count == 0 ? null : result;
    }

    private void RestoreFormatSnapshots(dynamic wb, IReadOnlyList<FormatSnapshot> formats)
    {
        if (_snapshotWorkbook is null)
        {
            return;
        }

        WithQuietCopy(() =>
        {
            dynamic snap = _snapshotWorkbook;
            foreach (var f in formats)
            {
                try
                {
                    dynamic dest = wb.Worksheets[f.SheetName].Range[f.Address];
                    snap.Worksheets[f.SnapSheetName].Range[f.Address].Copy(dest);
                }
                catch { }
            }

            try { snap.Saved = true; } catch { }
        });
    }

    private void RegisterFormatSnapshot(IReadOnlyList<FormatSnapshot>? formats)
    {
        if (formats is null)
        {
            return;
        }

        _formatSnapshotOrder.Enqueue(formats);
        while (_formatSnapshotOrder.Count > MaxFormatSnapshots)
        {
            DeleteFormatSheets(_formatSnapshotOrder.Dequeue());
        }
    }

    private void DeleteFormatSheets(IReadOnlyList<FormatSnapshot> formats)
    {
        if (_snapshotWorkbook is null)
        {
            return;
        }

        WithQuietCopy(() =>
        {
            dynamic snap = _snapshotWorkbook;
            foreach (var f in formats)
            {
                try
                {
                    if ((int)snap.Worksheets.Count > 1)
                    {
                        snap.Worksheets[f.SnapSheetName].Delete();
                    }
                    else
                    {
                        snap.Worksheets[f.SnapSheetName].Cells.Clear();
                    }
                }
                catch { }
            }

            try { snap.Saved = true; } catch { }
        });
    }

    /// <summary>True if any line/tab-separated cell in the text is a formula reaching outside the workbook.</summary>
    private static bool ContainsDangerousCellText(string text)
    {
        foreach (var cell in text.Split(['\r', '\n', '\t'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (OfficeScriptSecurityValidator.ContainsDangerousFormula(cell))
            {
                return true;
            }
        }

        return false;
    }

    private void SaveUndoSnapshot(dynamic wb, string sheetName, dynamic range)
    {
        List<UndoAreaSnapshot> areaSnapshots = CaptureUndoAreas(sheetName, range);
        if (areaSnapshots.Count > 0)
        {
            _undoStack.Push(new UndoSnapshot((object)wb, areaSnapshots));
        }
    }

    private static List<UndoAreaSnapshot> CaptureUndoAreas(string sheetName, dynamic range)
    {
        int areaCount = (int)range.Areas.Count;
        var areaSnapshots = new List<UndoAreaSnapshot>(areaCount);
        for (var a = 1; a <= areaCount; a++)
        {
            dynamic area = range.Areas[a];
            int rows = Math.Min(MaxUndoRows, (int)area.Rows.Count);
            int cols = Math.Min(MaxUndoCols, (int)area.Columns.Count);
            if (rows <= 0 || cols <= 0)
            {
                continue;
            }

            int startRow = (int)area.Row;
            int startCol = (int)area.Column;
            var prevFormulas = ReadRange2D(area, rows, cols, useFormula: true);
            areaSnapshots.Add(new UndoAreaSnapshot(sheetName, startRow, startCol, rows, cols, prevFormulas));
        }

        return areaSnapshots;
    }

    private bool UndoLastActionInternal()
    {
        try
        {
            if (_undoStack.Count == 0)
            {
                return false;
            }

            ClearLastHighlightInternal();
            var snapshot = _undoStack.Pop();
            dynamic wb = snapshot.Workbook;
            try
            {
                _ = Convert.ToString((object?)wb.Name); // throws if the workbook was closed
            }
            catch
            {
                return false;
            }

            if (snapshot.PreUsed is not null && snapshot.PostUsed is not null)
            {
                ClearGrownAreas(wb, snapshot.PreUsed, snapshot.PostUsed);
            }

            // 1) full copy back (formats, merges, values) 2) exact formulas from the in-memory snapshot.
            if (snapshot.Formats is not null)
            {
                RestoreFormatSnapshots(wb, snapshot.Formats);
                DeleteFormatSheets(snapshot.Formats);
            }

            RestoreUndoAreas(wb, snapshot.Areas);
            if (snapshot.ExistingChartIds is not null)
            {
                RollbackCreatedCharts(wb, snapshot.ExistingChartIds);
            }

            if (snapshot.ExistingSheetIds is not null)
            {
                RollbackCreatedWorksheets(wb, snapshot.ExistingSheetIds);
            }

            return true;
        }
        catch
        {
            return false;
        }
    }

    private static void RestoreUndoAreas(dynamic wb, IReadOnlyList<UndoAreaSnapshot> areas)
    {
        for (var i = areas.Count - 1; i >= 0; i--)
        {
            var area = areas[i];
            dynamic sheet = wb.Worksheets[area.SheetName];
            dynamic sub = area.Rows == 1 && area.Cols == 1
                ? sheet.Cells[area.StartRow, area.StartCol]
                : sheet.Cells[area.StartRow, area.StartCol].Resize[area.Rows, area.Cols];
            var currentFormulas = ReadRange2D(sub, area.Rows, area.Cols, useFormula: true);

            for (var r = 0; r < area.Rows; r++)
            {
                for (var c = 0; c < area.Cols; c++)
                {
                    if (AreFormulaValuesEqual(currentFormulas[r, c], area.PrevFormulas[r, c]))
                    {
                        continue;
                    }

                    dynamic cell = sheet.Cells[area.StartRow + r, area.StartCol + c];
                    if (IsNonTopLeftMergedCell(cell))
                    {
                        continue;
                    }

                    cell.Formula = area.PrevFormulas[r, c] ?? string.Empty;
                }
            }
        }
    }

    private void ApplySoftYellowHighlight(object wb, dynamic range, string fallbackSheetName, string fallbackAddress)
    {
        try
        {
            long cellCount = CountRangeCells(range);
            if (cellCount <= 0 || cellCount > MaxHighlightSnapshotCells)
            {
                return;
            }

            string hlSheet = Convert.ToString((object?)range.Worksheet.Name) ?? fallbackSheetName;
            string hlAddr = Convert.ToString((object?)range.Address[false, false]) ?? fallbackAddress;

            var fills = new List<CellFillState>((int)cellCount);
            int areaCount = (int)range.Areas.Count;
            for (var a = 1; a <= areaCount; a++)
            {
                dynamic area = range.Areas[a];
                int startRow = (int)area.Row;
                int startCol = (int)area.Column;
                int areaRows = (int)area.Rows.Count;
                int areaCols = (int)area.Columns.Count;

                for (var r = 0; r < areaRows; r++)
                {
                    for (var c = 0; c < areaCols; c++)
                    {
                        dynamic cell = area.Cells[r + 1, c + 1];
                        int colorIndex = Convert.ToInt32((object?)cell.Interior.ColorIndex, CultureInfo.InvariantCulture);
                        int color = colorIndex == XlColorIndexNone
                            ? 0
                            : Convert.ToInt32((object?)cell.Interior.Color, CultureInfo.InvariantCulture);
                        fills.Add(new CellFillState(startRow + r, startCol + c, colorIndex, color));
                    }
                }
            }

            range.Interior.Color = SoftYellowOleColor;
            _lastHighlighted = new HighlightSnapshot(wb, hlSheet, hlAddr, fills);
        }
        catch
        {
            // Ignore highlight errors on protected sheets or non-cell selections.
        }
    }

    private bool ClearLastHighlightInternal()
    {
        if (_lastHighlighted is null)
        {
            return false;
        }

        var snapshot = _lastHighlighted;
        _lastHighlighted = null;

        try
        {
            dynamic sheet = ((dynamic)snapshot.Workbook).Worksheets[snapshot.SheetName];
            if (snapshot.OriginalFills is { Count: > 0 })
            {
                foreach (var fill in snapshot.OriginalFills)
                {
                    dynamic cell = sheet.Cells[fill.Row, fill.Col];
                    if (fill.ColorIndex == XlColorIndexNone)
                    {
                        cell.Interior.ColorIndex = XlColorIndexNone;
                    }
                    else
                    {
                        cell.Interior.Color = fill.Color;
                    }
                }
            }
            else
            {
                sheet.Range[snapshot.Address].Interior.ColorIndex = XlColorIndexNone;
            }

            return true;
        }
        catch
        {
            return false;
        }
    }

    private static object?[,] ReadRange2D(dynamic area, int rows, int cols, bool useFormula)
    {
        var result = new object?[rows, cols];
        dynamic targetArea = (int)area.Areas.Count > 1 ? area.Areas[1] : area;
        dynamic sub = rows == 1 && cols == 1 ? targetArea.Cells[1, 1] : targetArea.Resize[rows, cols];
        object? raw = useFormula ? (object?)sub.Formula : (object?)sub.Value2;

        if (raw is Array matrix && matrix.Rank == 2)
        {
            int rLo = matrix.GetLowerBound(0);
            int cLo = matrix.GetLowerBound(1);
            int rCount = Math.Min(rows, matrix.GetLength(0));
            int cCount = Math.Min(cols, matrix.GetLength(1));
            for (var r = 0; r < rCount; r++)
            {
                for (var c = 0; c < cCount; c++)
                {
                    result[r, c] = matrix.GetValue(rLo + r, cLo + c);
                }
            }
        }
        else
        {
            result[0, 0] = raw;
        }

        return result;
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

    private static string FormatCellValue(object? val, bool singleLine)
    {
        if (val is null || val is DBNull)
        {
            return string.Empty;
        }

        var text = val is double d
            ? d.ToString("G15", CultureInfo.InvariantCulture)
            : Convert.ToString(val, CultureInfo.InvariantCulture) ?? string.Empty;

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

    private static void TryCollectUndoAreas(
        string sheetName,
        string address,
        dynamic range,
        HashSet<string> snapshottedKeys,
        List<UndoAreaSnapshot> targetAreas)
    {
        try
        {
            var key = $"{sheetName}!{address}";
            if (!string.IsNullOrWhiteSpace(address) && !snapshottedKeys.Add(key))
            {
                return;
            }

            targetAreas.AddRange(CaptureUndoAreas(sheetName, range));
        }
        catch { }
    }

    private static nint GetComIdentity(object comObj)
    {
        var ptr = Marshal.GetIUnknownForObject(comObj);
        Marshal.Release(ptr);
        return ptr;
    }

    private static HashSet<nint> CaptureWorksheetIdentities(dynamic wb)
    {
        var ids = new HashSet<nint>();
        try
        {
            int count = (int)wb.Worksheets.Count;
            for (var i = 1; i <= count; i++)
            {
                ids.Add(GetComIdentity((object)wb.Worksheets[i]));
            }
        }
        catch { }

        return ids;
    }

    private static HashSet<nint> CaptureChartIdentities(dynamic wb)
    {
        var ids = new HashSet<nint>();
        try
        {
            int wsCount = (int)wb.Worksheets.Count;
            for (var s = 1; s <= wsCount; s++)
            {
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int cCount = (int)charts.Count;
                    for (var c = 1; c <= cCount; c++)
                    {
                        ids.Add(GetComIdentity((object)ws.ChartObjects(c)));
                    }
                }
                catch { }
            }
        }
        catch { }

        return ids;
    }

    private static void RollbackCreatedCharts(dynamic wb, HashSet<nint> existingChartIds)
    {
        if (existingChartIds.Count == 0)
        {
            return;
        }

        try
        {
            int wsCount = (int)wb.Worksheets.Count;
            for (var s = 1; s <= wsCount; s++)
            {
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int count = (int)charts.Count;
                    for (var c = count; c >= 1; c--)
                    {
                        dynamic co = ws.ChartObjects(c);
                        if (!existingChartIds.Contains(GetComIdentity((object)co)))
                        {
                            co.Delete();
                        }
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private void RollbackCreatedWorksheets(dynamic wb, HashSet<nint> existingSheetIds)
    {
        if (existingSheetIds.Count == 0)
        {
            return;
        }

        bool origAlerts = true;
        try
        {
            origAlerts = (bool)_excelApp.DisplayAlerts;
            _excelApp.DisplayAlerts = false;
            int count = (int)wb.Worksheets.Count;
            for (var s = count; s >= 1; s--)
            {
                if ((int)wb.Worksheets.Count <= 1)
                {
                    break;
                }

                dynamic ws = wb.Worksheets[s];
                if (!existingSheetIds.Contains(GetComIdentity((object)ws)))
                {
                    ws.Delete();
                }
            }
        }
        catch { }
        finally
        {
            try { _excelApp.DisplayAlerts = origAlerts; } catch { }
        }
    }

    private static bool IsActiveSheetProtected(dynamic wb)
    {
        try
        {
            return (bool)wb.ActiveSheet.ProtectContents;
        }
        catch
        {
            return false;
        }
    }

    private static void TryCreateSafeBackup(dynamic wb)
    {
        try
        {
            string? fullName = Convert.ToString((object?)wb.FullName);
            string? path = Convert.ToString((object?)wb.Path);
            if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(fullName) || !File.Exists(fullName))
            {
                return;
            }

            var info = new FileInfo(fullName);
            if (info.Length > 50L * 1024 * 1024)
            {
                return;
            }

            // SaveCopyAs blocks the Office UI thread; one backup per workbook every few minutes is enough.
            lock (LastBackupUtc)
            {
                if (LastBackupUtc.TryGetValue(fullName, out var last) && DateTime.UtcNow - last < BackupInterval)
                {
                    return;
                }

                LastBackupUtc[fullName] = DateTime.UtcNow;
            }

            var backupDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAiChat",
                "backups");
            Directory.CreateDirectory(backupDir);

            var ext = Path.GetExtension(fullName);
            var stem = Path.GetFileNameWithoutExtension(fullName);
            var backupPath = Path.Combine(backupDir, $"{stem}_{DateTime.Now:yyyyMMdd_HHmmss_fff}{ext}");
            wb.SaveCopyAs(backupPath);

            var oldBackups = new DirectoryInfo(backupDir)
                .GetFiles($"{stem}_*{ext}")
                .OrderByDescending(f => f.CreationTimeUtc)
                .Skip(5)
                .ToList();
            foreach (var oldFile in oldBackups)
            {
                try { oldFile.Delete(); } catch { }
            }
        }
        catch
        {
            // Never block script execution if backup directory is unavailable.
        }
    }
}
