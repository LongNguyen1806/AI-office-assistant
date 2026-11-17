using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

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

    private sealed record UndoSnapshot(
        IReadOnlyList<UndoAreaSnapshot> Areas);

    private sealed record CellFillState(int Row, int Col, int ColorIndex, int Color);

    private sealed record HighlightSnapshot(
        string SheetName,
        string Address,
        IReadOnlyList<CellFillState>? OriginalFills);

    private readonly dynamic _excelApp;
    private readonly Control _uiDispatcher;
    private readonly Dictionary<string, (string SheetName, string Address)> _pinnedRanges = new();
    private readonly Stack<UndoSnapshot> _undoStack = new();
    private HighlightSnapshot? _lastHighlighted;

    public ExcelAdapter(object excelApplication, Control uiDispatcher)
    {
        _excelApp = excelApplication ?? throw new ArgumentNullException(nameof(excelApplication));
        _uiDispatcher = uiDispatcher ?? throw new ArgumentNullException(nameof(uiDispatcher));
    }

    public OfficeAppType AppType => OfficeAppType.Excel;

    public string GetActiveDocumentPath()
    {
        return InvokeOnUi(() =>
        {
            try
            {
                if ((int)_excelApp.Workbooks.Count == 0)
                {
                    return "unsaved://Excel";
                }

                string? fullName = Convert.ToString((object?)_excelApp.ActiveWorkbook.FullName);
                return string.IsNullOrWhiteSpace(fullName) ? "unsaved://Excel" : fullName;
            }
            catch
            {
                return "unsaved://Excel";
            }
        });
    }

    public Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if ((int)_excelApp.Workbooks.Count == 0)
                {
                    return string.Empty;
                }

                dynamic wb = _excelApp.ActiveWorkbook;
                dynamic sheet = _excelApp.ActiveSheet;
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
                        dynamic pinnedSheet = wb.Worksheets[pinned.SheetName];
                        dynamic firstCell = pinnedSheet.Range[pinned.Address].Cells[1, 1];
                        string? formula = Convert.ToString((object?)firstCell.Formula);
                        if (!string.IsNullOrWhiteSpace(formula) && formula.StartsWith('='))
                        {
                            sb.AppendLine($"Công thức ô đầu vùng ghim ({pinned.SheetName}!{pinned.Address}): {formula}");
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
                if ((int)_excelApp.Workbooks.Count == 0)
                {
                    return null;
                }

                dynamic sel = _excelApp.Selection;
                dynamic sheet = _excelApp.ActiveSheet;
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
                _pinnedRanges[pinId] = (sheetName, address);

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
                if ((int)_excelApp.Workbooks.Count == 0 || !_pinnedRanges.TryGetValue(pinId, out var target))
                {
                    return false;
                }

                ClearLastHighlightInternal();

                dynamic sheet = _excelApp.ActiveWorkbook.Worksheets[target.SheetName];
                dynamic range = sheet.Range[target.Address];
                SaveUndoSnapshot(target.SheetName, range);

                var normalized = newText.Trim();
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

                ApplySoftYellowHighlight(range, target.SheetName, target.Address);
                _pinnedRanges.Remove(pinId);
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
                if ((int)_excelApp.Workbooks.Count == 0)
                {
                    return false;
                }

                ClearLastHighlightInternal();

                string sheetName;
                dynamic sheet;
                dynamic targetRange;
                if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.TryGetValue(pinId, out var target))
                {
                    sheetName = target.SheetName;
                    sheet = _excelApp.ActiveWorkbook.Worksheets[sheetName];
                    targetRange = sheet.Range[target.Address];
                }
                else
                {
                    sheet = _excelApp.ActiveSheet;
                    sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
                    targetRange = _excelApp.Selection;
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
                SaveUndoSnapshot(sheetName, dest);

                dest.Value2 = newText.Trim();
                ApplySoftYellowHighlight(dest, sheetName, destAddr);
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
            _pinnedRanges.Remove(pinId);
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
            if ((int)_excelApp.Workbooks.Count == 0)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = _excelApp.ActiveWorkbook;
            var scriptUndoAreas = new List<UndoAreaSnapshot>();
            var snapshottedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var existingSheetIds = CaptureWorksheetIdentities(wb);
            var existingChartIds = CaptureChartIdentities(wb);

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

                if (isRangeTarget)
                {
                    TryCollectUndoAreas(sheetName, address, targetRange, snapshottedKeys, scriptUndoAreas);
                }

                var printLog = new StringBuilder();

                void HighlightFn(object target)
                {
                    ApplySoftYellowHighlight(target, sheetName, address);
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
                    selectionObj = _excelApp.Selection;
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, OnBeforeRangeWrite)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);

                if (scriptUndoAreas.Count > 0)
                {
                    _undoStack.Push(new UndoSnapshot(scriptUndoAreas));
                }

                if (!string.IsNullOrEmpty(pinId))
                {
                    _pinnedRanges.Remove(pinId);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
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
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(() =>
        {
            if ((int)_excelApp.Workbooks.Count == 0)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = _excelApp.ActiveWorkbook;
            try
            {
                var (_, _, targetRange, _) = ResolveTargetRange(wb, pinId);
                var printLog = new StringBuilder();

                object selectionObj;
                try
                {
                    selectionObj = _excelApp.Selection;
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, isReadOnly: true)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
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
        if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.TryGetValue(pinId, out var target))
        {
            try
            {
                dynamic pinnedSheet = wb.Worksheets[target.SheetName];
                return (target.SheetName, target.Address, pinnedSheet.Range[target.Address], true);
            }
            catch
            {
                // Pinned sheet/range may have been renamed or deleted; fall back cleanly.
            }
        }

        dynamic activeSheet = wb.ActiveSheet;
        string activeSheetName = Convert.ToString((object?)activeSheet.Name) ?? "Sheet1";
        try
        {
            dynamic sel = _excelApp.Selection;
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

    private void SaveUndoSnapshot(string sheetName, dynamic range)
    {
        var areaSnapshots = CaptureUndoAreas(sheetName, range);
        if (areaSnapshots.Count > 0)
        {
            _undoStack.Push(new UndoSnapshot(areaSnapshots));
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
            if ((int)_excelApp.Workbooks.Count == 0 || _undoStack.Count == 0)
            {
                return false;
            }

            ClearLastHighlightInternal();
            var snapshot = _undoStack.Pop();
            RestoreUndoAreas(_excelApp.ActiveWorkbook, snapshot.Areas);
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

    private void ApplySoftYellowHighlight(dynamic range, string fallbackSheetName, string fallbackAddress)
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
            _lastHighlighted = new HighlightSnapshot(hlSheet, hlAddr, fills);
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
            if ((int)_excelApp.Workbooks.Count == 0)
            {
                return false;
            }

            dynamic sheet = _excelApp.ActiveWorkbook.Worksheets[snapshot.SheetName];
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
