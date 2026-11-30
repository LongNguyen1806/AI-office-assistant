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
                    int wsCount = Math.Min(30, (int)wb.Worksheets.Count);
                    for (var s = 1; s <= wsCount; s++)
                    {
                        ScriptKeepAlive.Pulse();
                        dynamic ws = wb.Worksheets[s];
                        string? n = Convert.ToString((object?)ws.Name);
                        if (!string.IsNullOrWhiteSpace(n))
                        {
                            var tags = new List<string>();
                            try
                            {
                                dynamic wsUsed = ws.UsedRange;
                                int wsRows = (int)wsUsed.Rows.Count;
                                int wsCols = (int)wsUsed.Columns.Count;
                                tags.Add($"{wsRows}x{wsCols}");
                            }
                            catch { }

                            try
                            {
                                int vis = (int)ws.Visible;
                                if (vis == 0) tags.Add("ẨN");
                                else if (vis == 2) tags.Add("ẨN SÂU");
                            }
                            catch { }

                            try { if ((bool)ws.ProtectContents) tags.Add("KHÓA"); } catch { }
                            try
                            {
                                int chCnt = (int)ws.ChartObjects().Count;
                                if (chCnt > 0) tags.Add($"{chCnt} biểu đồ");
                            }
                            catch { }

                            sheetNames.Add(tags.Count > 0 ? $"{n} ({string.Join(", ", tags)})" : n);
                        }
                    }
                }
                catch { }

                if (sheetNames.Count > 0)
                {
                    sb.AppendLine($"Danh sách Sheet: {string.Join(", ", sheetNames)}");
                }

                try
                {
                    int chartSheetCount = (int)wb.Charts.Count;
                    if (chartSheetCount > 0)
                    {
                        var csNames = new List<string>();
                        for (var cs = 1; cs <= Math.Min(10, chartSheetCount); cs++)
                        {
                            ScriptKeepAlive.Pulse();
                            try
                            {
                                dynamic chSheet = wb.Charts[cs];
                                string csName = Convert.ToString((object?)chSheet.Name) ?? $"Chart{cs}";
                                csNames.Add(csName);
                            }
                            catch { }
                        }

                        if (csNames.Count > 0)
                        {
                            sb.AppendLine($"Chart Sheet độc lập ({chartSheetCount}): {string.Join(", ", csNames)}");
                        }
                    }
                }
                catch { }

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
                        ScriptKeepAlive.Pulse();
                        var rowVals = new List<string>(cols);
                        var hasAny = false;
                        for (var c = 0; c < cols; c++)
                        {
                            ScriptKeepAlive.Pulse();
                            var text = FormatCellValue(preview[r, c], singleLine: true);
                            if (!string.IsNullOrWhiteSpace(text))
                            {
                                hasAny = true;
                            }

                            rowVals.Add(text);
                        }

                        if (hasAny)
                        {
                            var rowHidden = false;
                            try { rowHidden = (bool)sheet.Rows[startRow + r].Hidden; } catch { }
                            sb.AppendLine($"Hàng {startRow + r}{(rowHidden ? " [ẨN]" : string.Empty)}: {string.Join(" | ", rowVals)}");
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

                AppendSheetStructureContext(sb, (object)wb, (object)sheet, sheetName);
                AppendSheetChartsContext(sb, sheet, sheetName);
                AppendSheetVisualsContext(sb, sheet, sheetName);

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
                ScriptKeepAlive.Pulse();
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
                        ScriptKeepAlive.Pulse();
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

                string? address = null;
                try
                {
                    address = Convert.ToString((object?)sel.Address[false, false]);
                }
                catch
                {
                    address = null;
                }

                if (string.IsNullOrWhiteSpace(address))
                {
                    return CaptureNonRangeSelectionOnUi(wb, sheet, sheetName, sel);
                }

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
                    ScriptKeepAlive.Pulse();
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
                            ScriptKeepAlive.Pulse();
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
                            ScriptKeepAlive.Pulse();
                            var rowVals = new List<string>(readCols);
                            var hasAny = false;
                            for (var c = 0; c < readCols; c++)
                            {
                                ScriptKeepAlive.Pulse();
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

                string? structuredFormulas = null;
                if (areaCount == 1 && totalCells > 0 && totalCells <= 250)
                {
                    try
                    {
                        dynamic area1 = sel.Areas[1];
                        int fStartRow = (int)area1.Row;
                        int fStartCol = (int)area1.Column;
                        var fGrid = ReadRange2D(area1, firstAreaRows, firstAreaCols, useFormula: true);
                        var fLines = new List<string>();
                        for (var r = 0; r < firstAreaRows && fLines.Count < 40; r++)
                        {
                            ScriptKeepAlive.Pulse();
                            for (var c = 0; c < firstAreaCols && fLines.Count < 40; c++)
                            {
                                ScriptKeepAlive.Pulse();
                                var fText = Convert.ToString(fGrid[r, c], CultureInfo.InvariantCulture);
                                if (!string.IsNullOrWhiteSpace(fText) && fText.StartsWith('='))
                                {
                                    fLines.Add($"{GetColumnName(fStartCol + c)}{fStartRow + r}: {fText}");
                                }
                            }
                        }

                        if (fLines.Count > 0)
                        {
                            structuredFormulas = "Công thức trong vùng ghim:\n" + string.Join(Environment.NewLine, fLines);
                        }
                    }
                    catch { }
                }

                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                var formatSummary = areaCount == 1
                    ? $"Excel {sheetName}!{address} ({firstAreaRows} hàng x {firstAreaCols} cột)"
                    : $"Excel {sheetName}!{address} ({areaCount} vùng chọn, {totalCells} ô)";
                return new PinnedSelection(pinId, OfficeAppType.Excel, cleaned, $"{sheetName}!{address}", words, formatSummary, structuredFormulas);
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

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeScriptAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(ScriptKeepAlive.GuardUserInput(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = wbOrNull;
            var scriptUndoAreas = new List<UndoAreaSnapshot>();
            var snapshottedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var undoSkippedSheets = new List<string>();
            var totalClock = System.Diagnostics.Stopwatch.StartNew();
            var existingSheetIds = CaptureWorksheetIdentities(wb);
            var existingChartIds = CaptureChartIdentities(wb);
            var msIdentities = totalClock.ElapsedMilliseconds;
            List<FormatSnapshot>? formatSnapshots = null;
            IReadOnlyList<UsedRect>? preUsed = null;
            List<SheetGuard>? guards = null;
            OfficeScriptGlobals? globalsRef = null;
            IReadOnlyCollection<string> namesBefore = [];
            bool restoreSaved = false;
            bool savedBefore = false;
            try { savedBefore = (bool)((dynamic)wb).Saved; } catch { }

            bool origScreenUpdating = true;
            bool origEnableEvents = true;
            int origCalculation = -4105; // xlCalculationAutomatic
            try { origScreenUpdating = (bool)_excelApp.ScreenUpdating; } catch { }
            try { origEnableEvents = (bool)_excelApp.EnableEvents; } catch { }
            try { origCalculation = (int)_excelApp.Calculation; } catch { }

            try
            {
                var fixedClock = System.Diagnostics.Stopwatch.StartNew();
                var (sheetName, address, targetRange, isRangeTarget) = ResolveTargetRange(wb, pinId);
                ClearLastHighlightInternal();
                var msPrepare = fixedClock.ElapsedMilliseconds;
                TryCreateSafeBackup(wb);
                var msBackup = fixedClock.ElapsedMilliseconds;

                // Full pre-script snapshot of used cells (within budget) so Undo also restores cells the script
                // wrote directly through COM, not only the target range and xl.* writes.
                preUsed = CaptureFullWorkbookSnapshot(wb, sheetName, scriptUndoAreas, snapshottedKeys, undoSkippedSheets);
                var msSnapshot = fixedClock.ElapsedMilliseconds;

                // Excel clears its own Ctrl+Z stack after any add-in edit, so also keep a full copy (incl. formats).
                formatSnapshots = CaptureFormatSnapshots(wb, preUsed, sheetName);
                var msFormats = fixedClock.ElapsedMilliseconds;
                OfficeAiChat.Core.Performance.PerfLog.Record("ScriptPrepare", "Excel", msFormats, 500, counts: new Dictionary<string, long>
                {
                    ["msPrepare"] = msPrepare,
                    ["msBackup"] = msBackup - msPrepare,
                    ["msSnapshot"] = msSnapshot - msBackup,
                    ["msFormats"] = msFormats - msSnapshot,
                    ["snapshotCells"] = scriptUndoAreas.Sum(a => (long)a.Rows * a.Cols),
                });

                if (isRangeTarget)
                {
                    TryCollectUndoAreas(sheetName, address, targetRange, snapshottedKeys, scriptUndoAreas);
                }

                // Original data may only change with the user's approval: Excel itself stops the script there.
                var guardClock = System.Diagnostics.Stopwatch.StartNew();
                namesBefore = SheetNames(wb);
                guards = GuardOriginalSheets(wb);
                OfficeAiChat.Core.Performance.PerfLog.Record("OriginalGuard", "Excel", guardClock.ElapsedMilliseconds, 200, counts: new Dictionary<string, long>
                {
                    ["sheets"] = guards.Count(g => g.Protected),
                });

                // Our own preparation (backup, snapshots, protection) must not leave a saved workbook "unsaved".
                if (savedBefore)
                {
                    try { ((dynamic)wb).Saved = true; } catch { }
                }

                var printLog = new StringBuilder();

                void HighlightFn(object target)
                {
                    ApplySoftYellowHighlight(wb, target, sheetName, address);
                }

                void OnBeforeRangeWrite(object targetRangeObj)
                {
                    if (globalsRef is not null)
                    {
                        globalsRef.__ai_guard.LastTarget = targetRangeObj; // xl.* writes are traced like script writes
                    }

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
                    SandboxFolder = SandboxOutputFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, OnBeforeRangeWrite, workbook: wb),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };
                globalsRef = globals;
                globals.__ai_guard.BeforeComAction = SheetActionGuard(guards);

                var msBeforeRun = totalClock.ElapsedMilliseconds;
                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
                var msAfterRun = totalClock.ElapsedMilliseconds;

                bool scriptChanged = true;
                try { scriptChanged = !(bool)((dynamic)wb).Saved; } catch { }
                var ranGuards = guards.ToList();
                UnguardSheets(guards);
                RememberOwnedData(wb, namesBefore, ranGuards);

                var postUsed = preUsed is null ? null : CaptureUsedRects(wb, preUsed.Select(p => p.SheetName));
                PushUndo(new UndoSnapshot(
                    wb,
                    scriptUndoAreas,
                    existingSheetIds,
                    existingChartIds,
                    preUsed,
                    postUsed,
                    formatSnapshots));
                RegisterFormatSnapshot(formatSnapshots);
                OfficeAiChat.Core.Performance.PerfLog.Record("ScriptRun", "Excel", totalClock.ElapsedMilliseconds, 700, counts: new Dictionary<string, long>
                {
                    ["msIdentities"] = msIdentities,
                    ["msPrepareTotal"] = msBeforeRun - msIdentities,
                    ["msScript"] = msAfterRun - msBeforeRun,
                    ["msAfter"] = totalClock.ElapsedMilliseconds - msAfterRun,
                });

                if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.Remove(pinId, out var usedPin))
                {
                    TryDeletePinName(usedPin);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                if (undoSkippedSheets.Count > 0)
                {
                    // Tell the agent (and through it the user) that Undo cannot fully restore these sheets.
                    var warning = $"⚠ Hoàn tác không khôi phục được toàn bộ các sheet quá lớn: {string.Join(", ", undoSkippedSheets)}. " +
                                  "Chỉ vùng script ghi qua xl.* và vùng ghim được lưu để hoàn tác; bản sao lưu file nằm trong %LOCALAPPDATA%\\OfficeAiChat\\backups.";
                    output = string.IsNullOrEmpty(output) ? warning : output + "\n" + warning;
                }

                restoreSaved = savedBefore && !scriptChanged;

                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                // Protection off first: the rollback below writes to the original cells.
                var ranGuards = guards?.ToList() ?? [];
                UnguardSheets(guards);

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

                restoreSaved = savedBefore; // rolled back: the workbook is as it was

                var inner = ex.InnerException ?? ex;
                var failure = OfficeScriptRunner.DescribeFailure(ex, csharpCode);
                if (TryRecordOriginalDataHit(ranGuards, ex, globalsRef?.__ai_guard.LastTarget, failure))
                {
                    return new ScriptExecutionResult(false,
                        $"Cần người dùng duyệt: script sửa vào dữ liệu gốc ({failure}). Tài liệu chưa bị thay đổi.");
                }

                if (IsActiveSheetProtected(wb))
                {
                    return new ScriptExecutionResult(false, $"Sheet đang được khóa bảo vệ (Protect Sheet), không thể chỉnh sửa: {inner.Message}");
                }

                return new ScriptExecutionResult(false, failure);
            }
            finally
            {
                UnguardSheets(guards);
                try { _excelApp.ScreenUpdating = origScreenUpdating; } catch { }
                try { _excelApp.EnableEvents = origEnableEvents; } catch { }
                try { _excelApp.Calculation = origCalculation; } catch { }

                // Last: restoring Calculation etc. marks the workbook dirty; a run that changed nothing leaves it saved.
                if (restoreSaved)
                {
                    try { ((dynamic)wb).Saved = true; } catch { }
                }
            }
        })));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeQueryAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode, readOnlyQuery: true);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(ScriptKeepAlive.GuardUserInput(() =>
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
                    SandboxFolder = SandboxOutputFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, isReadOnly: true, workbook: wb),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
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
                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
        })));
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
        HashSet<string> snapshottedKeys,
        List<string>? skippedSheets = null)
    {
        var sheetNames = new List<string> { preferredSheet };
        try
        {
            int count = (int)wb.Worksheets.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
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
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic used = wb.Worksheets[name].UsedRange;
                int rows = (int)used.Rows.Count;
                int cols = (int)used.Columns.Count;
                long cells = (long)rows * cols;
                if (cells > budget)
                {
                    skippedSheets?.Add($"{name} ({cells:N0} ô)");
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
            ScriptKeepAlive.Pulse();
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
            ScriptKeepAlive.Pulse();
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

    /// <summary>Formats of the sheet being edited (other sheets get their values/formulas back on Undo).</summary>
    private List<FormatSnapshot>? CaptureFormatSnapshots(dynamic wb, IReadOnlyList<UsedRect>? allUsed, string targetSheet)
    {
        var preUsed = allUsed?.Where(r => string.Equals(r.SheetName, targetSheet, StringComparison.OrdinalIgnoreCase)).ToList();
        if (preUsed is null || preUsed.Count == 0)
        {
            return null;
        }

        // Nothing fits the format budget: do not even create the hidden snapshot workbook (~0.5 s the first time).
        if (!preUsed.Any(r => (long)(r.Row2 - r.Row1 + 1) * (r.Col2 - r.Col1 + 1) <= MaxFormatSnapshotCells))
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
                long formatBudget = MaxFormatSnapshotCells;
                foreach (var rect in preUsed)
                {
                    ScriptKeepAlive.Pulse();
                    long cells = (long)(rect.Row2 - rect.Row1 + 1) * (rect.Col2 - rect.Col1 + 1);
                    if (cells > formatBudget)
                    {
                        continue; // over the format budget: values are still restored (rule R3)
                    }

                    formatBudget -= cells;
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
                ScriptKeepAlive.Pulse();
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
                ScriptKeepAlive.Pulse();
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
            ScriptKeepAlive.Pulse();
            try
            {
                // Refused, or waiting for the user's decision (the gate records it; the MCP tool asks and retries).
                ActiveContentGate.Inspect(cell, ActiveContentContext.Cell);
            }
            catch (InvalidOperationException)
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
            PushUndo(new UndoSnapshot((object)wb, areaSnapshots));
        }
    }

    private static List<UndoAreaSnapshot> CaptureUndoAreas(string sheetName, dynamic range)
    {
        int areaCount = (int)range.Areas.Count;
        var areaSnapshots = new List<UndoAreaSnapshot>(areaCount);
        for (var a = 1; a <= areaCount; a++)
        {
            ScriptKeepAlive.Pulse();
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
            ScriptKeepAlive.Pulse();
            var area = areas[i];
            dynamic sheet = wb.Worksheets[area.SheetName];
            dynamic sub = area.Rows == 1 && area.Cols == 1
                ? sheet.Cells[area.StartRow, area.StartCol]
                : sheet.Cells[area.StartRow, area.StartCol].Resize[area.Rows, area.Cols];
            var currentFormulas = ReadRange2D(sub, area.Rows, area.Cols, useFormula: true);

            for (var r = 0; r < area.Rows; r++)
            {
                ScriptKeepAlive.Pulse();
                for (var c = 0; c < area.Cols; c++)
                {
                    ScriptKeepAlive.Pulse();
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

            // One read for the whole range: no fill anywhere (the usual case) needs no per-cell snapshot.
            object? wholeIndex = null;
            try { wholeIndex = (object?)range.Interior.ColorIndex; } catch { }
            var noFillAnywhere = wholeIndex is not null and not DBNull &&
                                 Convert.ToInt32(wholeIndex, CultureInfo.InvariantCulture) == XlColorIndexNone;

            int areaCount = noFillAnywhere ? 0 : (int)range.Areas.Count;
            for (var a = 1; a <= areaCount; a++)
            {
                ScriptKeepAlive.Pulse();
                dynamic area = range.Areas[a];
                int startRow = (int)area.Row;
                int startCol = (int)area.Column;
                int areaRows = (int)area.Rows.Count;
                int areaCols = (int)area.Columns.Count;

                for (var r = 0; r < areaRows; r++)
                {
                    ScriptKeepAlive.Pulse();
                    for (var c = 0; c < areaCols; c++)
                    {
                        ScriptKeepAlive.Pulse();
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

        // "Xong": the yellow goes in one call for the whole range; only cells that had their own fill get it back.
        // No redraw in between (each cell write used to repaint the sheet).
        object? screenUpdating = null;
        try
        {
            screenUpdating = (object?)_excelApp.ScreenUpdating;
            _excelApp.ScreenUpdating = false;
        }
        catch
        {
            screenUpdating = null;
        }

        try
        {
            dynamic sheet = ((dynamic)snapshot.Workbook).Worksheets[snapshot.SheetName];
            var restored = false;
            try
            {
                sheet.Range[snapshot.Address].Interior.ColorIndex = XlColorIndexNone;
                restored = true;
            }
            catch
            {
                // An address Excel no longer parses (sheet changed): fall back to cell by cell below.
            }

            if (!restored && snapshot.OriginalFills is not { Count: > 0 })
            {
                return false;
            }

            if (snapshot.OriginalFills is { Count: > 0 })
            {
                foreach (var fill in snapshot.OriginalFills)
                {
                    ScriptKeepAlive.Pulse();
                    if (restored && fill.ColorIndex == XlColorIndexNone)
                    {
                        continue;
                    }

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

            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            if (screenUpdating is not null)
            {
                try { _excelApp.ScreenUpdating = screenUpdating; } catch { }
            }
        }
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
                ScriptKeepAlive.Pulse();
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
                ScriptKeepAlive.Pulse();
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int cCount = (int)charts.Count;
                    for (var c = 1; c <= cCount; c++)
                    {
                        ScriptKeepAlive.Pulse();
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
                ScriptKeepAlive.Pulse();
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int count = (int)charts.Count;
                    for (var c = count; c >= 1; c--)
                    {
                        ScriptKeepAlive.Pulse();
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
                ScriptKeepAlive.Pulse();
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

    /// <summary>Above this size a workbook with unsaved changes is backed up from its last saved file (no SaveCopyAs).</summary>
    private const long SaveCopyAsMaxBytes = 3L * 1024 * 1024;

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
            // Same-named workbooks in different folders get their own rotation (hash of the full path).
            var pathTag = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                System.Text.Encoding.UTF8.GetBytes(fullName.ToLowerInvariant())))[..8];
            var backupPath = Path.Combine(backupDir, $"{stem}_{pathTag}_{DateTime.Now:yyyyMMdd_HHmmss_fff}{ext}");
            bool saved = true;
            try { saved = (bool)wb.Saved; } catch { }

            void PruneOld()
            {
                var oldBackups = new DirectoryInfo(backupDir)
                    .GetFiles($"{stem}_{pathTag}_*{ext}")
                    .OrderByDescending(f => f.CreationTimeUtc)
                    .Skip(5)
                    .ToList();
                foreach (var oldFile in oldBackups)
                {
                    try { oldFile.Delete(); } catch { }
                }
            }

            if (saved || info.Length > SaveCopyAsMaxBytes)
            {
                // No unsaved changes: the file on disk IS the workbook, so copy it on a background thread — Office is
                // not blocked at all (SaveCopyAs took ~2 s on a 24 MB workbook, rule R3). With unsaved changes in a
                // large workbook the last saved file is copied instead (the undo snapshot covers the script's edits).
                _ = Task.Run(() =>
                {
                    try
                    {
                        using (var src = new FileStream(fullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                        using (var dst = new FileStream(backupPath, FileMode.CreateNew, FileAccess.Write))
                        {
                            src.CopyTo(dst);
                        }

                        PruneOld();
                    }
                    catch
                    {
                    }
                });
                return;
            }

            wb.SaveCopyAs(backupPath); // unsaved changes in a small workbook: the copy includes them
            PruneOld();
        }
        catch
        {
            // Never block script execution if backup directory is unavailable.
        }
    }

    public Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync()
    {
        return Task.FromResult(InvokeOnUi<IReadOnlyList<VisualItemDescriptor>>(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return [];
            }

            dynamic wb = wbOrNull;
            dynamic sheet = GetActiveSheet(wb);
            string sheetName = Convert.ToString((object?)sheet.Name) ?? "Sheet1";
            return ListExcelVisualsOnUi(sheet, sheetName, maxItems: 30);
        }));
    }

    public Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default)
    {
        return Task.FromResult(InvokeOnUi<OfficeImagePayload?>(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null || string.IsNullOrWhiteSpace(visualId))
            {
                return null;
            }

            return ExtractExcelVisualOnUi(wbOrNull, visualId.Trim());
        }));
    }

    private static void AppendSheetVisualsContext(StringBuilder sb, dynamic sheet, string sheetName)
    {
        try
        {
            var shapes = ListExcelShapesOnUi(sheet, sheetName, maxItems: 12);
            int chartCount = 0;
            try { chartCount = (int)sheet.ChartObjects().Count; } catch { }
            if (shapes.Count == 0 && chartCount == 0)
            {
                return;
            }

            if (shapes.Count > 0)
            {
                sb.AppendLine($"Hình ảnh / Shape trên sheet {sheetName} ({shapes.Count}+ đối tượng):");
                foreach (var item in shapes)
                {
                    ScriptKeepAlive.Pulse();
                    var size = item.WidthPx > 0 && item.HeightPx > 0 ? $" | {item.WidthPx}x{item.HeightPx}px" : string.Empty;
                    var alt = string.IsNullOrWhiteSpace(item.AltText) ? string.Empty : $" | Mô tả: {item.AltText}";
                    sb.AppendLine($"- [{item.Id}] ({item.Kind}) {item.Label} | Vị trí: {item.Location}{size}{alt}");
                }
            }

            sb.AppendLine($"(Nếu cần xem ảnh, biểu đồ hoặc chụp vùng bảng trên {sheetName}, gọi office_inspect_visual với ID như \"chart:{sheetName}:<tên>\", \"shape:{sheetName}:<tên>\" hoặc \"range:{sheetName}!A1:H20\".)");
        }
        catch { }
    }

    private static IReadOnlyList<VisualItemDescriptor> ListExcelVisualsOnUi(dynamic sheet, string sheetName, int maxItems)
    {
        var items = new List<VisualItemDescriptor>();
        try
        {
            dynamic chartObjects = sheet.ChartObjects();
            int chartCount = (int)chartObjects.Count;
            for (var c = 1; c <= chartCount && items.Count < maxItems; c++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic co = sheet.ChartObjects(c);
                    string coName = Convert.ToString((object?)co.Name) ?? $"Chart {c}";
                    string? title = null;
                    try
                    {
                        if ((bool)co.Chart.HasTitle)
                        {
                            title = Convert.ToString((object?)co.Chart.ChartTitle.Text)?.Trim();
                        }
                    }
                    catch { }

                    string loc = sheetName;
                    try
                    {
                        var addr = Convert.ToString((object?)co.TopLeftCell.Address[false, false]);
                        if (!string.IsNullOrWhiteSpace(addr)) loc = $"{sheetName}!{addr}";
                    }
                    catch { }

                    var wPx = PointsToPx(SafeDouble(() => co.Width));
                    var hPx = PointsToPx(SafeDouble(() => co.Height));
                    items.Add(new VisualItemDescriptor(
                        $"chart:{sheetName}:{coName}",
                        "Chart",
                        string.IsNullOrWhiteSpace(title) ? coName : $"{coName}: {title}",
                        loc,
                        wPx,
                        hPx));
                }
                catch { }
            }
        }
        catch { }

        foreach (var shp in ListExcelShapesOnUi(sheet, sheetName, Math.Max(0, maxItems - items.Count)))
        {
            ScriptKeepAlive.Pulse();
            items.Add(shp);
        }

        return items;
    }

    private static List<VisualItemDescriptor> ListExcelShapesOnUi(dynamic sheet, string sheetName, int maxItems)
    {
        var list = new List<VisualItemDescriptor>();
        if (maxItems <= 0) return list;

        try
        {
            dynamic shapes = sheet.Shapes;
            int count = (int)shapes.Count;
            for (var i = 1; i <= count && list.Count < maxItems; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic shp = shapes.Item(i);
                    int type = 0;
                    try { type = (int)shp.Type; } catch { }
                    if (type == 3 /* msoChart */ || type == 4 /* msoComment */)
                    {
                        continue;
                    }

                    string shapeName = Convert.ToString((object?)shp.Name) ?? $"Shape {i}";
                    var kind = ClassifyExcelShape(shp, type);
                    string loc = sheetName;
                    try
                    {
                        var addr = Convert.ToString((object?)shp.TopLeftCell.Address[false, false]);
                        if (!string.IsNullOrWhiteSpace(addr)) loc = $"{sheetName}!{addr}";
                    }
                    catch { }

                    var wPx = PointsToPx(SafeDouble(() => shp.Width));
                    var hPx = PointsToPx(SafeDouble(() => shp.Height));
                    string? alt = null;
                    try
                    {
                        var rawAlt = Convert.ToString((object?)shp.AlternativeText);
                        if (!string.IsNullOrWhiteSpace(rawAlt)) alt = rawAlt.Replace('\r', ' ').Replace('\n', ' ').Trim();
                    }
                    catch { }

                    list.Add(new VisualItemDescriptor(
                        $"shape:{sheetName}:{shapeName}",
                        kind,
                        shapeName,
                        loc,
                        wPx,
                        hPx,
                        alt));
                }
                catch { }
            }
        }
        catch { }

        return list;
    }

    private PinnedSelection? CaptureNonRangeSelectionOnUi(dynamic wb, dynamic sheet, string sheetName, dynamic sel)
    {
        try
        {
            dynamic? activeChart = null;
            try { activeChart = wb.ActiveChart; } catch { }
            if (activeChart is not null)
            {
                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                string label = SafeChartTitle(activeChart, "Biểu đồ Excel");
                var img = ExportChartToPayload(activeChart, pinId, label);
                if (img is null) return null;

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Excel,
                    $"[Biểu đồ Excel: {label}]",
                    $"{sheetName} · {label}",
                    0,
                    $"Excel Chart ({label})",
                    null,
                    [img]);
            }

            var shapes = new List<object>();
            bool hasShapeRange = false;
            try
            {
                shapes = OfficeShapeInspector.CollectShapeRange((object)sel.ShapeRange, maxCount: 32);
                hasShapeRange = shapes.Count > 0;
            }
            catch { }

            if (shapes.Count == 0)
            {
                try
                {
                    string? selName = Convert.ToString((object?)sel.Name);
                    if (!string.IsNullOrWhiteSpace(selName))
                    {
                        var found = (object?)FindExcelShape(sheet, selName);
                        if (found is not null)
                        {
                            shapes.Add(found);
                        }
                    }
                }
                catch { }
            }

            if (shapes.Count == 0)
            {
                return null;
            }

            var shapePinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
            var shapeMeta = OfficeShapeInspector.DescribeShapeRange(shapes, OfficeAppType.Excel);
            var plainText = OfficeShapeInspector.ExtractPlainTextFromShapes(shapes);
            var namesSummary = OfficeShapeInspector.FormatShapeNamesSummary(shapes, maxListed: 3);
            bool single = shapes.Count == 1;
            string firstName = Convert.ToString((object?)((dynamic)shapes[0]).Name) ?? "Shape";
            int firstType = 0;
            try { firstType = (int)((dynamic)shapes[0]).Type; } catch { }
            var firstKind = ClassifyExcelShape(shapes[0], firstType);

            var images = new List<OfficeImagePayload>();
            if (single)
            {
                var singleImg = ExtractExcelShapeToPayload((object)wb, (object)sheet, sheetName, shapes[0], shapePinId);
                if (singleImg is not null)
                {
                    images.Add(singleImg);
                }
            }
            else
            {
                if (hasShapeRange)
                {
                    var bounds = OfficeShapeInspector.ComputeUnionBoundsPt(shapes);
                    double wPt = bounds is not null && bounds.Width > 0 ? bounds.Width : 480;
                    double hPt = bounds is not null && bounds.Height > 0 ? bounds.Height : 320;
                    var compositeImg = ExportViaTempChart(
                        sheet,
                        sel.ShapeRange,
                        wPt,
                        hPt,
                        shapePinId,
                        $"{shapes.Count} đối tượng ({namesSummary})",
                        "ExcelShapeRange");
                    if (compositeImg is not null)
                    {
                        images.Add(compositeImg);
                    }
                }

                if (images.Count == 0)
                {
                    var limit = Math.Min(6, shapes.Count);
                    for (var i = 0; i < limit; i++)
                    {
                        ScriptKeepAlive.Pulse();
                        var itemImg = ExtractExcelShapeToPayload((object)wb, (object)sheet, sheetName, shapes[i], $"{shapePinId}_{i + 1}");
                        if (itemImg is not null)
                        {
                            images.Add(itemImg);
                        }
                    }
                }
            }

            if (images.Count == 0 && string.IsNullOrWhiteSpace(shapeMeta) && string.IsNullOrWhiteSpace(plainText))
            {
                return null;
            }

            var pinText = !string.IsNullOrWhiteSpace(plainText)
                ? plainText
                : (single
                    ? $"[Đối tượng Excel: {firstName}]"
                    : $"[Cụm {shapes.Count} đối tượng Excel: {namesSummary}]");
            var location = single
                ? $"{sheetName} · {firstName}"
                : $"{sheetName} · {shapes.Count} đối tượng ({namesSummary})";
            var pinWords = !string.IsNullOrWhiteSpace(plainText)
                ? plainText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length
                : 0;
            var formatSummary = single
                ? $"Excel {firstKind} ({firstName})"
                : $"Excel {shapes.Count} đối tượng ({namesSummary})";

            return new PinnedSelection(
                shapePinId,
                OfficeAppType.Excel,
                pinText,
                location,
                pinWords,
                formatSummary,
                string.IsNullOrWhiteSpace(shapeMeta) ? null : shapeMeta,
                images.Count > 0 ? images : null);
        }
        catch
        {
            return null;
        }
    }

    private OfficeImagePayload? ExtractExcelVisualOnUi(dynamic wb, string visualId)
    {
        try
        {
            dynamic activeSheet = GetActiveSheet(wb);
            string activeSheetName = Convert.ToString((object?)activeSheet.Name) ?? "Sheet1";

            if (visualId.StartsWith("chart:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = visualId[6..].Trim();
                if (string.IsNullOrEmpty(rest)) return null;

                var (wsObj, _, key) = SplitSheetQualified((object)wb, (object)activeSheet, activeSheetName, rest);
                dynamic ws = wsObj;
                dynamic? co = FindChartObject(ws, key);
                if (co is null) return null;

                string coName = Convert.ToString((object?)co.Name) ?? key;
                string label = SafeChartTitle(co.Chart, coName);
                return ExportChartToPayload(co.Chart, visualId, label);
            }

            if (visualId.StartsWith("shape:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = visualId[6..].Trim();
                if (string.IsNullOrEmpty(rest)) return null;

                var (wsObj, wsName, key) = SplitSheetQualified((object)wb, (object)activeSheet, activeSheetName, rest);
                dynamic ws = wsObj;
                dynamic? shp = FindExcelShape(ws, key);
                if (shp is null) return null;

                return ExtractExcelShapeToPayload((object)wb, (object)ws, wsName, (object)shp, visualId);
            }

            if (visualId.StartsWith("range:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = visualId[6..].Trim();
                if (string.IsNullOrEmpty(rest)) return null;

                dynamic ws = activeSheet;
                string wsName = activeSheetName;
                string addr = rest;
                var bang = rest.IndexOf('!');
                if (bang > 0)
                {
                    var rawSheet = rest[..bang].Trim();
                    if (rawSheet.StartsWith('\'') && rawSheet.EndsWith('\'') && rawSheet.Length >= 2)
                    {
                        rawSheet = rawSheet[1..^1].Replace("''", "'");
                    }

                    ws = wb.Worksheets[rawSheet];
                    wsName = Convert.ToString((object?)ws.Name) ?? rawSheet;
                    addr = rest[(bang + 1)..].Trim();
                }

                dynamic rng = ws.Range[addr];
                long cells = CountRangeCells(rng);
                if (cells <= 0 || cells > 3000 || (int)rng.Rows.Count > 100 || (int)rng.Columns.Count > 30)
                {
                    return null;
                }

                var wPt = SafeDouble(() => rng.Width);
                var hPt = SafeDouble(() => rng.Height);
                return ExportViaTempChart(ws, rng, wPt > 0 ? wPt : 480, hPt > 0 ? hPt : 320, visualId, $"Vùng {wsName}!{addr}", "ExcelRangePicture");
            }
        }
        catch
        {
            return null;
        }

        return null;
    }

    private OfficeImagePayload? ExtractExcelShapeToPayload(object wbObj, object sheetObj, string sheetName, object shapeObj, string id)
    {
        dynamic shape = shapeObj;
        string shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
        int type = 0;
        try { type = (int)shape.Type; } catch { }

        if ((type == 13 || type == 11) && IsWorkbookCleanOnDisk(wbObj, out var xlsxPath))
        {
            var openXml = OpenXmlImageExtractor.ExtractFromXlsxFile(xlsxPath, sheetName, shapeName, maxImages: 1);
            if (openXml.Count == 1)
            {
                var item = openXml[0];
                return item with { Id = id };
            }
        }

        var wPt = SafeDouble(() => shape.Width);
        var hPt = SafeDouble(() => shape.Height);
        var kind = ClassifyExcelShape(shape, type);
        return ExportViaTempChart((dynamic)sheetObj, shape, wPt > 0 ? wPt : 320, hPt > 0 ? hPt : 240, id, shapeName, $"Excel{kind}");
    }

    private static OfficeImagePayload? ExportChartToPayload(dynamic chart, string id, string label)
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_xl_chart_{Guid.NewGuid():N}.png");
        try
        {
            chart.Export(tempPath, "PNG");
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, "ExcelChartExport");
        }
        catch
        {
            return null;
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    private OfficeImagePayload? ExportViaTempChart(
        dynamic sheet,
        dynamic target,
        double widthPt,
        double heightPt,
        string id,
        string label,
        string sourceKind)
    {
        try
        {
            if ((bool)sheet.ProtectContents)
            {
                return null;
            }
        }
        catch { }

        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_xl_pic_{Guid.NewGuid():N}.png");
        bool origScreen = true;
        bool origEvents = true;
        bool origAlerts = true;
        try { origScreen = (bool)_excelApp.ScreenUpdating; } catch { }
        try { origEvents = (bool)_excelApp.EnableEvents; } catch { }
        try { origAlerts = (bool)_excelApp.DisplayAlerts; } catch { }

        dynamic? tempCo = null;
        try
        {
            try { _excelApp.ScreenUpdating = false; } catch { }
            try { _excelApp.EnableEvents = false; } catch { }
            try { _excelApp.DisplayAlerts = false; } catch { }

            target.CopyPicture(1 /* xlScreen */, 2 /* xlBitmap */);
            double cw = Math.Clamp(widthPt, 40, 1200);
            double ch = Math.Clamp(heightPt, 40, 900);
            tempCo = sheet.ChartObjects().Add(0, 0, cw, ch);
            tempCo.Select();
            tempCo.Chart.Paste();
            tempCo.Chart.Export(tempPath, "PNG");
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, sourceKind);
        }
        catch
        {
            return null;
        }
        finally
        {
            if (tempCo is not null)
            {
                try { tempCo.Delete(); } catch { }
            }

            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
            try { _excelApp.DisplayAlerts = origAlerts; } catch { }
            try { _excelApp.EnableEvents = origEvents; } catch { }
            try { _excelApp.ScreenUpdating = origScreen; } catch { }
        }
    }

    private static (object Sheet, string SheetName, string ItemKey) SplitSheetQualified(
        object wbObj,
        object activeSheetObj,
        string activeSheetName,
        string rest)
    {
        dynamic wb = wbObj;
        var colon = rest.IndexOf(':');
        if (colon > 0)
        {
            var wsName = rest[..colon].Trim();
            var itemKey = rest[(colon + 1)..].Trim();
            dynamic ws = wb.Worksheets[wsName];
            string realName = Convert.ToString((object?)ws.Name) ?? wsName;
            return ((object)ws, realName, itemKey);
        }

        return (activeSheetObj, activeSheetName, rest);
    }

    private static dynamic? FindChartObject(dynamic sheet, string key)
    {
        try
        {
            dynamic charts = sheet.ChartObjects();
            int count = (int)charts.Count;
            if (int.TryParse(key, out var idx) && idx >= 1 && idx <= count)
            {
                return sheet.ChartObjects(idx);
            }

            for (var c = 1; c <= count; c++)
            {
                ScriptKeepAlive.Pulse();
                dynamic co = sheet.ChartObjects(c);
                string? name = Convert.ToString((object?)co.Name);
                if (string.Equals(name, key, StringComparison.OrdinalIgnoreCase))
                {
                    return co;
                }
            }
        }
        catch { }

        return null;
    }

    private static dynamic? FindExcelShape(dynamic sheet, string key)
    {
        try
        {
            return sheet.Shapes.Item(key);
        }
        catch { }

        try
        {
            dynamic shapes = sheet.Shapes;
            int count = (int)shapes.Count;
            if (int.TryParse(key, out var idx) && idx >= 1 && idx <= count)
            {
                return shapes.Item(idx);
            }

            for (var s = 1; s <= count; s++)
            {
                ScriptKeepAlive.Pulse();
                dynamic candidate = shapes.Item(s);
                string? name = Convert.ToString((object?)candidate.Name);
                if (string.Equals(name, key, StringComparison.OrdinalIgnoreCase))
                {
                    return candidate;
                }
            }
        }
        catch { }

        return null;
    }

    private static bool IsWorkbookCleanOnDisk(object wbObj, out string fullPath)
    {
        fullPath = string.Empty;
        try
        {
            dynamic wb = wbObj;
            if (!(bool)wb.Saved)
            {
                return false;
            }

            var path = Convert.ToString((object?)wb.Path);
            var full = Convert.ToString((object?)wb.FullName);
            if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(full) || !File.Exists(full))
            {
                return false;
            }

            if (!full.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !full.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            fullPath = full;
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static string ClassifyExcelShape(dynamic shape, int type)
    {
        try { if ((int)shape.HasSmartArt != 0) return "SmartArt"; } catch { }
        return type switch
        {
            13 or 11 => "Picture",
            6 => "Group",
            17 => "TextBox",
            7 or 10 => "OLE",
            24 => "SmartArt",
            _ => "Shape"
        };
    }

    private static string SafeChartTitle(dynamic chart, string fallback)
    {
        try
        {
            if ((bool)chart.HasTitle)
            {
                var t = Convert.ToString((object?)chart.ChartTitle.Text)?.Replace("\r", " ").Replace("\n", " ").Trim();
                if (!string.IsNullOrWhiteSpace(t))
                {
                    return t;
                }
            }
        }
        catch { }

        return fallback;
    }

    private static void AppendSheetStructureContext(StringBuilder sb, object wbObj, object sheetObj, string sheetName)
    {
        dynamic wb = wbObj;
        dynamic sheet = sheetObj;

        // AutoFilter state
        try
        {
            bool hasAf = (bool)sheet.AutoFilterMode;
            bool filtering = false;
            try { filtering = (bool)sheet.FilterMode; } catch { }
            if (hasAf || filtering)
            {
                string afAddr = string.Empty;
                var activeCols = new List<int>();
                try
                {
                    dynamic af = sheet.AutoFilter;
                    try { afAddr = Convert.ToString((object?)af.Range.Address[false, false]) ?? string.Empty; } catch { }
                    try
                    {
                        int fCount = (int)af.Filters.Count;
                        for (var f = 1; f <= fCount; f++)
                        {
                            ScriptKeepAlive.Pulse();
                            try { if ((bool)af.Filters.Item(f).On) activeCols.Add(f); } catch { }
                        }
                    }
                    catch { }
                }
                catch { }

                var colNote = activeCols.Count > 0 ? $" (đang lọc tại cột thứ: {string.Join(", ", activeCols)})" : " (chưa lọc điều kiện nào)";
                sb.AppendLine($"AutoFilter trên {sheetName}: {(string.IsNullOrEmpty(afAddr) ? "Bật" : afAddr)}{colNote}");
            }
        }
        catch { }

        // PivotTables
        try
        {
            dynamic pivots = sheet.PivotTables();
            int ptCount = (int)pivots.Count;
            if (ptCount > 0)
            {
                sb.AppendLine($"PivotTable trên {sheetName} ({ptCount}):");
                for (var p = 1; p <= Math.Min(8, ptCount); p++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic pt = sheet.PivotTables(p);
                        string ptName = Convert.ToString((object?)pt.Name) ?? $"PivotTable {p}";
                        string ptAddr = string.Empty;
                        try { ptAddr = Convert.ToString((object?)pt.TableRange2.Address[false, false]) ?? string.Empty; } catch { }
                        var fields = new List<string>();
                        try
                        {
                            foreach (dynamic pf in pt.VisibleFields)
                            {
                                ScriptKeepAlive.Pulse();
                                string? fn = Convert.ToString((object?)pf.Name);
                                if (!string.IsNullOrWhiteSpace(fn)) fields.Add(fn);
                                if (fields.Count >= 10) break;
                            }
                        }
                        catch { }

                        var fStr = fields.Count > 0 ? $" | Trường: {string.Join(", ", fields)}" : string.Empty;
                        sb.AppendLine($"- {ptName}{(string.IsNullOrEmpty(ptAddr) ? string.Empty : $" ({ptAddr})")}{fStr}");
                    }
                    catch { }
                }
            }
        }
        catch { }

        // Excel Tables (ListObjects)
        try
        {
            dynamic lists = sheet.ListObjects;
            int loCount = (int)lists.Count;
            if (loCount > 0)
            {
                sb.AppendLine($"Bảng Excel (ListObjects) trên {sheetName} ({loCount}):");
                for (var i = 1; i <= Math.Min(10, loCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic lo = lists.Item(i);
                        string loName = Convert.ToString((object?)lo.Name) ?? $"Table{i}";
                        string loAddr = string.Empty;
                        try { loAddr = Convert.ToString((object?)lo.Range.Address[false, false]) ?? string.Empty; } catch { }
                        var headers = new List<string>();
                        try
                        {
                            int colCount = Math.Min(12, (int)lo.ListColumns.Count);
                            for (var c = 1; c <= colCount; c++)
                            {
                                ScriptKeepAlive.Pulse();
                                string? hn = Convert.ToString((object?)lo.ListColumns.Item(c).Name);
                                if (!string.IsNullOrWhiteSpace(hn)) headers.Add(hn);
                            }
                        }
                        catch { }

                        bool showTotals = false;
                        try { showTotals = (bool)lo.ShowTotals; } catch { }
                        var hdrText = headers.Count > 0 ? $" | Cột: {string.Join(" | ", headers)}" : string.Empty;
                        sb.AppendLine($"- {loName} ({loAddr}){(showTotals ? " [Có dòng Totals]" : string.Empty)}{hdrText}");
                    }
                    catch { }
                }
            }
        }
        catch { }

        // Comments (Notes) & Threaded Comments
        try
        {
            var notes = new List<string>();
            try
            {
                int cmCount = (int)sheet.Comments.Count;
                for (var i = 1; i <= Math.Min(12, cmCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic cm = sheet.Comments.Item(i);
                        string addr = Convert.ToString((object?)cm.Parent.Address[false, false]) ?? "?";
                        string author = Convert.ToString((object?)cm.Author) ?? "Note";
                        string text = (Convert.ToString((object?)cm.Text()) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            notes.Add($"- {addr} ({author}): {(text.Length > 120 ? text[..120] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int tcCount = (int)sheet.CommentsThreaded.Count;
                for (var i = 1; i <= Math.Min(12, tcCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic tc = sheet.CommentsThreaded.Item(i);
                        string addr = Convert.ToString((object?)tc.Parent.Address[false, false]) ?? "?";
                        string author = "Comment";
                        try { author = Convert.ToString((object?)tc.Author.Name) ?? "Comment"; } catch { }
                        string text = (Convert.ToString((object?)tc.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            notes.Add($"- {addr} ({author}): {(text.Length > 120 ? text[..120] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
            catch { }

            if (notes.Count > 0)
            {
                sb.AppendLine($"Ghi chú / Bình luận trên {sheetName} ({notes.Count}):");
                foreach (var n in notes.Take(12)) sb.AppendLine(n);
            }
        }
        catch { }

        // TextBoxes & SmartArt inside Shapes
        try
        {
            var shapeTexts = new List<string>();
            dynamic shapes = sheet.Shapes;
            int sCount = (int)shapes.Count;
            for (var i = 1; i <= sCount && shapeTexts.Count < 10; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic shp = shapes.Item(i);
                    int type = 0;
                    try { type = (int)shp.Type; } catch { }
                    if (type == 3 || type == 4) continue;

                    string shpName = Convert.ToString((object?)shp.Name) ?? $"Shape {i}";
                    bool hasSmart = false;
                    try { hasSmart = (int)shp.HasSmartArt != 0; } catch { }
                    if (hasSmart)
                    {
                        var nodes = new List<string>();
                        foreach (dynamic node in shp.SmartArt.AllNodes)
                        {
                            ScriptKeepAlive.Pulse();
                            if (nodes.Count >= 15) break;
                            try
                            {
                                var nt = (Convert.ToString((object?)node.TextFrame2.TextRange.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                                if (!string.IsNullOrWhiteSpace(nt)) nodes.Add(nt);
                            }
                            catch { }
                        }

                        if (nodes.Count > 0)
                        {
                            shapeTexts.Add($"- [SmartArt {shpName}]: {string.Join(" -> ", nodes)}");
                        }

                        continue;
                    }

                    string? text = null;
                    try
                    {
                        if ((int)shp.TextFrame2.HasText != 0)
                        {
                            text = Convert.ToString((object?)shp.TextFrame2.TextRange.Text);
                        }
                    }
                    catch
                    {
                        try { text = Convert.ToString((object?)shp.TextFrame.Characters().Text); } catch { }
                    }

                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        var clean = text.Replace('\r', ' ').Replace('\n', ' ').Trim();
                        shapeTexts.Add($"- [{shpName}]: {(clean.Length > 150 ? clean[..150] + "…" : clean)}");
                    }
                }
                catch { }
            }

            if (shapeTexts.Count > 0)
            {
                sb.AppendLine($"TextBox / SmartArt có chữ trên {sheetName}:");
                foreach (var st in shapeTexts) sb.AppendLine(st);
            }
        }
        catch { }

        // User-defined Named Ranges
        try
        {
            var namedList = new List<string>();
            int nCount = (int)wb.Names.Count;
            for (var i = 1; i <= nCount && namedList.Count < 15; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic nm = wb.Names.Item(i);
                    string nName = Convert.ToString((object?)nm.Name) ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(nName) ||
                        nName.StartsWith("_OfficeAiPin_", StringComparison.OrdinalIgnoreCase) ||
                        nName.StartsWith("_OfficeAiHL_", StringComparison.OrdinalIgnoreCase) ||
                        nName.Contains("_xlnm.", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string refers = Convert.ToString((object?)nm.RefersTo) ?? string.Empty;
                    namedList.Add($"{nName} = {refers}");
                }
                catch { }
            }

            if (namedList.Count > 0)
            {
                sb.AppendLine($"Vùng đặt tên (Named Ranges): {string.Join("; ", namedList)}");
            }
        }
        catch { }

        // Conditional Formatting & Hyperlinks
        try
        {
            dynamic used = sheet.UsedRange;
            int fcCount = 0;
            try { fcCount = (int)used.FormatConditions.Count; } catch { }
            if (fcCount > 0)
            {
                var samples = new List<string>();
                for (var i = 1; i <= Math.Min(5, fcCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic fc = used.FormatConditions.Item(i);
                        string addr = Convert.ToString((object?)fc.AppliesTo.Address[false, false]) ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(addr)) samples.Add(addr);
                    }
                    catch { }
                }

                sb.AppendLine($"Định dạng có điều kiện (Conditional Formatting) trên {sheetName}: {fcCount} quy tắc{(samples.Count > 0 ? $" (vd {string.Join(", ", samples)})" : string.Empty)}");
            }
        }
        catch { }

        try
        {
            int hlCount = (int)sheet.Hyperlinks.Count;
            if (hlCount > 0)
            {
                var links = new List<string>();
                for (var i = 1; i <= Math.Min(10, hlCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hl = sheet.Hyperlinks.Item(i);
                        string addr = string.Empty;
                        try { addr = Convert.ToString((object?)hl.Range.Address[false, false]) ?? string.Empty; } catch { }
                        string dest = Convert.ToString((object?)hl.Address) ?? Convert.ToString((object?)hl.SubAddress) ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(dest))
                        {
                            links.Add(string.IsNullOrEmpty(addr) ? dest : $"{addr} -> {dest}");
                        }
                    }
                    catch { }
                }

                if (links.Count > 0)
                {
                    sb.AppendLine($"Hyperlinks trên {sheetName} ({hlCount}): {string.Join("; ", links)}");
                }
            }
        }
        catch { }
    }
}
