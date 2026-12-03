using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters;

public sealed partial class ExcelAdapter
{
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
}
