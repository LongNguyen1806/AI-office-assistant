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
}
