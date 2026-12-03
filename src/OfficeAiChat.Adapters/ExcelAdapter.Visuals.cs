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
}
