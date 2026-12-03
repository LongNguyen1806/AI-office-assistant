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
