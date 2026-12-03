using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class ExcelScriptToolkit
{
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
}
