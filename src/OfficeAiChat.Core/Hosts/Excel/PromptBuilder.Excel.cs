using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Prompts;

public static partial class PromptBuilder
{
    /// <summary>
    /// Every public method of the Excel helper <c>xl</c> (OfficeAiChat.Adapters.Scripting.ExcelScriptToolkit) with
    /// its parameters, shown in the Office tool descriptions so the agent never has to probe <c>xl</c>.
    /// A unit test keeps this list in sync with the class.
    /// </summary>
    public const string ExcelToolkitReference =
        "DANH MỤC HÀM xl (Excel) — đọc trước khi viết script; việc nào có hàm thì GỌI HÀM, không tự viết lại:\n" +
        "[Xem dữ liệu] muốn biết sheet/bảng có gì → xl.InspectSheetMetadata(sheetOrWorkbook) → string: sheet, vùng dùng, bảng, công thức; " +
        "xl.InspectSchema(rangeOrSheet, int? headerRows=null) → string: cột, kiểu, mẫu (tự bỏ dòng tiêu đề lớn/ghi chú); " +
        "xl.ReadValues(range) / xl.ReadFormulas(range) → object[,] cả vùng một lần; xl.LastUsedRow(sheet, int column=1) → dòng cuối có dữ liệu.\n" +
        "[Truy vấn] muốn lọc/gộp/tổng hợp số liệu → xl.QuerySql(string sql, rangeOrSheet, int? headerRows=null) (bảng tên data) " +
        "hoặc xl.QuerySql(sql, params namedTables: \"t1\", sheet1, \"t2\", sheet2) → string kết quả SELECT, không tự viết vòng lặp đếm/cộng.\n" +
        "[Ghi dữ liệu] muốn ghi bảng → xl.WriteValues(rangeOrTopLeft, object[,] data) → số ô (cả mảng 2D một lệnh); " +
        "xl.WriteFormulas(rangeOrTopLeft, string[,] formulas, bool useFormula2=true) → số ô; xl.SetFormula2(cellOrRange, string formula): một công thức mảng động; " +
        "xl.WriteText(topLeft, string multiLineText) hoặc xl.WriteText(rangeOrTopLeft, string[,] texts) → số ô, ghi DẠNG CHỮ (code mẫu, dòng bắt đầu = + - @, mã số giữ số 0).\n" +
        "[Sheet] xl.GetOrCreateSheet(string name, bool clearIfExists=false) → sheet (tạo ở cuối nếu chưa có); " +
        "xl.SafeSheetName(string name, bool unique=true) → tên hợp lệ ≤31 ký tự, thêm \" (2)\" nếu trùng; xl.ColName(int columnIndex) → \"A\"; xl.ColIndex(string columnName) → 1.\n" +
        "[Định dạng] muốn bảng đẹp → xl.StyleTable(range, headerBgHex=\"#1F4E79\", headerTextHex=\"#FFFFFF\", stripeBgHex=\"#F4F7FA\", bool totalRow=false, fontName=null, double? fontSize=null, borderHex=\"#D7DEE8\", bool autoFitColumns=true) → range: " +
        "tiêu đề cột, dòng xen màu, viền, dòng tổng, giãn cột trong một lệnh (KHÔNG tô từng dòng); " +
        "xl.AddTitle(topLeft, string title, string subtitle=null, int columns=6, bgHex=\"#182B49\", textHex=\"#FFFFFF\") → ô tiêu đề gộp phía trên bảng; xl.HexColor(string hex) → màu OLE cho .Color.\n" +
        "[Sắp xếp/lọc] xl.SortRange(range, int columnIndex=1, bool ascending=true, bool hasHeader=true); xl.FilterRange(range, int columnIndex, string criteria): AutoFilter; xl.ClearFilter(sheet).\n" +
        "[Pivot] xl.CreatePivotTable(sourceRange, destCell, string[] rowFields, string[] colFields, string[] valueFields, string tableName=null) → pivot (giá trị = Sum).\n" +
        "[Biểu đồ] xl.CreateChart(sheet, int chartType=75, double left=240, double top=20, double width=480, double height=320, string title=null) → chart rỗng; " +
        "xl.AddSeries(chart, string name, xRange, yRange, bool secondaryAxis=false): thêm chuỗi; " +
        "xl.ConfigureAxis(chart, bool isValueAxis, bool isSecondary=false, bool reverseOrder=false, double? min, double? max, double? majorUnit, bool crossesAtMax=false, string title=null); " +
        "xl.InspectChart(chart) → string kiểm tra chuỗi/trục.\n" +
        "[Kiểm tra lỗi] xl.FindFormulaErrors(rangeOrSheet) → string (ô #..., công thức lưu dạng chữ); " +
        "xl.FindHardcodedInFormulaColumns(rangeOrSheet, int? headerRows=null) → string (số gõ tay giữa cột công thức); " +
        "xl.ReconcileTables(leftRangeOrSheet, rightRangeOrSheet, string keyColumn, string[] compareColumns=null, double numericTolerance=1e-6) → string chênh lệch hai bảng theo khóa.\n" +
        "[In] xl.SetupPrintPage(sheet, bool landscape=true, int fitToWidth=1, int fitToHeight=0, string titleRows=null).\n" +
        "Các hàm Inspect*/Find*/QuerySql/Reconcile trả về CHUỖI báo cáo: chỉ cần Print(...) kết quả.";

    /// <summary>COM rules for Excel in the [HƯỚNG DẪN VIẾT CODE C#] block of the rules file.</summary>
    internal static void AppendExcelComRules(StringBuilder sb)
    {
        sb.AppendLine("- COM Excel: app = Excel.Application, doc = ActiveWorkbook, targetRange = Range ghim/Selection/UsedRange, bộ công cụ `xl` (chỉ có `xl`). Lấy sheet: `dynamic sheet = doc.ActiveSheet;` hoặc `targetRange.Worksheet`.");
        sb.AppendLine("  * KIỂU: `.Font.Bold`/`.Italic`/`.WrapText`/`.MergeCells` là bool (null nếu trộn) — gán true/false; `.Value2` là double/string/bool/null; `.Value` ô ngày là DateTime; `ws.Visible` là int (-1 hiện, 0 ẩn, 2 rất ẩn); `.Count`/`.Row`/`.Column` là int; `.Color` là double (BGR).");
        sb.AppendLine("  * BẪY: tên sheet ≤31 ký tự, cấm `: \\ / ? * [ ]` & trùng — dùng `xl.SafeSheetName(tên)`; công thức mảng động (FILTER/UNIQUE/XLOOKUP) dùng `.Formula2` / `xl.SetFormula2`; Pivot đọc `pt.PivotFields(\"Tên\")` sau khi tạo cache; ô gộp đọc `rng.MergeArea.Cells[1, 1]`.");
        sb.AppendLine("  * CHỐNG ẢO GIÁC: KHÔNG đoán/tính nhẩm số liệu chưa đọc — đọc thật (office_query) trước. Ưu tiên `xl.*` (chữ ký trong mô tả tool; cách dùng ở skill `excel-advanced`).");
        sb.AppendLine("  * Ô & công thức (`[]`): `sheet.Range[\"K9:K59\"]`, `sheet.Cells[r, c]`, `doc.Worksheets[\"TênSheet\"]`; `.Value2`, `.Text`, `.Formula`/`.Formula2`, `.NumberFormat = \"#,##0.00\"`.");
        sb.AppendLine("  * Định dạng: bảng dùng `xl.StyleTable(range)`; ô lẻ: `.Font.Bold = true`, `.Font.Size = 12`, `.Font.Color = bgr`, `.Interior.Color = bgr` (BGR: r + (g << 8) + (b << 16)), `.HorizontalAlignment = -4108` (-4131 Trái, -4108 Giữa, -4152 Phải), `.Borders.LineStyle = 1`, `.Columns.AutoFit()`.");
        sb.AppendLine("  * Đọc biểu đồ (`()`): `dynamic charts = sheet.ChartObjects();` (`charts.Count`), `dynamic ch = sheet.ChartObjects(i).Chart;`, `dynamic sc = ch.SeriesCollection();`, `dynamic ser = ch.SeriesCollection(j);` (`ser.Name`, `.Formula`, `.Values`, `.XValues`).");
        sb.AppendLine("  * Tạo biểu đồ: `xl.CreateChart` + `xl.AddSeries` (+ `xl.ConfigureAxis`); lọc/sắp xếp: `xl.FilterRange` / `xl.SortRange`; sheet mới: `xl.GetOrCreateSheet`; định dạng có điều kiện: `targetRange.FormatConditions.Add(1, 5, \"50\");`. Chỉ gọi `Highlight(range);` cho ô sửa giá trị (không gọi khi chỉ vẽ biểu đồ).");
    }
}
