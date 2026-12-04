using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Excel's verified starter tools; <see cref="BundledOfficeToolSeeds.GetAll"/> collects every app's.</summary>
internal static class ExcelToolSeeds
{
    /// <summary>New objects on every call, like the list they came from.</summary>
    public static IReadOnlyList<SaveToolRequest> All =>
    [
        new SaveToolRequest
        {
            ToolId = "excel-audit-workbook",
            Name = "Kiểm toán công thức & cấu trúc Excel",
            Description = "Rà soát metadata các sheet, tìm ô lỗi công thức (#REF!, #DIV/0!, #VALUE!...) và phát hiện ô gõ số cứng đè lên cột công thức.",
            Tags = ["excel", "kiem-toan", "audit", "cong-thuc", "loi"],
            Kind = ToolExecutionKind.ReadQuery,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "sheetName", Type = "string", Description = "Tên sheet cần kiểm tra (để trống sẽ kiểm tra sheet đang mở).", Required = false, DefaultValue = "" }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["sheetName"] = ""
            },
            ReuseRationale = "Kiểm toán workbook giúp phát hiện nhanh lỗi công thức và sai sót dữ liệu trước khi tổng hợp.",
            Code = """
                var sheetName = ArgString("sheetName", "");
                dynamic sheet = string.IsNullOrWhiteSpace(sheetName)
                    ? doc.ActiveSheet
                    : doc.Worksheets[sheetName];

                Print(xl!.InspectSheetMetadata(doc));
                Print("\n--- Lỗi công thức ---\n" + xl.FindFormulaErrors(sheet));
                Print("\n--- Ô nhập cứng trong cột công thức ---\n" + xl.FindHardcodedInFormulaColumns(sheet));
                """,
            SavedByUser = true
        },
        new SaveToolRequest
        {
            ToolId = "excel-setup-print-a4",
            Name = "Thiết lập trang in A4 & lặp tiêu đề",
            Description = "Cấu hình sheet Excel vừa khổ giấy A4 (mặc định ngang 1 trang rộng) và lặp lại dòng tiêu đề khi in.",
            Tags = ["excel", "in-an", "a4", "trang-in", "print"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "sheetName", Type = "string", Description = "Tên sheet (để trống sẽ áp dụng cho sheet đang mở).", Required = false, DefaultValue = "" },
                new ToolParameterSpec { Name = "landscape", Type = "boolean", Description = "In khổ ngang nếu true (mặc định true).", Required = false, DefaultValue = true },
                new ToolParameterSpec { Name = "fitToWidth", Type = "integer", Description = "Số trang theo chiều ngang (mặc định 1).", Required = false, DefaultValue = 1 },
                new ToolParameterSpec { Name = "fitToHeight", Type = "integer", Description = "Số trang theo chiều dọc (0 = tự động).", Required = false, DefaultValue = 0 },
                new ToolParameterSpec { Name = "titleRows", Type = "string", Description = "Hàng lặp lại khi in, ví dụ $1:$1.", Required = false, DefaultValue = "$1:$1" }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["landscape"] = true,
                ["fitToWidth"] = 1,
                ["fitToHeight"] = 0,
                ["titleRows"] = "$1:$1"
            },
            ReuseRationale = "Thiết lập trang in vừa 1 trang ngang và lặp tiêu đề là nhu cầu thường gặp trước khi xuất PDF hoặc in báo cáo.",
            Code = """
                var sheetName = ArgString("sheetName", "");
                var landscape = ArgBool("landscape", true);
                var fitToWidth = ArgInt("fitToWidth", 1);
                var fitToHeight = ArgInt("fitToHeight", 0);
                var titleRows = ArgString("titleRows", "$1:$1");

                dynamic sheet = string.IsNullOrWhiteSpace(sheetName)
                    ? doc.ActiveSheet
                    : doc.Worksheets[sheetName];

                xl!.SetupPrintPage(
                    sheet,
                    landscape: landscape,
                    fitToWidth: fitToWidth,
                    fitToHeight: fitToHeight,
                    titleRows: string.IsNullOrWhiteSpace(titleRows) ? null : titleRows);
                string sName = Convert.ToString((object?)sheet.Name) ?? "";
                Print($"Đã thiết lập trang in A4 ({(landscape ? "Ngang" : "Dọc")}, vừa {fitToWidth} trang ngang) cho sheet '{sName}'.");
                """,
            SavedByUser = true
        },
        new SaveToolRequest
        {
            ToolId = "excel-clean-format-table",
            Name = "Chuẩn hóa bảng & tự căn cột Excel",
            Description = "Định dạng dòng tiêu đề đậm màu, kẻ viền mảnh toàn bảng và tự động căn vừa độ rộng cột cho vùng chọn hoặc UsedRange.",
            Tags = ["excel", "bang", "dinh-dang", "table", "autofit", "lam-dep"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "sheetName", Type = "string", Description = "Tên sheet (để trống dùng sheet đang mở).", Required = false, DefaultValue = "" },
                new ToolParameterSpec { Name = "rangeAddress", Type = "string", Description = "Địa chỉ vùng (vd A1:F20; để trống lấy UsedRange).", Required = false, DefaultValue = "" },
                new ToolParameterSpec { Name = "headerBgHex", Type = "string", Description = "Màu nền dòng đầu hex (mặc định #1F4E79).", Required = false, DefaultValue = "#1F4E79" },
                new ToolParameterSpec { Name = "headerTextHex", Type = "string", Description = "Màu chữ dòng đầu hex (mặc định #FFFFFF).", Required = false, DefaultValue = "#FFFFFF" },
                new ToolParameterSpec { Name = "autoFit", Type = "boolean", Description = "Tự căn rộng cột (mặc định true).", Required = false, DefaultValue = true }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["headerBgHex"] = "#1F4E79",
                ["headerTextHex"] = "#FFFFFF",
                ["autoFit"] = true
            },
            ReuseRationale = "Mọi bảng số liệu thô sau khi nhập hoặc tổng hợp đều cần làm sạch giao diện nhanh và đồng bộ.",
            Code = """
                int ToBgr(string hex, int fallbackBgr)
                {
                    var h = (hex ?? "").Trim().TrimStart('#');
                    if (h.Length != 6) return fallbackBgr;
                    try
                    {
                        int r = Convert.ToInt32(h.Substring(0, 2), 16);
                        int g = Convert.ToInt32(h.Substring(2, 2), 16);
                        int b = Convert.ToInt32(h.Substring(4, 2), 16);
                        return (b << 16) | (g << 8) | r;
                    }
                    catch
                    {
                        return fallbackBgr;
                    }
                }

                var sheetName = ArgString("sheetName", "");
                var rangeAddress = ArgString("rangeAddress", "");
                var headerBgHex = ArgString("headerBgHex", "#1F4E79");
                var headerTextHex = ArgString("headerTextHex", "#FFFFFF");
                var autoFit = ArgBool("autoFit", true);

                dynamic sheet = string.IsNullOrWhiteSpace(sheetName)
                    ? doc.ActiveSheet
                    : doc.Worksheets[sheetName];
                dynamic rng = string.IsNullOrWhiteSpace(rangeAddress)
                    ? sheet.UsedRange
                    : sheet.Range[rangeAddress];

                Highlight(rng);
                dynamic headerRow = rng.Rows[1];
                headerRow.Font.Bold = true;
                headerRow.Font.Color = ToBgr(headerTextHex, 0xFFFFFF);
                headerRow.Interior.Color = ToBgr(headerBgHex, 0x794E1F);
                rng.Borders.LineStyle = 1;
                if (autoFit)
                {
                    rng.Columns.AutoFit();
                }

                string addr = Convert.ToString((object?)rng.Address) ?? "";
                Print($"Đã chuẩn hóa định dạng bảng vùng {addr}.");
                """,
            SavedByUser = true
        },
    ];
}
