using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Tools;

/// <summary>
/// Built-in verified starter tools bundled with OfficeAiChat for Word, Excel, and PowerPoint.
/// Seeded once per version via marker file so user edits and deletions are always respected.
/// </summary>
public static class BundledOfficeToolSeeds
{
    public const int CurrentSeedVersion = 1;

    public static IReadOnlyList<(OfficeAppType AppType, SaveToolRequest Request)> GetAll() =>
    [
        // ---------------- WORD (3) ----------------
        (OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "word-audit-structure",
            Name = "Kiểm tra cấu trúc Style & Bảng Word",
            Description = "Quét nhanh khổ giấy, lề trang, phân bố Heading/Font và toàn bộ cấu trúc bảng trong tài liệu.",
            Tags = ["word", "kiem-tra", "style", "bang", "audit"],
            Kind = ToolExecutionKind.ReadQuery,
            ReuseRationale = "Mọi tác vụ rà soát hoặc chuẩn hóa văn bản Word đều cần nắm cấu trúc style và bảng trước khi sửa.",
            Code = """
                Print(wd!.InspectStyles(doc));
                Print("\n--- Bảng biểu ---\n" + wd.InspectTables(doc));
                """,
            SavedByUser = true
        }),
        (OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "word-format-nd30",
            Name = "Chuẩn hóa văn bản hành chính (NĐ 30)",
            Description = "Thiết lập lề trang (mặc định trên/dưới 2cm, trái 3cm, phải 1.5cm) và chuẩn hóa font, cỡ chữ, giãn dòng toàn tài liệu.",
            Tags = ["word", "nghi-dinh-30", "hanh-chinh", "le-trang", "font", "dinh-dang"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "fontName", Type = "string", Description = "Tên font chữ (mặc định Times New Roman).", Required = false, DefaultValue = "Times New Roman" },
                new ToolParameterSpec { Name = "fontSize", Type = "number", Description = "Cỡ chữ pt (mặc định 13).", Required = false, DefaultValue = 13.0 },
                new ToolParameterSpec { Name = "topCm", Type = "number", Description = "Lề trên cm (mặc định 2.0).", Required = false, DefaultValue = 2.0 },
                new ToolParameterSpec { Name = "bottomCm", Type = "number", Description = "Lề dưới cm (mặc định 2.0).", Required = false, DefaultValue = 2.0 },
                new ToolParameterSpec { Name = "leftCm", Type = "number", Description = "Lề trái cm (mặc định 3.0).", Required = false, DefaultValue = 3.0 },
                new ToolParameterSpec { Name = "rightCm", Type = "number", Description = "Lề phải cm (mặc định 1.5).", Required = false, DefaultValue = 1.5 },
                new ToolParameterSpec { Name = "landscape", Type = "boolean", Description = "Xoay khổ ngang nếu true (mặc định false).", Required = false, DefaultValue = false },
                new ToolParameterSpec { Name = "lineSpacing", Type = "number", Description = "Giãn dòng multiple (mặc định 1.15).", Required = false, DefaultValue = 1.15 }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["fontName"] = "Times New Roman",
                ["fontSize"] = 13,
                ["topCm"] = 2.0,
                ["bottomCm"] = 2.0,
                ["leftCm"] = 3.0,
                ["rightCm"] = 1.5,
                ["landscape"] = false,
                ["lineSpacing"] = 1.15
            },
            ReuseRationale = "Chuẩn hóa lề trang và font chữ văn bản hành chính là thao tác lặp lại thường xuyên trên Word.",
            Code = """
                var fontName = ArgString("fontName", "Times New Roman");
                var fontSize = (float)ArgNumber("fontSize", 13.0);
                var topCm = ArgNumber("topCm", 2.0);
                var bottomCm = ArgNumber("bottomCm", 2.0);
                var leftCm = ArgNumber("leftCm", 3.0);
                var rightCm = ArgNumber("rightCm", 1.5);
                var landscape = ArgBool("landscape", false);
                var lineSpacing = (float)ArgNumber("lineSpacing", 1.15);

                wd!.SetPageMarginsCm(topCm, bottomCm, leftCm, rightCm, landscape, doc);
                wd.FormatRange(doc.Content, fontName: fontName, fontSize: fontSize, lineSpacingMultiple: lineSpacing);
                Print($"Đã chuẩn hóa lề ({topCm}/{bottomCm}/{leftCm}/{rightCm} cm) và định dạng {fontName} {fontSize}pt, giãn dòng {lineSpacing}.");
                """,
            SavedByUser = true,
            StartDisabled = true
        }),
        (OfficeAppType.Word, new SaveToolRequest
        {
            ToolId = "word-style-all-tables",
            Name = "Làm đẹp đồng loạt toàn bộ bảng Word",
            Description = "Đồng bộ đường viền, màu nền tiêu đề, dòng xen kẽ, font và tự căn độ rộng cửa sổ cho mọi bảng trong tài liệu.",
            Tags = ["word", "bang", "table", "dinh-dang", "lam-dep"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "headerBgHex", Type = "string", Description = "Màu nền hàng tiêu đề hex (mặc định #1F4E79).", Required = false, DefaultValue = "#1F4E79" },
                new ToolParameterSpec { Name = "headerTextHex", Type = "string", Description = "Màu chữ hàng tiêu đề hex (mặc định #FFFFFF).", Required = false, DefaultValue = "#FFFFFF" },
                new ToolParameterSpec { Name = "stripeBgHex", Type = "string", Description = "Màu nền dòng chẵn hex (mặc định #F4F7FA).", Required = false, DefaultValue = "#F4F7FA" },
                new ToolParameterSpec { Name = "fontName", Type = "string", Description = "Tên font cho bảng (bỏ trống để giữ nguyên).", Required = false, DefaultValue = "" },
                new ToolParameterSpec { Name = "fontSize", Type = "number", Description = "Cỡ chữ bảng pt (0 để giữ nguyên).", Required = false, DefaultValue = 0 },
                new ToolParameterSpec { Name = "repeatHeader", Type = "boolean", Description = "Lặp lại dòng tiêu đề khi qua trang.", Required = false, DefaultValue = true },
                new ToolParameterSpec { Name = "autoFitWindow", Type = "boolean", Description = "Tự co giãn vừa khung trang.", Required = false, DefaultValue = true }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["headerBgHex"] = "#1F4E79",
                ["headerTextHex"] = "#FFFFFF",
                ["stripeBgHex"] = "#F4F7FA",
                ["repeatHeader"] = true,
                ["autoFitWindow"] = true
            },
            ReuseRationale = "Báo cáo và hợp đồng Word thường chứa nhiều bảng cần định dạng thống nhất một lần.",
            Code = """
                var headerBgHex = ArgString("headerBgHex", "#1F4E79");
                var headerTextHex = ArgString("headerTextHex", "#FFFFFF");
                var stripeBgHex = ArgString("stripeBgHex", "#F4F7FA");
                var fontName = ArgString("fontName", "");
                var fontSize = ArgNumber("fontSize", 0);
                var repeatHeader = ArgBool("repeatHeader", true);
                var autoFitWindow = ArgBool("autoFitWindow", true);

                int count = Convert.ToInt32((object?)doc.Tables.Count);
                for (int i = 1; i <= count; i++)
                {
                    wd!.StyleTable(
                        doc.Tables[i],
                        headerBgHex: headerBgHex,
                        headerTextHex: headerTextHex,
                        stripeBgHex: stripeBgHex,
                        fontName: string.IsNullOrWhiteSpace(fontName) ? null : fontName,
                        fontSize: fontSize > 0 ? (float?)fontSize : null,
                        repeatHeader: repeatHeader,
                        autoFitWindow: autoFitWindow);
                }
                Print($"Đã định dạng đồng bộ {count} bảng trong tài liệu Word.");
                """,
            SavedByUser = true
        }),

        // ---------------- EXCEL (3) ----------------
        (OfficeAppType.Excel, new SaveToolRequest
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
        }),
        (OfficeAppType.Excel, new SaveToolRequest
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
        }),
        (OfficeAppType.Excel, new SaveToolRequest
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
        }),

        // ---------------- POWERPOINT (3) ----------------
        (OfficeAppType.PowerPoint, new SaveToolRequest
        {
            ToolId = "ppt-audit-slide-layout",
            Name = "Kiểm tra lỗi bố cục Slide & Outline",
            Description = "Phát hiện tự động shape bị tràn mép slide (OUT_OF_BOUNDS), hộp chữ chồng đè nhau (OVERLAP) và đọc dàn ý toàn bài trình chiếu.",
            Tags = ["powerpoint", "slide", "bo-cuc", "layout", "kiem-tra", "tran-mep", "de-chu"],
            Kind = ToolExecutionKind.ReadQuery,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "slideIndex", Type = "integer", Description = "Số thứ tự slide cần soi (0 = slide đang mở + toàn deck).", Required = false, DefaultValue = 0 }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["slideIndex"] = 0
            },
            ReuseRationale = "Soi bố cục và cảnh báo tràn mép/đè chữ trước hoặc sau khi chỉnh sửa giúp slide sạch đẹp ngay.",
            Code = """
                var slideIndex = ArgInt("slideIndex", 0);
                if (slideIndex > 0)
                {
                    Print(ppt!.InspectSlideLayout(doc.Slides[slideIndex]));
                }
                else
                {
                    Print(ppt!.InspectSlideLayout());
                }

                Print("\n--- Dàn ý bài trình chiếu ---\n" + ppt.InspectDeckOutline(doc));
                """,
            SavedByUser = true
        }),
        (OfficeAppType.PowerPoint, new SaveToolRequest
        {
            ToolId = "ppt-restyle-deck-fonts",
            Name = "Đồng bộ font & cỡ chữ toàn Deck",
            Description = "Thay thế font chữ đồng loạt trên mọi slide, tùy chọn nâng cỡ chữ tối thiểu và chuẩn hóa màu chữ.",
            Tags = ["powerpoint", "font", "dong-bo", "style", "slide"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "fontName", Type = "string", Description = "Tên font đồng bộ (mặc định Segoe UI).", Required = true, DefaultValue = "Segoe UI" },
                new ToolParameterSpec { Name = "minFontSize", Type = "number", Description = "Cỡ chữ tối thiểu pt (0 = không ép nâng cỡ).", Required = false, DefaultValue = 0 },
                new ToolParameterSpec { Name = "textColorHex", Type = "string", Description = "Màu chữ hex mới (bỏ trống để giữ màu cũ).", Required = false, DefaultValue = "" }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["fontName"] = "Segoe UI",
                ["minFontSize"] = 14
            },
            ReuseRationale = "Deck tổng hợp từ nhiều nguồn hay bị lệch font và chữ quá nhỏ; công cụ này chuẩn hóa toàn bộ trong một lượt.",
            Code = """
                var fontName = ArgString("fontName", "Segoe UI");
                var minFontSize = ArgNumber("minFontSize", 0);
                var textColorHex = ArgString("textColorHex", "");

                int updated = ppt!.RestyleDeckFonts(
                    fontName,
                    minFontSize > 0 ? (float?)minFontSize : null,
                    string.IsNullOrWhiteSpace(textColorHex) ? null : textColorHex,
                    doc);
                Print($"Đã đồng bộ font '{fontName}' cho {updated} shape trên toàn bài trình chiếu.");
                """,
            SavedByUser = true
        }),
        (OfficeAppType.PowerPoint, new SaveToolRequest
        {
            ToolId = "ppt-align-distribute-shapes",
            Name = "Căn thẳng hàng & chia đều Shape Slide",
            Description = "Căn thẳng hàng (top/middle/bottom/left/center/right/same_width/same_height/center_on_slide) và phân bố đều khoảng cách các shape theo tên.",
            Tags = ["powerpoint", "can-chinh", "align", "distribute", "shape", "bo-cuc"],
            Kind = ToolExecutionKind.WriteScript,
            ParametersSchema =
            [
                new ToolParameterSpec { Name = "shapeNames", Type = "array", Description = "Danh sách tên shape cần căn chỉnh trên slide.", Required = true },
                new ToolParameterSpec { Name = "slideIndex", Type = "integer", Description = "Số slide (0 = slide đang mở).", Required = false, DefaultValue = 0 },
                new ToolParameterSpec { Name = "alignMode", Type = "string", Description = "Chế độ căn: top, middle, bottom, left, center, right, same_width, same_height, center_on_slide (để trống nếu bỏ qua).", Required = false, DefaultValue = "top" },
                new ToolParameterSpec { Name = "distribute", Type = "boolean", Description = "Phân bố đều khoảng cách giữa các shape.", Required = false, DefaultValue = true },
                new ToolParameterSpec { Name = "horizontal", Type = "boolean", Description = "Phân bố theo chiều ngang (false = theo chiều dọc).", Required = false, DefaultValue = true },
                new ToolParameterSpec { Name = "gapPt", Type = "number", Description = "Khoảng hở cố định theo pt (-1 = chia đều tự động).", Required = false, DefaultValue = -1 }
            ],
            SampleArgs = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["shapeNames"] = new[] { "Card 1", "Card 2", "Card 3" },
                ["alignMode"] = "top",
                ["distribute"] = true,
                ["horizontal"] = true
            },
            ReuseRationale = "Căn hàng và chia đều các card/hộp nội dung là thao tác thiết kế slide lặp lại nhiều nhất.",
            Code = """
                var shapeNames = ArgStringArray("shapeNames");
                if (shapeNames.Length == 0)
                {
                    throw new ArgumentException("Cần truyền danh sách tên shape qua tham số shapeNames.");
                }

                var slideIndex = ArgInt("slideIndex", 0);
                var alignMode = ArgString("alignMode", "top");
                var distribute = ArgBool("distribute", true);
                var horizontal = ArgBool("horizontal", true);
                var gapPt = ArgNumber("gapPt", -1);

                dynamic slide = slideIndex > 0
                    ? doc.Slides[slideIndex]
                    : app.ActiveWindow.View.Slide;

                if (!string.IsNullOrWhiteSpace(alignMode))
                {
                    ppt!.AlignShapes(slide, shapeNames, alignMode);
                }

                if (distribute && shapeNames.Length >= 2)
                {
                    ppt!.DistributeShapes(
                        slide,
                        shapeNames,
                        horizontal: horizontal,
                        gapPt: gapPt >= 0 ? (double?)gapPt : null);
                }

                Print($"Đã căn chỉnh {shapeNames.Length} shape (align='{alignMode}', distribute={distribute}).");
                """,
            SavedByUser = true
        })
    ];

    public static int SeedIfNeeded(OfficeToolLibraryStore store)
    {
        ArgumentNullException.ThrowIfNull(store);
        return store.SeedBundledToolsIfNeeded(CurrentSeedVersion, GetAll());
    }

    public static int RestoreMissing(OfficeToolLibraryStore store, OfficeAppType? appType = null)
    {
        ArgumentNullException.ThrowIfNull(store);
        return store.SeedMissingTools(GetAll(), appType);
    }
}
