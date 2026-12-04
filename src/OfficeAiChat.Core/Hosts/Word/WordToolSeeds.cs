using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Word's verified starter tools; <see cref="BundledOfficeToolSeeds.GetAll"/> collects every app's.</summary>
internal static class WordToolSeeds
{
    /// <summary>New objects on every call, like the list they came from.</summary>
    public static IReadOnlyList<SaveToolRequest> All =>
    [
        new SaveToolRequest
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
        },
        new SaveToolRequest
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
        },
        new SaveToolRequest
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
        },
    ];
}
