using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>PowerPoint's verified starter tools; <see cref="BundledOfficeToolSeeds.GetAll"/> collects every app's.</summary>
internal static class PowerPointToolSeeds
{
    /// <summary>New objects on every call, like the list they came from.</summary>
    public static IReadOnlyList<SaveToolRequest> All =>
    [
        new SaveToolRequest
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
        },
        new SaveToolRequest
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
        },
        new SaveToolRequest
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
        },
    ];
}
