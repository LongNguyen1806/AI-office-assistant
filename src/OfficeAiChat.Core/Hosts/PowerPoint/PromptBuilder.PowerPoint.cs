using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Prompts;

public static partial class PromptBuilder
{
    /// <summary>
    /// Every public method of the PowerPoint helper <c>ppt</c> (OfficeAiChat.Adapters.Scripting.PowerPointScriptToolkit).
    /// A unit test keeps this list in sync with the class.
    /// </summary>
    public const string PowerPointToolkitReference =
        "DANH MỤC HÀM ppt (PowerPoint) — đọc trước khi viết script; việc nào có hàm thì GỌI HÀM, không tự viết lại:\n" +
        "[Xem] ppt.InspectDeckOutline(pres=null) → string dàn ý cả bài; " +
        "ppt.InspectSlideLayout(slide=null) → string lỗi bố cục (OVERLAP, OUT_OF_BOUNDS, TEXT_OVERFLOW = chữ tràn khung, TEXT_OFF_SLIDE) — gọi sau khi dựng slide.\n" +
        "[Slide] ppt.AddSlide(int? insertAt=null, int layout=12, string? title=null) → slide (có title mà layout trống thì tự dùng Title Only); " +
        "ppt.DuplicateSlide(int slideIndex) → slide; ppt.SetSlideBackground(slide, string colorHex); ppt.SetNotes(slide, string notesText): ghi chú người nói.\n" +
        "[Nội dung] muốn chữ → ppt.AddTextBox; khối màu/hình có chữ → ppt.AddStyledShape; bảng → ppt.AddStyledTable (không dựng bảng bằng ô chữ).\n" +
        "[Bố cục] muốn căn thẳng/chia đều → ppt.AlignShapes, ppt.DistributeShapes (không tự tính tọa độ từng hình).\n" +
        "[Cả bài] muốn đổi phông/cỡ tối thiểu/màu chữ toàn bộ → ppt.RestyleDeckFonts; ppt.HexColor(string hex) → màu OLE.\n" +
        "Chữ ký đầy đủ: " +
        "ppt.AddTextBox(slide, double left, double top, double width, double height, string text, fontName=null, float? fontSize=null, bool bold=false, colorHex=null, int alignment=1, bool wordWrap=true) → shape; " +
        "ppt.AddStyledShape(slide, int autoShapeType, double left, double top, double width, double height, fillHex=null, lineHex=null, float? lineWeightPt=null, text=null, fontName=null, float? fontSize=null, bool bold=false, textColorHex=null) → shape; " +
        "ppt.AddStyledTable(slide, double left, double top, double width, double height, string[] headers, string[][] rows, headerBgHex=\"#1F4E79\", headerTextHex=\"#FFFFFF\", bodyBgHex=\"#FFFFFF\", stripeBgHex=\"#F4F7FA\", fontName=null, float fontSize=12f) → shape (tối đa 74 dòng dữ liệu; nhiều hơn thì chia slide); " +
        "ppt.AlignShapes(slide, string[] shapeNames, string mode); " +
        "ppt.DistributeShapes(slide, string[] shapeNames, bool horizontal=true, double? gapPt=null); " +
        "ppt.RestyleDeckFonts(string fontName, float? minFontSize=null, string? textColorHex=null, pres=null) → count.";

    /// <summary>COM rules for PowerPoint in the [HƯỚNG DẪN VIẾT CODE C#] block of the rules file.</summary>
    internal static void AppendPowerPointComRules(StringBuilder sb)
    {
        sb.AppendLine("- COM PowerPoint: app = PowerPoint.Application, doc = ActivePresentation, targetRange = TextRange ghim/Selection, bộ công cụ `ppt` (chỉ có `ppt`).");
        sb.AppendLine("  * KIỂU: cờ là MsoTriState int (-1 bật, 0 tắt, -2 trộn): `.Font.Bold`/`.Italic`, `.Visible`, `shape.HasTable`/`.HasChart`/`.HasTextFrame`, `.TextFrame.HasText` — gán -1/0, kiểm tra bằng `ComBool(...)`; `.Left/.Top/.Width/.Height` là float (pt); `.Font.Color.RGB` là BGR.");
        sb.AppendLine("  * BẪY: bảng dùng `ppt.AddStyledTable` (tối đa 74 dòng dữ liệu, dài hơn thì chia slide), không tự AddTable rồi ghi từng ô; chỉ số Slides/Shapes/Cell từ 1. Ưu tiên `ppt.*` (skill `powerpoint-advanced`; kiểm tra tràn/đè bằng `ppt.InspectSlideLayout`).");
        sb.AppendLine("  * Truy cập: `doc.Slides[i]`, `slide.Shapes[name]`, `.TextFrame.TextRange.Text`, `.Font.Bold = -1`, `shape.HasTable != 0` (`shape.Table.Cell(r, c).Shape.TextFrame.TextRange`), `shape.GroupItems`, `shape.SmartArt.AllNodes`, `shape.Chart`, `slide.NotesPage.Shapes`.");
    }
}
