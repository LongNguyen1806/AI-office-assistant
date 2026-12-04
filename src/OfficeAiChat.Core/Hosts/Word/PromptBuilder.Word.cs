using System.Text;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Prompts;

public static partial class PromptBuilder
{
    /// <summary>
    /// Every public method of the Word helper <c>wd</c> (OfficeAiChat.Adapters.Scripting.WordScriptToolkit).
    /// A unit test keeps this list in sync with the class.
    /// </summary>
    public const string WordToolkitReference =
        "DANH MỤC HÀM wd (Word) — đọc trước khi viết script; việc nào có hàm thì GỌI HÀM, không tự viết lại:\n" +
        "[Xem tài liệu] wd.Outline(int maxItems=200, doc=null) → string mục lục (mỗi dòng \"[start] H{cấp} chữ\"); " +
        "wd.ReadText(int start=0, int maxChars=4000, doc=null) → string (kết thúc [next=N] nếu còn); " +
        "wd.InspectStyles(doc=null) → string style đang dùng; wd.InspectTables(doc=null) → string danh sách bảng; wd.ReadTable(table, int maxRows=100, int maxCols=20) → string[,].\n" +
        "[Viết nội dung] muốn chèn nhiều đoạn/heading/danh sách/bảng → wd.InsertMarkdown (dưới), không tự Add từng đoạn; " +
        "muốn thay chữ → wd.ReplaceAll; wd.ApplyHeading(range, int level, string? text=null): đặt heading cấp N.\n" +
        "[Bảng] muốn bảng mới đẹp → wd.CreateStyledTable; bảng có sẵn → wd.StyleTable.\n" +
        "[Định dạng] wd.FormatRange: phông, cỡ, đậm, màu, căn lề, giãn dòng một lệnh; wd.HexColor(string hex) → màu OLE.\n" +
        "[Trang] wd.SetPageMarginsCm, wd.SetHeaderFooter (đầu/chân trang, số trang), wd.InsertToc (mục lục tự động).\n" +
        "Chữ ký đầy đủ: " +
        "wd.SetPageMarginsCm(double topCm=2.0, double bottomCm=2.0, double leftCm=3.0, double rightCm=1.5, bool landscape=false, doc=null); " +
        "wd.FormatRange(range, string? fontName=null, float? fontSize=null, bool? bold=null, bool? italic=null, bool? underline=null, string? colorHex=null, int? alignment=null, float? lineSpacingMultiple=null, float? spaceBeforePt=null, float? spaceAfterPt=null, float? firstLineIndentCm=null); " +
        "wd.ApplyHeading(range, int level, string? text=null); " +
        "wd.CreateStyledTable(range, string[] headers, string[][] rows, headerBgHex=\"#1F4E79\", headerTextHex=\"#FFFFFF\", stripeBgHex=\"#F4F7FA\", fontName=null, float? fontSize=null, bool autoFitWindow=true, double[]? columnWidthsPercent=null) → table (range có chữ thì bảng được chèn vào đoạn mới ngay sau, không xóa chữ; columnWidthsPercent = độ rộng từng cột theo %, tổng lớn hơn 100 tự co về 100); " +
        "wd.StyleTable(table, headerBgHex=\"#1F4E79\", headerTextHex=\"#FFFFFF\", stripeBgHex=\"#F4F7FA\", fontName=null, float? fontSize=null, bool repeatHeader=true, bool autoFitWindow=true); " +
        "wd.ReplaceAll(string findText, string replaceText, bool matchCase=false, bool matchWholeWord=false, scopeRange=null) → số chỗ đã thay (nội dung thay dài bao nhiêu cũng được, ký tự ^ giữ nguyên); " +
        "wd.SetHeaderFooter(string? headerText=null, string? footerText=null, bool addPageNumbers=false, int pageNumberAlignment=2, bool differentFirstPage=false, doc=null); " +
        "wd.InsertToc(range, int upperLevel=1, int lowerLevel=3, bool includePageNumbers=true); " +
        "wd.InsertMarkdown(string markdown, after=null, bool replaceDocument=false, string? fontName=null, float? fontSize=null, string? textColorHex=null, string? headingColorHex=null, float? lineSpacingMultiple=null, float? spaceAfterPt=null, bool justify=false, doc=null) → tóm tắt " +
        "(viết nội dung bằng Markdown: # heading, đoạn, - / 1. danh sách (thụt 2 dấu cách = cấp con), > trích dẫn, bảng | a | b |, **đậm**, *nghiêng*, `code` (Consolas nền xám), khối ```lang ... ``` (mỗi dòng code một đoạn Consolas nền xám, giữ thụt lề), dòng \\pagebreak; mặc định chèn cuối tài liệu, after = chèn sau đoạn chứa range đó).";

    /// <summary>COM rules for Word in the [HƯỚNG DẪN VIẾT CODE C#] block of the rules file.</summary>
    internal static void AppendWordComRules(StringBuilder sb)
    {
        sb.AppendLine("- COM Word: app = Word.Application, doc = ActiveDocument, targetRange = Range ghim/Selection.Range, bộ công cụ `wd` (chỉ có `wd`).");
        sb.AppendLine("  * KIỂU: `.Font.Bold`/`.Italic`/`.Hidden`/`.ParagraphFormat.KeepTogether` là int (-1 bật, 0 tắt, 9999999 trộn) — gán -1/0; `.Font.Size`/`.Name` trả 9999999 / \"\" khi trộn; `.Range.Text` kết thúc `\\r` (ô bảng `\\r\\a`); `.Start/.End/.Count` là int; `range.Information(n)`: bool với n=12 (trong bảng), int với n=1/3 (số trang); `doc.Bookmarks.Exists(name)` là bool; `p.OutlineLevel` là int (1–9, 10=thân bài).");
        sb.AppendLine("  * BẪY: đọc tên style bằng `p.Style.NameLocal` hoặc `wd.InspectStyles()` (không get_Style()); bảng có ô gộp dùng `wd.ReadTable(tbl)` hoặc `tbl.Cell(r, c)` trong try/catch; độ rộng cột dùng `wd.CreateStyledTable(..., columnWidthsPercent)` (% tổng >100 tự co về 100) hoặc `PreferredWidthType = 2` (`PreferredWidth` = 0–100%); tài liệu dài duyệt `foreach (dynamic p in doc.Paragraphs)` thay `doc.Paragraphs[i]`.");
        sb.AppendLine("  * Ưu tiên `wd.*` (skill `word-advanced`). SOẠN NỘI DUNG mới: dùng MỘT lệnh `wd.InsertMarkdown(md, ...)` rồi mới tinh chỉnh FormatRange/StyleTable nếu cần.");
        sb.AppendLine("  * Hằng số: Alignment 0=Trái/1=Giữa/2=Phải/3=Đều; Underline 1=Đơn/0=Tắt; LineSpacingRule 0=Single/1=1.5/2=Double/5=Multiple (`LineSpacing = 12f * hệ_số`); `Font.Color` (BGR: r+(g<<8)+(b<<16); Đỏ=255, Xanh=16711680, Đen=0, Tự động=-16777216).");
        sb.AppendLine("  * Bảng: `wd.CreateStyledTable(...)` (bảng mới) / `wd.StyleTable(tbl)` (bảng có sẵn), không tự Tables.Add rồi ghi từng ô; phần tử: `doc.Sections[1].Headers[1]`/`Footers[1]`, `doc.Footnotes`, `doc.Endnotes`, `doc.Revisions`, `doc.Shapes`, `doc.OMaths`, `doc.Comments.Add(targetRange, \"...\")`.");
    }
}
