using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Microsoft Word: toolkit <c>wd</c>.</summary>
public sealed class WordHostProfile : OfficeHostProfile
{
    public override OfficeAppType AppType => OfficeAppType.Word;

    public override string Key => SkillScope.Word;

    public override string DisplayName => "Word";

    public override IReadOnlyList<string> ScopeAliases { get; } = ["docx"];

    public override string ToolkitVariable => "wd";

    public override string ToolkitReference => PromptBuilder.WordToolkitReference;

    public override string QueryHelpers =>
        "wd.Outline(int maxItems=200), wd.ReadText(int start=0, int maxChars=4000), wd.InspectStyles(doc=null), wd.InspectTables(doc=null), " +
        "wd.ReadTable(table, int maxRows=100, int maxCols=20), wd.HexColor(hex)";

    // Large documents (DOC/large-document-performance-process.md, section 7): the AI's own code is the remaining
    // way to freeze Word on a big file, so say how to read it in parts and what not to touch.
    public override string ScriptTip =>
        " Tài liệu lớn: đọc theo khối bằng wd.Outline() (đề mục + vị trí ký tự) rồi wd.ReadText(start, maxChars); duyệt đoạn bằng foreach " +
        "hoặc p.Next(), KHÔNG lặp doc.Paragraphs[i] theo chỉ số (Word đếm lại từ đầu mỗi lần, rất chậm). Biểu đồ liên kết file Excel ngoài: " +
        "KHÔNG gọi Chart.SeriesCollection()/ChartData (làm Word treo hoặc đóng).";

    public override void AppendComRules(StringBuilder sb) => PromptBuilder.AppendWordComRules(sb);

    public override IReadOnlyList<BundledSkillDefinition> CoreSkills => WordSkills.Core;

    public override IReadOnlyList<BundledSkillDefinition> OptionalSkills => WordSkills.Optional;

    public override IReadOnlyList<SaveToolRequest> ToolSeeds => WordToolSeeds.All;
}
