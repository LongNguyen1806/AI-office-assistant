using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Microsoft Excel: toolkit <c>xl</c>.</summary>
public sealed class ExcelHostProfile : OfficeHostProfile
{
    public override OfficeAppType AppType => OfficeAppType.Excel;

    public override string Key => SkillScope.Excel;

    public override string DisplayName => "Excel";

    public override IReadOnlyList<string> ScopeAliases { get; } = ["xlsx"];

    public override string ToolkitVariable => "xl";

    public override string ToolkitReference => PromptBuilder.ExcelToolkitReference;

    public override string QueryHelpers =>
        "xl.InspectSchema(rangeOrSheet, int? headerRows=null), xl.InspectSheetMetadata(sheetOrWorkbook), xl.QuerySql(string sql, rangeOrSheet), " +
        "xl.FindFormulaErrors(rangeOrSheet), xl.ReconcileTables(leftRangeOrSheet, rightRangeOrSheet, string keyColumn, ...), xl.ReadValues(range), " +
        "xl.LastUsedRow(sheet, int column=1), xl.InspectChart(chart), xl.ColName(int columnIndex), xl.ColIndex(string columnName)";

    public override void AppendComRules(StringBuilder sb) => PromptBuilder.AppendExcelComRules(sb);

    public override IReadOnlyList<BundledSkillDefinition> CoreSkills => ExcelSkills.Core;

    public override IReadOnlyList<BundledSkillDefinition> OptionalSkills => ExcelSkills.Optional;

    public override IReadOnlyList<SaveToolRequest> ToolSeeds => ExcelToolSeeds.All;
}
