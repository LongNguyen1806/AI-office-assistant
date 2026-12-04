using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Microsoft PowerPoint: toolkit <c>ppt</c>.</summary>
public sealed class PowerPointHostProfile : OfficeHostProfile
{
    public override OfficeAppType AppType => OfficeAppType.PowerPoint;

    public override string Key => SkillScope.PowerPoint;

    public override string DisplayName => "PowerPoint";

    public override IReadOnlyList<string> ScopeAliases { get; } = ["ppt", "pptx"];

    public override string ToolkitVariable => "ppt";

    public override string ToolkitReference => PromptBuilder.PowerPointToolkitReference;

    public override string QueryHelpers => "ppt.InspectSlideLayout(slide=null), ppt.InspectDeckOutline(pres=null), ppt.HexColor(hex)";

    public override void AppendComRules(StringBuilder sb) => PromptBuilder.AppendPowerPointComRules(sb);

    public override IReadOnlyList<BundledSkillDefinition> CoreSkills => PowerPointSkills.Core;

    public override IReadOnlyList<BundledSkillDefinition> OptionalSkills => PowerPointSkills.Optional;

    public override IReadOnlyList<SaveToolRequest> ToolSeeds => PowerPointToolSeeds.All;
}
