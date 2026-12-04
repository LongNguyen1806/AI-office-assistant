using System.Text;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.Core.Hosts;

/// <summary>
/// Everything that is specific to one Office host app, in one place. The shared prompt, MCP tool, skill and tool
/// library code asks the profile (through <see cref="OfficeHosts.Get"/>) instead of switching on the app type, so a
/// new host is a new profile folder plus one line in <see cref="OfficeHosts.All"/>.
/// </summary>
public abstract class OfficeHostProfile
{
    public abstract OfficeAppType AppType { get; }

    /// <summary>Lower-case key: agy workspace folder, tool library folder and skill scope ("excel").</summary>
    public abstract string Key { get; }

    /// <summary>Name shown to the user and in the prompt marker ("Excel").</summary>
    public abstract string DisplayName { get; }

    /// <summary>Name the script tool descriptions use for the open document's app ("EXCEL").</summary>
    public string ScriptAppName => DisplayName.ToUpperInvariant();

    /// <summary>Other names a skill scope may use for this app ("xlsx").</summary>
    public abstract IReadOnlyList<string> ScopeAliases { get; }

    /// <summary>Variable of the app's script toolkit ("xl").</summary>
    public abstract string ToolkitVariable { get; }

    /// <summary>Every public method of the toolkit with its parameters, for the script tool descriptions.</summary>
    public abstract string ToolkitReference { get; }

    /// <summary>The toolkit's read helpers, named in the read-only query tool description.</summary>
    public abstract string QueryHelpers { get; }

    /// <summary>Extra advice appended to the script tool descriptions (for example how to read a large document).</summary>
    public virtual string ScriptTip => string.Empty;

    /// <summary>The app's COM rules in the agent rules file (after the shared C# script rules).</summary>
    public abstract void AppendComRules(StringBuilder sb);

    /// <summary>Bundled skills of this app that are on by default.</summary>
    public virtual IReadOnlyList<BundledSkillDefinition> CoreSkills => [];

    /// <summary>Bundled skills of this app that are off by default.</summary>
    public virtual IReadOnlyList<BundledSkillDefinition> OptionalSkills => [];

    /// <summary>Verified starter tools seeded into the tool library for this app.</summary>
    public virtual IReadOnlyList<SaveToolRequest> ToolSeeds => [];
}
