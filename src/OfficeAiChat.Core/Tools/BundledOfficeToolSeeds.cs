using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Hosts;

namespace OfficeAiChat.Core.Tools;

/// <summary>
/// Built-in verified starter tools bundled with OfficeAiChat for Word, Excel, and PowerPoint.
/// Seeded once per version via marker file so user edits and deletions are always respected.
/// </summary>
public static class BundledOfficeToolSeeds
{
    public const int CurrentSeedVersion = 1;

    /// <summary>Every app's starter tools, in <see cref="OfficeHosts.All"/> order.</summary>
    public static IReadOnlyList<(OfficeAppType AppType, SaveToolRequest Request)> GetAll() =>
        OfficeHosts.All.SelectMany(h => h.ToolSeeds.Select(r => (h.AppType, r))).ToList();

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
