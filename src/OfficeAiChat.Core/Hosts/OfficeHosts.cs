using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Hosts;

/// <summary>The Office host apps the add-in supports, and the profile of each.</summary>
public static class OfficeHosts
{
    /// <summary>
    /// Every host, in a fixed order: bundled skills and starter tools are listed in this order. The first one is
    /// the default for an unknown app.
    /// </summary>
    public static IReadOnlyList<OfficeHostProfile> All { get; } =
    [
        new WordHostProfile(),
        new ExcelHostProfile(),
        new PowerPointHostProfile(),
    ];

    /// <summary>The host used when the app is unknown (Word, as before host profiles existed).</summary>
    public static OfficeHostProfile Default => All[0];

    public static OfficeHostProfile Get(OfficeAppType appType)
    {
        foreach (var host in All)
        {
            if (host.AppType == appType)
            {
                return host;
            }
        }

        return Default;
    }
}
