using System.Windows.Forms;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Resolves the appropriate IOfficeAdapter for the running Office host application.
/// </summary>
public static class OfficeAdapterFactory
{
    public static IOfficeAdapter Create(object officeApplication, Control uiDispatcher)
    {
        ArgumentNullException.ThrowIfNull(officeApplication);
        ArgumentNullException.ThrowIfNull(uiDispatcher);

        string appName = string.Empty;
        try
        {
            appName = Convert.ToString((object?)((dynamic)officeApplication).Name) ?? string.Empty;
        }
        catch
        {
            // Fall back to WordAdapter if Name property is unavailable.
        }

        if (appName.Contains("Excel", StringComparison.OrdinalIgnoreCase))
        {
            return new ExcelAdapter(officeApplication, uiDispatcher);
        }

        if (appName.Contains("PowerPoint", StringComparison.OrdinalIgnoreCase))
        {
            return new PowerPointAdapter(officeApplication, uiDispatcher);
        }

        return new WordAdapter(officeApplication, uiDispatcher);
    }
}
