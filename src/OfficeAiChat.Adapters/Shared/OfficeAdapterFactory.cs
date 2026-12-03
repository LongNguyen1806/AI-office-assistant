using System.Windows.Forms;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Resolves the appropriate IOfficeAdapter for the running Office host application.
/// </summary>
public static class OfficeAdapterFactory
{
    /// <param name="boundWindow">Office window hosting the task pane; the adapter then works only on that window's document.</param>
    public static IOfficeAdapter Create(object officeApplication, Control uiDispatcher, object? boundWindow = null)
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
            return new ExcelAdapter(officeApplication, uiDispatcher, boundWindow);
        }

        if (appName.Contains("PowerPoint", StringComparison.OrdinalIgnoreCase))
        {
            return new PowerPointAdapter(officeApplication, uiDispatcher, boundWindow);
        }

        return new WordAdapter(officeApplication, uiDispatcher, boundWindow);
    }
}
