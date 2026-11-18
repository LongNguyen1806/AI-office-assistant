using System.Reflection;

namespace OfficeAiChat.UI;

/// <summary>
/// Loads embedded web UI assets for WebView2 hosting.
/// </summary>
public static class UiAssets
{
    public static string LoadIndexHtml()
    {
        var assembly = typeof(UiAssets).Assembly;
        const string resourceName = "OfficeAiChat.UI.Assets.index.html";
        using var stream = assembly.GetManifestResourceStream(resourceName)
            ?? throw new InvalidOperationException($"Embedded UI resource '{resourceName}' not found.");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }
}
