using System.Reflection;

namespace OfficeAiChat.UI;

/// <summary>
/// Loads embedded web UI assets for WebView2 hosting.
/// </summary>
public static class UiAssets
{
    private const string ResourcePrefix = "OfficeAiChat.UI.Assets/";

    private static readonly Lazy<IReadOnlyDictionary<string, string>> AssetMap = new(() =>
    {
        var assembly = typeof(UiAssets).Assembly;
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in assembly.GetManifestResourceNames())
        {
            if (name.StartsWith(ResourcePrefix, StringComparison.Ordinal))
            {
                map[name[ResourcePrefix.Length..]] = name;
            }
        }
        return map;
    });

    public static string LoadIndexHtml()
    {
        if (!TryOpenAsset("index.html", out var stream, out _) || stream is null)
        {
            throw new InvalidOperationException($"Embedded UI resource '{ResourcePrefix}index.html' not found.");
        }

        using (stream)
        using (var reader = new StreamReader(stream))
        {
            return reader.ReadToEnd();
        }
    }

    public static bool TryOpenAsset(string? relativePath, out Stream? stream, out string contentType)
    {
        stream = null;
        contentType = "application/octet-stream";

        var normalized = NormalizePath(relativePath);
        if (normalized is null)
        {
            return false;
        }

        if (!AssetMap.Value.TryGetValue(normalized, out var resourceName))
        {
            return false;
        }

        stream = typeof(UiAssets).Assembly.GetManifestResourceStream(resourceName);
        if (stream is null)
        {
            return false;
        }

        contentType = GetContentType(normalized);
        return true;
    }

    private static string? NormalizePath(string? relativePath)
    {
        var clean = (relativePath ?? string.Empty).Split('?', '#')[0].Replace('\\', '/').TrimStart('/');
        if (string.IsNullOrEmpty(clean))
        {
            return "index.html";
        }

        if (clean.Split('/').Any(seg => seg is "." or ".."))
        {
            return null;
        }

        return clean;
    }

    private static string GetContentType(string path) =>
        Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".html" => "text/html; charset=utf-8",
            ".js" => "application/javascript; charset=utf-8",
            ".css" => "text/css; charset=utf-8",
            ".woff2" => "font/woff2",
            ".svg" => "image/svg+xml",
            ".png" => "image/png",
            ".json" => "application/json; charset=utf-8",
            _ => "application/octet-stream"
        };
}
