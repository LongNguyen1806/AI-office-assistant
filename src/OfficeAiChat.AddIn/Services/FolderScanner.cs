using System.IO;

namespace OfficeAiChat.AddIn.Services;

/// <summary>
/// Scans linked document folders or single linked files for supported reference files.
/// </summary>
internal static class FolderScanner
{
    private static readonly HashSet<string> AllowedExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".pdf", ".txt", ".md", ".csv"
    };

    public static string[] ScanSupportedFiles(string? linkedPath, int maxFiles = 50)
    {
        if (string.IsNullOrWhiteSpace(linkedPath))
        {
            return [];
        }

        if (File.Exists(linkedPath))
        {
            var fileName = Path.GetFileName(linkedPath);
            return string.IsNullOrWhiteSpace(fileName) ? [] : [fileName];
        }

        if (!Directory.Exists(linkedPath))
        {
            return [];
        }

        try
        {
            return Directory.EnumerateFiles(linkedPath)
                .Where(f => AllowedExtensions.Contains(Path.GetExtension(f)))
                .Select(Path.GetFileName)
                .Where(n => n is not null)
                .Cast<string>()
                .Take(maxFiles)
                .ToArray();
        }
        catch
        {
            return [];
        }
    }
}
