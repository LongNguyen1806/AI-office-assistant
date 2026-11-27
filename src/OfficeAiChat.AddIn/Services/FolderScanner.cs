using System.IO;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.AddIn.Services;

/// <summary>
/// Lists the files the pane offers as @mentions: every linked file (any type) and the supported documents at the top
/// of every linked folder.
/// </summary>
internal static class FolderScanner
{
    private static readonly HashSet<string> AllowedExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".pdf", ".txt", ".md", ".csv",
        ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"
    };

    public static string[] ScanSupportedFiles(string? linkedPath, int maxFiles = 50)
    {
        var names = new List<string>();
        foreach (var item in LinkedPaths.Existing(linkedPath))
        {
            if (names.Count >= maxFiles)
            {
                break;
            }

            if (item.IsFile)
            {
                names.Add(Path.GetFileName(item.FullPath));
                continue;
            }

            try
            {
                names.AddRange(Directory.EnumerateFiles(item.FullPath)
                    .Where(f => AllowedExtensions.Contains(Path.GetExtension(f)))
                    .Select(f => Path.GetFileName(f))
                    .Take(maxFiles - names.Count));
            }
            catch
            {
                // Unreadable folder: offer nothing from it.
            }
        }

        return names.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }
}
