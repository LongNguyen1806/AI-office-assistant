namespace OfficeAiChat.Core.Scripting;

/// <summary>One linked item: a folder (everything inside it) or a single file (only that file).</summary>
public sealed record LinkedItem(string FullPath, bool IsFile)
{
    /// <summary>The folder the item lives in: the folder itself, or the file's parent folder.</summary>
    public string Root => IsFile ? System.IO.Path.GetDirectoryName(FullPath)! : FullPath;
}

/// <summary>
/// A chat can link several folders and files. They are stored as one string joined with '|' — a character Windows
/// never allows in a path — so a session saved by an older version (one path) still reads as a one-item list, and
/// every API that carried "the linked path" carries the whole set unchanged.
/// </summary>
public static class LinkedPaths
{
    public const char Separator = '|';

    /// <summary>The paths in the set (trimmed, without duplicates), whether or not they still exist.</summary>
    public static IReadOnlyList<string> Split(string? value) =>
        string.IsNullOrWhiteSpace(value)
            ? []
            : value.Split(Separator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

    public static string? Join(IEnumerable<string> paths)
    {
        var list = paths.Where(p => !string.IsNullOrWhiteSpace(p)).Select(p => p.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        return list.Count == 0 ? null : string.Join(Separator, list);
    }

    /// <summary>Adds a path (no-op when already linked). A folder already covered by a linked folder is still kept.</summary>
    public static string? Add(string? value, string path) => Join(Split(value).Append(path));

    public static string? Remove(string? value, string path) =>
        Join(Split(value).Where(p => !string.Equals(p, path?.Trim(), StringComparison.OrdinalIgnoreCase)));

    /// <summary>The linked items that exist on disk, as full paths (folders first keep their order).</summary>
    public static IReadOnlyList<LinkedItem> Existing(string? value)
    {
        var items = new List<LinkedItem>();
        foreach (var p in Split(value))
        {
            try
            {
                if (p.IndexOf('\0') >= 0 || !System.IO.Path.IsPathRooted(p))
                {
                    continue;
                }

                if (Directory.Exists(p))
                {
                    items.Add(new LinkedItem(System.IO.Path.GetFullPath(p).TrimEnd(System.IO.Path.DirectorySeparatorChar), false));
                }
                else if (File.Exists(p))
                {
                    items.Add(new LinkedItem(System.IO.Path.GetFullPath(p), true));
                }
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
            {
                // Malformed entry: ignore it.
            }
        }

        return items;
    }

    /// <summary>
    /// The linked item that allows <paramref name="fullPath"/>: a linked file equal to it, or the most specific linked
    /// folder containing it. Null when the path is outside every linked item.
    /// </summary>
    public static LinkedItem? Owner(IReadOnlyList<LinkedItem> items, string fullPath)
    {
        var file = items.FirstOrDefault(i => i.IsFile && string.Equals(i.FullPath, fullPath, StringComparison.OrdinalIgnoreCase));
        if (file is not null)
        {
            return file;
        }

        return items
            .Where(i => !i.IsFile && IsUnder(fullPath, i.FullPath))
            .OrderByDescending(i => i.FullPath.Length)
            .FirstOrDefault();
    }

    public static LinkedItem? Owner(string? value, string fullPath) => Owner(Existing(value), fullPath);

    /// <summary>The folder used for relative paths and as the default work folder: the first linked folder, else the first file's folder.</summary>
    public static string? PrimaryDirectory(string? value)
    {
        var items = Existing(value);
        return items.FirstOrDefault(i => !i.IsFile)?.FullPath ?? items.FirstOrDefault()?.Root;
    }

    /// <summary>Folders the agent needs access to: every linked folder, and the folder of every linked file.</summary>
    public static IReadOnlyList<string> Directories(string? value) =>
        Existing(value).Select(i => i.Root).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

    public static bool IsUnder(string fullPath, string folder)
    {
        var root = folder.TrimEnd(System.IO.Path.DirectorySeparatorChar) + System.IO.Path.DirectorySeparatorChar;
        return fullPath.StartsWith(root, StringComparison.OrdinalIgnoreCase);
    }
}
