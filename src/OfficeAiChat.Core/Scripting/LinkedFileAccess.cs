using System.Text;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Read-only access to the chat's linked folder (or linked file) for Office scripts, so data files can be imported
/// into the document in one script without System.IO. Paths outside the linked folder are refused.
/// </summary>
public static class LinkedFileAccess
{
    public const long MaxFileBytes = 20L * 1024 * 1024;
    private const int MaxListedFiles = 500;

    public static string ReadText(string? linkedPath, string fileName)
    {
        var full = ResolveInside(linkedPath, fileName);
        var info = new FileInfo(full);
        if (info.Length > MaxFileBytes)
        {
            throw new InvalidOperationException($"File {info.Name} lớn hơn {MaxFileBytes / (1024 * 1024)} MB.");
        }

        var bytes = File.ReadAllBytes(full);
        try
        {
            using var reader = new StreamReader(new MemoryStream(bytes), new UTF8Encoding(false, throwOnInvalidBytes: true), detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            return Encoding.Latin1.GetString(bytes); // legacy 8-bit text
        }
    }

    public static string[] List(string? linkedPath)
    {
        var root = RootOf(linkedPath);
        if (File.Exists(linkedPath))
        {
            return [Path.GetFileName(linkedPath)];
        }

        return Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)
            .Select(f => Path.GetRelativePath(root, f))
            .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .Take(MaxListedFiles)
            .ToArray();
    }

    public static string ResolveInside(string? linkedPath, string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName))
        {
            throw new ArgumentException("Thiếu tên file.");
        }

        var root = Path.GetFullPath(RootOf(linkedPath)).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var full = Path.GetFullPath(Path.IsPathRooted(fileName) ? fileName : Path.Combine(root, fileName));
        if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase))
        {
            throw new UnauthorizedAccessException("Chỉ được đọc file nằm trong thư mục liên kết của khung chat.");
        }

        if (File.Exists(linkedPath) && !string.Equals(full, Path.GetFullPath(linkedPath), StringComparison.OrdinalIgnoreCase))
        {
            throw new UnauthorizedAccessException("Khung chat chỉ liên kết một file; chỉ được đọc file đó.");
        }

        if (!File.Exists(full))
        {
            throw new FileNotFoundException($"Không có file '{fileName}' trong thư mục liên kết.");
        }

        return full;
    }

    private static string RootOf(string? linkedPath)
    {
        if (!string.IsNullOrWhiteSpace(linkedPath))
        {
            if (Directory.Exists(linkedPath))
            {
                return linkedPath;
            }

            if (File.Exists(linkedPath) && Path.GetDirectoryName(linkedPath) is { Length: > 0 } dir)
            {
                return dir;
            }
        }

        throw new InvalidOperationException("Khung chat chưa liên kết thư mục hoặc file nào.");
    }
}
