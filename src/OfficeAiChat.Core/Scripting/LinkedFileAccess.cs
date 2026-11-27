using System.Text;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Read-only access to the chat's linked folders/files for Office scripts, so data files can be imported into the
/// document in one script without System.IO. Anything outside the linked items is refused (see <see cref="PathPolicy"/>).
/// </summary>
internal static class LinkedFileAccess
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
        if (LinkedPaths.Existing(linkedPath).Count == 0)
        {
            throw new InvalidOperationException("Khung chat chưa liên kết thư mục hoặc file nào.");
        }

        return FileTrash.ListLinked(linkedPath, MaxListedFiles, skipTrash: false);
    }

    public static string ResolveInside(string? linkedPath, string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName))
        {
            throw new ArgumentException("Thiếu tên file.");
        }

        if (LinkedPaths.Existing(linkedPath).Count == 0)
        {
            throw new InvalidOperationException("Khung chat chưa liên kết thư mục hoặc file nào.");
        }

        var full = PathPolicy.Resolve(fileName, linkedPath, forWrite: false);
        if (!File.Exists(full))
        {
            throw new FileNotFoundException($"Không có file '{fileName}' trong thư mục liên kết.");
        }

        return full;
    }
}
