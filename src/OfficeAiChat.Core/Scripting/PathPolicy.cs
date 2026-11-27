namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// The one place that decides whether a path an AI script (or tool) hands to Office or to the file system is allowed:
/// it must resolve inside the chat's linked folder (or be the linked file itself), on a local drive, without
/// symlink/junction hops, alternate data streams or device names. Writes also refuse executable and macro-enabled
/// file types. Returns the normalized full path that should be used instead of the original text.
/// </summary>
public static class PathPolicy
{
    private static readonly HashSet<string> BlockedWriteExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".exe", ".dll", ".com", ".bat", ".cmd", ".ps1", ".psm1", ".vbs", ".vbe", ".js", ".jse", ".wsf", ".wsh",
        ".hta", ".lnk", ".url", ".scr", ".msi", ".msp", ".reg", ".cpl", ".jar", ".sys",
        // Macro-enabled Office files run code when opened.
        ".xlsm", ".xltm", ".xlam", ".xla", ".docm", ".dotm", ".pptm", ".potm", ".ppam", ".ppsm", ".sldm"
    };

    private static readonly HashSet<string> DeviceNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "CON", "PRN", "AUX", "NUL", "CLOCK$",
        "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
    };

    /// <summary>Largest picture a script may insert from anywhere on the machine.</summary>
    public const long MaxImageBytes = 50L * 1024 * 1024;

    private static readonly HashSet<string> ImageExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".jpe", ".gif", ".bmp", ".webp", ".tif", ".tiff"
    };

    /// <summary>
    /// A real picture file on a local drive, wherever it is (the agent's own generated images, the sandbox, a download,
    /// any folder): a picture is inserted as data and runs nothing, so it is not limited to the linked folder.
    /// Refused: network/URL paths (Office would send the Windows sign-in to another machine), files whose first bytes
    /// are not the picture format their extension claims, and files over <see cref="MaxImageBytes"/>.
    /// Returns the full path, or null when the file is not such a picture.
    /// </summary>
    public static string? LocalImagePath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path) || path.IndexOf('\0') >= 0)
        {
            return null;
        }

        var raw = path.Trim().Trim('"');
        if (IsRemoteOrUrl(raw) || !Path.IsPathFullyQualified(raw) || !ImageExtensions.Contains(Path.GetExtension(raw)))
        {
            return null;
        }

        try
        {
            var full = Path.GetFullPath(raw);
            if (full.StartsWith(@"\\", StringComparison.Ordinal))
            {
                return null;
            }

            var info = new FileInfo(full);
            if (!info.Exists || info.Length < 8 || info.Length > MaxImageBytes)
            {
                return null;
            }

            Span<byte> head = stackalloc byte[12];
            using (var stream = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                var read = stream.Read(head);
                head = head[..read];
            }

            return LooksLikeImage(head) ? full : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>PNG, JPEG, GIF, BMP, WebP or TIFF signature.</summary>
    private static bool LooksLikeImage(ReadOnlySpan<byte> h) =>
        (h.Length >= 8 && h[0] == 0x89 && h[1] == 0x50 && h[2] == 0x4E && h[3] == 0x47) ||           // PNG
        (h.Length >= 3 && h[0] == 0xFF && h[1] == 0xD8 && h[2] == 0xFF) ||                            // JPEG
        (h.Length >= 6 && h[0] == 'G' && h[1] == 'I' && h[2] == 'F' && h[3] == '8') ||                // GIF
        (h.Length >= 2 && h[0] == 'B' && h[1] == 'M') ||                                              // BMP
        (h.Length >= 12 && h[0] == 'R' && h[1] == 'I' && h[2] == 'F' && h[3] == 'F' &&
         h[8] == 'W' && h[9] == 'E' && h[10] == 'B' && h[11] == 'P') ||                               // WebP
        (h.Length >= 4 && ((h[0] == 'I' && h[1] == 'I' && h[2] == 42 && h[3] == 0) ||
                           (h[0] == 'M' && h[1] == 'M' && h[2] == 0 && h[3] == 42)));                 // TIFF

    /// <summary>True for text that names a network or URL location (UNC share, file:, http(s)://, device path).</summary>
    public static bool IsRemoteOrUrl(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        var t = text.Trim().Trim('"', '\'');
        return t.StartsWith(@"\\", StringComparison.Ordinal) || t.StartsWith("//", StringComparison.Ordinal) ||
               t.Contains("://", StringComparison.Ordinal) ||
               t.StartsWith("file:", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Resolves <paramref name="path"/> against the linked folder/file and throws <see cref="UnauthorizedAccessException"/>
    /// with an instruction the agent can act on when it is not allowed.
    /// </summary>
    public static string Resolve(string? path, string? linkedPath, bool forWrite)
    {
        if (string.IsNullOrWhiteSpace(path) || path.IndexOf('\0') >= 0)
        {
            throw new UnauthorizedAccessException("Thiếu đường dẫn file.");
        }

        var raw = path.Trim().Trim('"');
        if (IsRemoteOrUrl(raw))
        {
            throw new UnauthorizedAccessException(
                $"Không được dùng đường dẫn mạng/URL '{raw}' trong Office script. Muốn lấy dữ liệu từ web, hãy dùng công cụ web của agent rồi truyền dữ liệu vào script.");
        }

        var items = LinkedPaths.Existing(linkedPath);
        if (items.Count == 0)
        {
            throw new UnauthorizedAccessException(
                "Khung chat chưa liên kết thư mục nên script không được đọc/ghi file. Hãy nhờ người dùng liên kết thư mục làm việc.");
        }

        string full;
        try
        {
            full = Path.IsPathRooted(raw) ? Path.GetFullPath(raw) : ResolveRelative(raw, items);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            throw new UnauthorizedAccessException($"Đường dẫn không hợp lệ: '{raw}'.");
        }

        var owner = LinkedPaths.Owner(items, full);
        if (owner is null)
        {
            var allowed = string.Join("; ", items.Select(i => i.FullPath));
            throw new UnauthorizedAccessException(items.All(i => i.IsFile)
                ? $"Khung chat chỉ liên kết các file: {allowed}; '{raw}' không phải một trong số đó."
                : $"Chỉ được dùng file trong thư mục/file liên kết ({allowed}); '{raw}' nằm ngoài phạm vi này.");
        }

        var root = owner.Root.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var relative = full[root.Length..];
        var segments = relative.Split(Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
        foreach (var segment in segments)
        {
            if (segment.Contains(':') || DeviceNames.Contains(Path.GetFileNameWithoutExtension(segment).TrimEnd('.', ' ')))
            {
                throw new UnauthorizedAccessException($"Tên file/thư mục không hợp lệ: '{segment}'.");
            }
        }

        // No symlink/junction may redirect a path that looks inside the folder to somewhere else.
        var current = root.TrimEnd(Path.DirectorySeparatorChar);
        foreach (var segment in segments)
        {
            current = Path.Combine(current, segment);
            if ((File.Exists(current) || Directory.Exists(current)) &&
                File.GetAttributes(current).HasFlag(FileAttributes.ReparsePoint))
            {
                throw new UnauthorizedAccessException($"Không được dùng liên kết tượng trưng (symlink/junction): '{segment}'.");
            }
        }

        if (forWrite && BlockedWriteExtensions.Contains(Path.GetExtension(full)))
        {
            throw new UnauthorizedAccessException(
                $"Không được tạo file loại '{Path.GetExtension(full)}' (file chạy được hoặc có macro). Hãy lưu dạng .docx/.xlsx/.pptx/.pdf/.csv/.png...");
        }

        return full;
    }

    /// <summary>
    /// A relative path is looked up in every linked folder (and next to every linked file): the first place where it
    /// exists wins; a new file goes into the first linked folder.
    /// </summary>
    private static string ResolveRelative(string raw, IReadOnlyList<LinkedItem> items)
    {
        var candidates = items
            .Select(i => Path.GetFullPath(Path.Combine(i.Root, raw)))
            .Where(c => LinkedPaths.Owner(items, c) is not null)
            .ToList();
        var existing = candidates.FirstOrDefault(c => File.Exists(c) || Directory.Exists(c));
        if (existing is not null)
        {
            return existing;
        }

        var inFolder = candidates.FirstOrDefault(c => LinkedPaths.Owner(items, c) is { IsFile: false });
        return inFolder ?? candidates.FirstOrDefault() ?? Path.GetFullPath(Path.Combine(items[0].Root, raw));
    }
}
