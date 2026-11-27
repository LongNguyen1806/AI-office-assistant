using System.Text;

namespace OfficeAiChat.Core.Scripting;

public enum FileChangeKind
{
    Created,
    Overwritten,
    Deleted,
    Moved
}

/// <summary>One file change made for the agent. <see cref="TrashCopy"/> holds the previous content (if any).</summary>
public sealed record FileChange(FileChangeKind Kind, string Path, string? TrashCopy, string? MovedFrom = null);

/// <summary>File changes of one chat turn, in order, so Undo can revert them (newest first).</summary>
public sealed class FileJournal
{
    private readonly List<FileChange> _changes = [];
    private readonly object _lock = new();

    public IReadOnlyList<FileChange> Changes
    {
        get { lock (_lock) return _changes.ToList(); }
    }

    public int Count
    {
        get { lock (_lock) return _changes.Count; }
    }

    public void Add(FileChange change)
    {
        lock (_lock) _changes.Add(change);
    }

    /// <summary>Reverts every change (newest first). Previous versions come back from the trash; created files go to the trash.</summary>
    public int Revert(string? linkedPath)
    {
        List<FileChange> changes;
        lock (_lock)
        {
            changes = _changes.ToList();
            _changes.Clear();
        }

        var reverted = 0;
        for (var i = changes.Count - 1; i >= 0; i--)
        {
            var c = changes[i];
            try
            {
                switch (c.Kind)
                {
                    case FileChangeKind.Created:
                        if (File.Exists(c.Path)) FileTrash.Preserve(c.Path, linkedPath, move: true);
                        break;
                    case FileChangeKind.Overwritten:
                    case FileChangeKind.Deleted:
                        if (c.TrashCopy is not null && File.Exists(c.TrashCopy))
                        {
                            Directory.CreateDirectory(Path.GetDirectoryName(c.Path)!);
                            File.Copy(c.TrashCopy, c.Path, overwrite: true);
                        }

                        break;
                    case FileChangeKind.Moved:
                        if (c.MovedFrom is not null && File.Exists(c.Path) && !File.Exists(c.MovedFrom))
                        {
                            Directory.CreateDirectory(Path.GetDirectoryName(c.MovedFrom)!);
                            File.Move(c.Path, c.MovedFrom);
                        }

                        if (c.TrashCopy is not null && File.Exists(c.TrashCopy) && !File.Exists(c.Path))
                        {
                            File.Copy(c.TrashCopy, c.Path); // the file the move had replaced
                        }

                        break;
                }

                reverted++;
            }
            catch (IOException)
            {
                // File in use: leave it; the trash copy stays available to the user.
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        return reverted;
    }
}

/// <summary>Keeps previous versions under &lt;linked folder&gt;/.office-ai-trash/&lt;timestamp&gt;/&lt;relative path&gt;.</summary>
public static class FileTrash
{
    public const string TrashFolderName = ".office-ai-trash";

    /// <summary>Copies (or moves) <paramref name="fullPath"/> into the trash and returns the trash path.</summary>
    public static string Preserve(string fullPath, string? linkedPath, bool move = false)
    {
        // The trash lives in the linked folder that holds the file (each linked folder keeps its own trash).
        var root = LinkedPaths.Owner(linkedPath, Path.GetFullPath(fullPath))?.Root ?? RootOf(linkedPath) ?? Path.GetDirectoryName(fullPath)!;
        var relative = Path.GetRelativePath(root, fullPath);
        if (relative.StartsWith("..", StringComparison.Ordinal) || Path.IsPathRooted(relative))
        {
            relative = Path.GetFileName(fullPath);
        }

        var target = Path.Combine(root, TrashFolderName, DateTime.Now.ToString("yyyyMMdd-HHmmss-fff"), relative);
        Directory.CreateDirectory(Path.GetDirectoryName(target)!);
        if (move) File.Move(fullPath, target);
        else File.Copy(fullPath, target);
        return target;
    }

    internal static string? RootOf(string? linkedPath) => LinkedPaths.PrimaryDirectory(linkedPath);

    /// <summary>
    /// Files the chat may use. One linked folder/file: paths relative to it (as before). Several: full paths, so the
    /// agent can tell same-named files in different folders apart.
    /// </summary>
    internal static string[] ListLinked(string? linkedPath, int max, bool skipTrash = true)
    {
        var items = LinkedPaths.Existing(linkedPath);
        if (items.Count == 0)
        {
            throw new UnauthorizedAccessException("Khung chat chưa liên kết thư mục hoặc file nào.");
        }

        var single = items.Count == 1;
        var result = new List<string>();
        foreach (var item in items)
        {
            if (result.Count >= max)
            {
                break;
            }

            if (item.IsFile)
            {
                result.Add(single ? Path.GetFileName(item.FullPath) : item.FullPath);
                continue;
            }

            result.AddRange(Directory.EnumerateFiles(item.FullPath, "*", SearchOption.AllDirectories)
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal) &&
                            (!skipTrash || !Path.GetRelativePath(item.FullPath, f).StartsWith(TrashFolderName, StringComparison.OrdinalIgnoreCase)))
                .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                .Take(max - result.Count)
                .Select(f => single ? Path.GetRelativePath(item.FullPath, f) : f));
        }

        return result.ToArray();
    }
}

/// <summary>
/// File access for the agent limited to the chat's linked folder (<see cref="PathPolicy"/>): list, read, write, copy,
/// move and delete. Nothing is ever lost: overwritten, moved-over and deleted files go to the trash first and every
/// change is recorded in the turn's <see cref="FileJournal"/> for Undo.
/// </summary>
public sealed class ScopedFileSystem
{
    public const long MaxReadBytes = 20L * 1024 * 1024;
    public const long MaxWriteBytes = 20L * 1024 * 1024;
    private const int MaxListed = 500;

    private readonly string? _linkedPath;
    private readonly FileJournal _journal;

    public ScopedFileSystem(string? linkedPath, FileJournal journal)
    {
        _linkedPath = linkedPath;
        _journal = journal;
    }

    public string[] List(string? relativeDirectory = null, bool recursive = true)
    {
        if (LinkedPaths.Existing(_linkedPath).Count == 0)
        {
            throw new UnauthorizedAccessException("Khung chat chưa liên kết thư mục nên không có file để liệt kê.");
        }

        if (string.IsNullOrWhiteSpace(relativeDirectory))
        {
            return FileTrash.ListLinked(_linkedPath, MaxListed);
        }

        var dir = Resolve(relativeDirectory, forWrite: false, mustExist: false);
        if (!Directory.Exists(dir))
        {
            throw new DirectoryNotFoundException($"Không có thư mục '{relativeDirectory}' trong thư mục liên kết.");
        }

        var root = LinkedPaths.Owner(_linkedPath, dir)?.Root ?? dir;
        return Directory.EnumerateFiles(dir, "*", recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly)
            .Select(f => Path.GetRelativePath(root, f))
            .Where(f => !f.StartsWith(FileTrash.TrashFolderName, StringComparison.OrdinalIgnoreCase) &&
                        !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .Take(MaxListed)
            .ToArray();
    }

    public string ReadText(string path)
    {
        var full = Resolve(path, forWrite: false, mustExist: true);
        var info = new FileInfo(full);
        if (info.Length > MaxReadBytes)
        {
            throw new InvalidOperationException($"File {info.Name} lớn hơn {MaxReadBytes / (1024 * 1024)} MB.");
        }

        var bytes = File.ReadAllBytes(full);
        try
        {
            return new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes).TrimStart('﻿');
        }
        catch (DecoderFallbackException)
        {
            return Encoding.Latin1.GetString(bytes);
        }
    }

    public string WriteText(string path, string content, bool append = false)
    {
        content ??= string.Empty;
        if (Encoding.UTF8.GetByteCount(content) > MaxWriteBytes)
        {
            throw new InvalidOperationException($"Nội dung lớn hơn {MaxWriteBytes / (1024 * 1024)} MB.");
        }

        var full = Resolve(path, forWrite: true, mustExist: false);
        BeforeWrite(full);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        if (append) File.AppendAllText(full, content, new UTF8Encoding(false));
        else File.WriteAllText(full, content, new UTF8Encoding(false));
        return full;
    }

    /// <summary>Copies a file from outside the policy (e.g. the sandbox output folder) into the linked folder.</summary>
    public string Import(string sourceFullPath, string destinationPath)
    {
        if (!File.Exists(sourceFullPath))
        {
            throw new FileNotFoundException($"Không có file '{Path.GetFileName(sourceFullPath)}'.");
        }

        if (new FileInfo(sourceFullPath).Length > MaxWriteBytes)
        {
            throw new InvalidOperationException($"File lớn hơn {MaxWriteBytes / (1024 * 1024)} MB.");
        }

        var full = Resolve(destinationPath, forWrite: true, mustExist: false);
        BeforeWrite(full);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        File.Copy(sourceFullPath, full, overwrite: true);
        return full;
    }

    public string Copy(string source, string destination)
    {
        var from = Resolve(source, forWrite: false, mustExist: true);
        var to = Resolve(destination, forWrite: true, mustExist: false);
        BeforeWrite(to);
        Directory.CreateDirectory(Path.GetDirectoryName(to)!);
        File.Copy(from, to, overwrite: true);
        return to;
    }

    public string Move(string source, string destination)
    {
        var from = Resolve(source, forWrite: true, mustExist: true);
        var to = Resolve(destination, forWrite: true, mustExist: false);
        string? replaced = File.Exists(to) ? FileTrash.Preserve(to, _linkedPath, move: true) : null;
        Directory.CreateDirectory(Path.GetDirectoryName(to)!);
        File.Move(from, to);
        _journal.Add(new FileChange(FileChangeKind.Moved, to, replaced, from));
        return to;
    }

    /// <summary>Moves the file to the trash (never deletes it permanently).</summary>
    public string Delete(string path)
    {
        var full = Resolve(path, forWrite: true, mustExist: true);
        var trash = FileTrash.Preserve(full, _linkedPath, move: true);
        _journal.Add(new FileChange(FileChangeKind.Deleted, full, trash));
        return trash;
    }

    private void BeforeWrite(string full)
    {
        if (File.Exists(full))
        {
            _journal.Add(new FileChange(FileChangeKind.Overwritten, full, FileTrash.Preserve(full, _linkedPath)));
        }
        else
        {
            _journal.Add(new FileChange(FileChangeKind.Created, full, null));
        }
    }

    private string Resolve(string path, bool forWrite, bool mustExist)
    {
        var full = PathPolicy.Resolve(path, _linkedPath, forWrite);
        var root = LinkedPaths.Owner(_linkedPath, full)?.Root;
        if (root is not null && full.StartsWith(Path.Combine(root, FileTrash.TrashFolderName), StringComparison.OrdinalIgnoreCase) && forWrite)
        {
            throw new UnauthorizedAccessException("Không được sửa thùng rác .office-ai-trash.");
        }

        if (mustExist && !File.Exists(full))
        {
            throw new FileNotFoundException($"Không có file '{path}' trong thư mục liên kết.");
        }

        return full;
    }
}
