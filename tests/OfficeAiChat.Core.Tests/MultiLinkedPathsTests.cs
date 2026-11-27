using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>A chat can link several folders and files; access stays limited to exactly those items.</summary>
public sealed class MultiLinkedPathsTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OacMulti_" + Guid.NewGuid().ToString("N"));
    private readonly string _folderA;
    private readonly string _folderB;
    private readonly string _loneFile;
    private readonly string _sibling;
    private readonly string _outside;

    public MultiLinkedPathsTests()
    {
        _folderA = Path.Combine(_root, "A");
        _folderB = Path.Combine(_root, "B");
        var other = Path.Combine(_root, "Other");
        Directory.CreateDirectory(_folderA);
        Directory.CreateDirectory(_folderB);
        Directory.CreateDirectory(other);
        File.WriteAllText(Path.Combine(_folderA, "a.csv"), "a");
        File.WriteAllText(Path.Combine(_folderB, "b.txt"), "b");
        _loneFile = Path.Combine(other, "report.pdf");
        _sibling = Path.Combine(other, "secret.txt");
        _outside = Path.Combine(_root, "outside.txt");
        File.WriteAllText(_loneFile, "pdf");
        File.WriteAllText(_sibling, "secret");
        File.WriteAllText(_outside, "x");
    }

    public void Dispose()
    {
        try { Directory.Delete(_root, true); } catch { }
    }

    private string Linked => LinkedPaths.Join([_folderA, _folderB, _loneFile])!;

    [Fact]
    public void Add_and_remove_keep_every_other_item()
    {
        var value = LinkedPaths.Add(null, _folderA);
        value = LinkedPaths.Add(value, _loneFile);
        value = LinkedPaths.Add(value, _folderA); // no duplicate
        Assert.Equal([_folderA, _loneFile], LinkedPaths.Split(value));

        value = LinkedPaths.Remove(value, _folderA);
        Assert.Equal([_loneFile], LinkedPaths.Split(value));
        Assert.Null(LinkedPaths.Remove(value, _loneFile));
    }

    [Fact]
    public void An_old_single_path_still_reads_as_one_item() =>
        Assert.Equal([_folderA], LinkedPaths.Split(_folderA));

    [Fact]
    public void Files_in_any_linked_folder_and_the_linked_file_are_allowed()
    {
        Assert.Equal(Path.Combine(_folderA, "a.csv"), PathPolicy.Resolve(Path.Combine(_folderA, "a.csv"), Linked, forWrite: false));
        Assert.Equal(Path.Combine(_folderB, "b.txt"), PathPolicy.Resolve(Path.Combine(_folderB, "b.txt"), Linked, forWrite: false));
        Assert.Equal(_loneFile, PathPolicy.Resolve(_loneFile, Linked, forWrite: false));
    }

    [Fact]
    public void Relative_names_are_found_in_whichever_linked_folder_has_them()
    {
        Assert.Equal(Path.Combine(_folderB, "b.txt"), PathPolicy.Resolve("b.txt", Linked, forWrite: false));
        Assert.Equal(_loneFile, PathPolicy.Resolve("report.pdf", Linked, forWrite: false));
        // A new file goes into the first linked folder.
        Assert.Equal(Path.Combine(_folderA, "new.txt"), PathPolicy.Resolve("new.txt", Linked, forWrite: true));
    }

    [Fact]
    public void Everything_else_is_still_refused()
    {
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(_outside, Linked, forWrite: false));
        // A linked file does not open up the rest of its folder.
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(_sibling, Linked, forWrite: false));
        // A relative name never reaches the linked file's siblings: it resolves inside a linked folder instead.
        Assert.Equal(Path.Combine(_folderA, "secret.txt"), PathPolicy.Resolve("secret.txt", Linked, forWrite: false));
        Assert.Throws<UnauthorizedAccessException>(() => PathPolicy.Resolve(Path.Combine(_folderA, "..", "outside.txt"), Linked, forWrite: false));
    }

    [Fact]
    public void Listing_covers_every_item_with_full_paths()
    {
        var fs = new ScopedFileSystem(Linked, new FileJournal());
        var files = fs.List();
        Assert.Contains(Path.Combine(_folderA, "a.csv"), files);
        Assert.Contains(Path.Combine(_folderB, "b.txt"), files);
        Assert.Contains(_loneFile, files);
        Assert.DoesNotContain(_sibling, files);
    }

    [Fact]
    public void Writes_and_their_trash_stay_in_the_folder_that_holds_the_file()
    {
        var journal = new FileJournal();
        var fs = new ScopedFileSystem(Linked, journal);
        fs.WriteText(Path.Combine(_folderB, "b.txt"), "changed");
        Assert.True(Directory.Exists(Path.Combine(_folderB, FileTrash.TrashFolderName)));
        Assert.False(Directory.Exists(Path.Combine(_folderA, FileTrash.TrashFolderName)));

        journal.Revert(Linked);
        Assert.Equal("b", File.ReadAllText(Path.Combine(_folderB, "b.txt")));
    }

    [Fact]
    public void Agy_gets_one_directory_per_linked_folder_and_file()
    {
        var dirs = AgyCliClient.ResolveLinkedDirectories(Linked);
        Assert.Equal([_folderA, _folderB, Path.GetDirectoryName(_loneFile)!], dirs);
        Assert.Equal(_folderA, AgyCliClient.ResolveLinkedDirectory(Linked));
    }
}
