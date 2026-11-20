using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class LinkedFileAccessTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OfficeAiLinked_" + Guid.NewGuid().ToString("N"));
    private readonly string _outside;

    public LinkedFileAccessTests()
    {
        Directory.CreateDirectory(Path.Combine(_root, "sub"));
        File.WriteAllText(Path.Combine(_root, "cn8-2_inc01.acf"), "Depth,A0\r\n0.5,-9.86\r\n");
        File.WriteAllText(Path.Combine(_root, "sub", "b.csv"), "x");
        File.WriteAllText(Path.Combine(_root, "~$lock.xlsx"), "lock");
        _outside = Path.Combine(Path.GetTempPath(), "OfficeAiOutside_" + Guid.NewGuid().ToString("N") + ".txt");
        File.WriteAllText(_outside, "secret");
    }

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch { }
        try { File.Delete(_outside); } catch { }
    }

    [Fact]
    public void ReadsFilesInsideTheLinkedFolder()
    {
        Assert.Contains("-9.86", LinkedFileAccess.ReadText(_root, "cn8-2_inc01.acf"));
        Assert.Equal("x", LinkedFileAccess.ReadText(_root, @"sub\b.csv"));
    }

    [Fact]
    public void ListsFiles_WithoutOfficeLockFiles()
    {
        var files = LinkedFileAccess.List(_root);

        Assert.Contains("cn8-2_inc01.acf", files);
        Assert.Contains(Path.Combine("sub", "b.csv"), files);
        Assert.DoesNotContain(files, f => f.StartsWith("~$"));
    }

    [Fact]
    public void RefusesPathsOutsideTheLinkedFolder()
    {
        Assert.Throws<UnauthorizedAccessException>(() => LinkedFileAccess.ReadText(_root, _outside));
        Assert.Throws<UnauthorizedAccessException>(() => LinkedFileAccess.ReadText(_root, @"..\" + Path.GetFileName(_outside)));
        Assert.Throws<UnauthorizedAccessException>(() => LinkedFileAccess.ReadText(_root, @"C:\Windows\win.ini"));
    }

    [Fact]
    public void WithASingleLinkedFile_OnlyThatFileIsReadable()
    {
        var linkedFile = Path.Combine(_root, "cn8-2_inc01.acf");

        Assert.Contains("Depth", LinkedFileAccess.ReadText(linkedFile, "cn8-2_inc01.acf"));
        Assert.Throws<UnauthorizedAccessException>(() => LinkedFileAccess.ReadText(linkedFile, @"sub\b.csv"));
        Assert.Equal(["cn8-2_inc01.acf"], LinkedFileAccess.List(linkedFile));
    }

    [Fact]
    public void NoLinkedFolder_GivesAClearError()
    {
        var ex = Assert.Throws<InvalidOperationException>(() => LinkedFileAccess.ReadText(null, "a.csv"));
        Assert.Contains("chưa liên kết", ex.Message);
    }

    [Fact]
    public void ScriptsMayCallReadLinkedFile_PassingTheSecurityValidator()
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(
            "var text = ReadLinkedFile(\"cn8-2_inc01.acf\"); foreach (var f in ListLinkedFiles()) { Print(f); } Print(text.Length);");

        Assert.True(script is not null, error);
    }
}
