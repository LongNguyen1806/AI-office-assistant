using OfficeAiChat.UI;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class UiAssetsMarkdownTests
{
    [Fact]
    public void LoadIndexHtml_IncludesOfflineMarkdownAndKatexBundles()
    {
        var html = UiAssets.LoadIndexHtml();

        Assert.Contains("assets/app.js", html);
        Assert.Contains("assets/app.css", html);
        Assert.Contains("default-src 'self'", html);
        Assert.Contains("script-src 'self'", html);
        Assert.DoesNotContain("script-src 'self' 'unsafe-inline'", html);
    }

    [Theory]
    [InlineData("", "text/html; charset=utf-8")]
    [InlineData("index.html", "text/html; charset=utf-8")]
    [InlineData("assets/app.js", "application/javascript; charset=utf-8")]
    [InlineData("assets/app.css", "text/css; charset=utf-8")]
    [InlineData("assets/fonts/KaTeX_Main-Regular.woff2", "font/woff2")]
    [InlineData("assets/fonts/KaTeX_Math-Italic.woff2", "font/woff2")]
    public void TryOpenAsset_ResolvesEmbeddedAssetsWithExpectedContentType(string path, string expectedContentType)
    {
        var found = UiAssets.TryOpenAsset(path, out var stream, out var contentType);

        Assert.True(found);
        Assert.NotNull(stream);
        Assert.Equal(expectedContentType, contentType);
        using (stream)
        {
            Assert.True(stream.Length > 0);
        }
    }

    [Theory]
    [InlineData("../index.html")]
    [InlineData("vendor/../index.html")]
    [InlineData("vendor/missing-file.js")]
    public void TryOpenAsset_RejectsTraversalAndMissingAssets(string path)
    {
        var found = UiAssets.TryOpenAsset(path, out var stream, out _);

        Assert.False(found);
        Assert.Null(stream);
    }
}
