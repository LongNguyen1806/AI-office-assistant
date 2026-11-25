using System.Xml.Linq;
using OfficeAiChat.Adapters.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>The one-call InsertMarkdown writer: the package Word receives must be valid and carry every format.</summary>
public sealed class MarkdownWordXmlTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static (MarkdownWordXmlResult Result, XElement Body) Build(string md, MarkdownWordOptions? options = null)
    {
        var result = MarkdownWordXml.Build(MarkdownBlockParser.Parse(md), options ?? new MarkdownWordOptions(null, null, null, null, null, null, false), "_OfficeAiMdtest");
        var package = XDocument.Parse(result.Xml); // throws on malformed XML
        var body = package.Descendants(W + "body").Single();
        return (result, body);
    }

    [Fact]
    public void Special_characters_are_escaped_and_kept()
    {
        var (_, body) = Build("A <b> & \"c\" 'd' =cmd|x\tTab");
        Assert.Equal("A <b> & \"c\" 'd' =cmd|xTab", string.Concat(body.Descendants(W + "t").Select(t => t.Value)));
        Assert.Single(body.Descendants(W + "tab"));
        Assert.Empty(body.Descendants(W + "fldSimple"));
        Assert.Empty(body.Descendants(W + "instrText"));
    }

    [Fact]
    public void Headings_use_the_built_in_names_and_get_a_bookmark()
    {
        var (result, body) = Build("# Một\n\n### Ba");
        Assert.Equal(["OfficeAiMdHeading1", "OfficeAiMdHeading3"], body.Descendants(W + "pStyle").Select(s => (string)s.Attribute(W + "val")!));
        Assert.Contains("<w:name w:val=\"heading 3\"/>", result.Xml);
        Assert.Equal(2, result.HeadingBookmarks.Count);
    }

    [Fact]
    public void Bold_italic_and_inline_code_become_separate_runs()
    {
        var (result, body) = Build("x **đậm** *nghiêng* `mã` y");
        var runs = body.Descendants(W + "r").ToList();
        Assert.Contains(runs, r => r.Value == "đậm" && r.Descendants(W + "b").Any());
        Assert.Contains(runs, r => r.Value == "nghiêng" && r.Descendants(W + "i").Any());
        var code = runs.Single(r => r.Value == "mã");
        Assert.Equal("Consolas", (string)code.Descendants(W + "rFonts").Single().Attribute(W + "ascii")!);
        Assert.Equal("F1F5F9", (string)code.Descendants(W + "shd").Single().Attribute(W + "fill")!);
        Assert.Equal(1, result.InlineCode);
    }

    [Fact]
    public void Theme_options_reach_the_paragraphs()
    {
        var (_, body) = Build("Đoạn\n\n> Trích", new MarkdownWordOptions("Segoe UI", 10.5f, 0x37291F, null, 1.2f, 4.5f, true));
        var paras = body.Elements(W + "p").ToList();
        var spacing = paras[0].Descendants(W + "spacing").Single();
        Assert.Equal("90", (string)spacing.Attribute(W + "after")!);
        Assert.Equal("288", (string)spacing.Attribute(W + "line")!);
        Assert.Equal("both", (string)paras[0].Descendants(W + "jc").Single().Attribute(W + "val")!);
        Assert.Equal("21", (string)paras[0].Descendants(W + "sz").First().Attribute(W + "val")!);
        Assert.Equal("1F2937", (string)paras[0].Descendants(W + "color").First().Attribute(W + "val")!);
        Assert.Equal("567", (string)paras[1].Descendants(W + "ind").Single().Attribute(W + "left")!);
        Assert.NotEmpty(paras[1].Descendants(W + "i"));
    }

    [Fact]
    public void Lists_tables_and_code_blocks()
    {
        var (result, body) = Build("- a\n  - b\n\n1. x\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n| C |\n|---|\n| 3 |\n\n\\pagebreak\n\n```\nl1\n\n  l3\n```");
        Assert.Equal([(1, false), (2, false), (1, true)], result.ListItems.Select(i => (i.Level, i.Numbered)));
        Assert.Equal(2, result.ListItems.Select(i => i.Run).Distinct().Count()); // bullets and numbers are two lists
        Assert.Equal(2, body.Elements(W + "tbl").Count());
        Assert.Contains(body.Elements(), e => e.Name == W + "p" && e.PreviousNode is XElement { Name.LocalName: "tbl" } && e.NextNode is XElement { Name.LocalName: "tbl" });
        var code = body.Elements(W + "p").Where(p => p.Descendants(W + "shd").Any(s => (string?)s.Attribute(W + "fill") == "F1F5F9")).ToList();
        Assert.Equal(3, code.Count);
        Assert.NotEmpty(code[0].Descendants(W + "pageBreakBefore"));
        Assert.Equal("  l3", code[2].Value);
        var ids = body.Descendants(W + "bookmarkStart").Select(b => (string)b.Attribute(W + "name")!).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
        Assert.Equal(result.ListItems.Count + result.TableBookmarks.Count, ids.Count);
    }

    [Fact]
    public void Colour_conversion_matches_Word()
    {
        Assert.Equal("1F4E79", MarkdownWordXml.BgrToHex(0x794E1F));
    }
}
