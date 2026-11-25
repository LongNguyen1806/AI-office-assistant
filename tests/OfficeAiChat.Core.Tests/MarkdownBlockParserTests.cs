using OfficeAiChat.Adapters.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public class MarkdownBlockParserTests
{
    [Fact]
    public void Parses_headings_paragraphs_lists_quotes_and_page_breaks()
    {
        var blocks = MarkdownBlockParser.Parse(
            "# Tiêu đề\n\nDòng một\ndòng hai.\n\n- Ý một\n  - Ý con\n* Ý ba\n\n1. Bước một\n2) Bước hai\n\n> Trích dẫn\n\n\\pagebreak\n\n### Mục 3 ###");

        Assert.Collection(blocks,
            b => { Assert.Equal(MarkdownBlockKind.Heading, b.Kind); Assert.Equal(1, b.Level); Assert.Equal("Tiêu đề", b.Text); },
            b => { Assert.Equal(MarkdownBlockKind.Paragraph, b.Kind); Assert.Equal("Dòng một dòng hai.", b.Text); },
            b => { Assert.Equal(MarkdownBlockKind.Bullet, b.Kind); Assert.Equal(1, b.Level); },
            b => { Assert.Equal(MarkdownBlockKind.Bullet, b.Kind); Assert.Equal(2, b.Level); Assert.Equal("Ý con", b.Text); },
            b => Assert.Equal(MarkdownBlockKind.Bullet, b.Kind),
            b => { Assert.Equal(MarkdownBlockKind.Numbered, b.Kind); Assert.Equal("Bước một", b.Text); },
            b => Assert.Equal(MarkdownBlockKind.Numbered, b.Kind),
            b => { Assert.Equal(MarkdownBlockKind.Quote, b.Kind); Assert.Equal("Trích dẫn", b.Text); },
            b => Assert.Equal(MarkdownBlockKind.PageBreak, b.Kind),
            b => { Assert.Equal(MarkdownBlockKind.Heading, b.Kind); Assert.Equal(3, b.Level); Assert.Equal("Mục 3", b.Text); });
    }

    [Fact]
    public void Inline_bold_italic_and_code_become_plain_text_with_spans()
    {
        var (text, spans) = MarkdownBlockParser.ParseInline("Nhiệt độ **32°C**, trời *nắng*, ***rất nóng*** và `mã`.");

        Assert.Equal("Nhiệt độ 32°C, trời nắng, rất nóng và mã.", text);
        Assert.Equal(4, spans.Count);
        Assert.Equal("mã", text.Substring(spans[3].Start, spans[3].Length));
        Assert.True(spans[3].Code && !spans[3].Bold && !spans[3].Italic);
        Assert.Equal("32°C", text.Substring(spans[0].Start, spans[0].Length));
        Assert.True(spans[0].Bold && !spans[0].Italic);
        Assert.Equal("nắng", text.Substring(spans[1].Start, spans[1].Length));
        Assert.True(spans[1].Italic && !spans[1].Bold);
        Assert.True(spans[2].Bold && spans[2].Italic);
    }

    [Fact]
    public void Asterisks_inside_math_or_words_are_not_italic()
    {
        var (text, spans) = MarkdownBlockParser.ParseInline("Tính 2 * 3 * 4 và a*b*c.");

        Assert.Equal("Tính 2 * 3 * 4 và a*b*c.", text);
        Assert.Empty(spans);
    }

    [Fact]
    public void Pipe_table_with_separator_gives_headers_and_padded_rows()
    {
        var blocks = MarkdownBlockParser.Parse("| Hạng mục | Giá trị | Ghi chú |\n|---|:---:|---|\n| **Nhiệt độ** | 32 |\n| Mưa \\| gió | 80% | chiều |");

        var table = Assert.Single(blocks);
        Assert.Equal(MarkdownBlockKind.Table, table.Kind);
        Assert.Equal(["Hạng mục", "Giá trị", "Ghi chú"], table.Headers!);
        Assert.Equal(2, table.Rows!.Length);
        Assert.Equal(["Nhiệt độ", "32", ""], table.Rows[0]);
        Assert.Equal("Mưa | gió", table.Rows[1][0]);
    }

    [Fact]
    public void Hard_line_break_is_kept_as_vertical_tab()
    {
        var blocks = MarkdownBlockParser.Parse("Kính gửi:  \nÔng A\\\nGiám đốc");

        var p = Assert.Single(blocks);
        Assert.Equal("Kính gửi:\vÔng A\vGiám đốc", p.Text);
    }

    [Fact]
    public void Bold_label_at_line_start_is_not_a_bullet()
    {
        var blocks = MarkdownBlockParser.Parse("**Ghi chú:** nội dung");

        var p = Assert.Single(blocks);
        Assert.Equal(MarkdownBlockKind.Paragraph, p.Kind);
        Assert.Equal("Ghi chú: nội dung", p.Text);
        Assert.True(p.Spans[0].Bold);
    }

    [Fact]
    public void Empty_or_rule_only_input_gives_no_blocks()
    {
        Assert.Empty(MarkdownBlockParser.Parse(null));
        Assert.Empty(MarkdownBlockParser.Parse("  \n---\n\n"));
    }
}
