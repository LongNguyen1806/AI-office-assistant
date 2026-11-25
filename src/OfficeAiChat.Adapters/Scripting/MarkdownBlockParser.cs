using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

internal enum MarkdownBlockKind
{
    Heading,
    Paragraph,
    Bullet,
    Numbered,
    Quote,
    Table,
    PageBreak,

    /// <summary>A fenced ``` block: <see cref="MarkdownBlock.Text"/> holds the code lines joined with '\n', verbatim.</summary>
    CodeBlock
}

/// <summary>
/// Bold/italic/`code` run inside a block's plain text (offsets are UTF-16 indexes into <see cref="MarkdownBlock.Text"/>).
/// </summary>
internal sealed record MarkdownSpan(int Start, int Length, bool Bold, bool Italic, bool Code = false);

internal sealed record MarkdownBlock(
    MarkdownBlockKind Kind,
    string Text,
    IReadOnlyList<MarkdownSpan> Spans,
    int Level = 1,
    string[]? Headers = null,
    string[][]? Rows = null);

/// <summary>
/// Parses the small Markdown subset AI agents write for documents: headings (#), paragraphs, bullets (- * + •),
/// numbered items (1. / 1)), quotes (&gt;), pipe tables, **bold**, *italic*, `code` and a page-break line (\pagebreak).
/// Output is plain text plus formatting spans, so the Word writer never has to deal with Markdown markers.
/// </summary>
internal static partial class MarkdownBlockParser
{
    public const string PageBreakToken = @"\pagebreak";

    [GeneratedRegex(@"^(#{1,6})\s+(.*?)\s*#*\s*$")]
    private static partial Regex HeadingRegex();

    [GeneratedRegex(@"^(\s*)[-*+•]\s+(.*)$")]
    private static partial Regex BulletRegex();

    [GeneratedRegex(@"^(\s*)\d{1,3}[.)]\s+(.*)$")]
    private static partial Regex NumberedRegex();

    [GeneratedRegex(@"^\s*>\s?(.*)$")]
    private static partial Regex QuoteRegex();

    [GeneratedRegex(@"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")]
    private static partial Regex TableSeparatorRegex();

    [GeneratedRegex(@"^\s*(-{3,}|\*{3,}|_{3,})\s*$")]
    private static partial Regex HorizontalRuleRegex();

    [GeneratedRegex(@"\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|__(.+?)__|(?<![\*\w])\*(?![\s\*])(.+?)(?<![\s\*])\*(?![\*\w])|`([^`]+)`")]
    private static partial Regex InlineRegex();

    [GeneratedRegex(@"^( {0,3})(`{3,}|~{3,})\s*([^`\s]*)[^`]*$")]
    private static partial Regex FenceRegex();

    private static bool IsClosingFence(string line, string marker)
    {
        var t = line.Trim();
        return t.Length >= marker.Length && t.All(c => c == marker[0]);
    }

    private static string StripIndent(string line, int indent)
    {
        var n = 0;
        while (n < indent && n < line.Length && line[n] == ' ') n++;
        return line[n..];
    }

    public static IReadOnlyList<MarkdownBlock> Parse(string? markdown)
    {
        var blocks = new List<MarkdownBlock>();
        if (string.IsNullOrWhiteSpace(markdown))
        {
            return blocks;
        }

        var lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var paragraph = new List<string>();

        void FlushParagraph()
        {
            if (paragraph.Count == 0) return;
            blocks.Add(InlineBlock(MarkdownBlockKind.Paragraph, JoinParagraphLines(paragraph)));
            paragraph.Clear();
        }

        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            var trimmed = line.Trim();

            if (trimmed.Length == 0)
            {
                FlushParagraph();
                continue;
            }

            var fence = FenceRegex().Match(line);
            if (fence.Success)
            {
                // ```lang ... ``` (or ~~~): the lines in between are code, kept verbatim (no inline Markdown), minus the
                // fence's own indentation. An unclosed fence runs to the end, as in CommonMark.
                FlushParagraph();
                var marker = fence.Groups[2].Value;
                var indent = fence.Groups[1].Value.Length;
                var code = new List<string>();
                i++;
                while (i < lines.Length && !IsClosingFence(lines[i], marker))
                {
                    code.Add(StripIndent(lines[i], indent).TrimEnd());
                    i++;
                }

                while (code.Count > 0 && code[^1].Length == 0) code.RemoveAt(code.Count - 1);
                while (code.Count > 0 && code[0].Length == 0) code.RemoveAt(0);
                if (code.Count > 0)
                {
                    blocks.Add(new MarkdownBlock(MarkdownBlockKind.CodeBlock, string.Join("\n", code), []));
                }

                continue;
            }

            if (string.Equals(trimmed, PageBreakToken, StringComparison.OrdinalIgnoreCase))
            {
                FlushParagraph();
                blocks.Add(new MarkdownBlock(MarkdownBlockKind.PageBreak, string.Empty, []));
                continue;
            }

            if (trimmed.StartsWith('|'))
            {
                FlushParagraph();
                var tableLines = new List<string>();
                while (i < lines.Length && lines[i].Trim().StartsWith('|'))
                {
                    tableLines.Add(lines[i].Trim());
                    i++;
                }

                i--;
                var table = ParseTable(tableLines);
                if (table is not null) blocks.Add(table);
                continue;
            }

            if (HorizontalRuleRegex().IsMatch(line))
            {
                FlushParagraph();
                continue;
            }

            var heading = HeadingRegex().Match(trimmed);
            if (heading.Success)
            {
                FlushParagraph();
                blocks.Add(InlineBlock(MarkdownBlockKind.Heading, heading.Groups[2].Value, heading.Groups[1].Value.Length));
                continue;
            }

            var bullet = BulletRegex().Match(line);
            if (bullet.Success)
            {
                FlushParagraph();
                blocks.Add(InlineBlock(MarkdownBlockKind.Bullet, bullet.Groups[2].Value.Trim(), IndentLevel(bullet.Groups[1].Value)));
                continue;
            }

            var numbered = NumberedRegex().Match(line);
            if (numbered.Success)
            {
                FlushParagraph();
                blocks.Add(InlineBlock(MarkdownBlockKind.Numbered, numbered.Groups[2].Value.Trim(), IndentLevel(numbered.Groups[1].Value)));
                continue;
            }

            var quote = QuoteRegex().Match(line);
            if (quote.Success)
            {
                FlushParagraph();
                blocks.Add(InlineBlock(MarkdownBlockKind.Quote, quote.Groups[1].Value.Trim()));
                continue;
            }

            paragraph.Add(line);
        }

        FlushParagraph();
        return blocks;
    }

    /// <summary>Strips inline Markdown and returns the plain text with bold/italic spans.</summary>
    public static (string Text, IReadOnlyList<MarkdownSpan> Spans) ParseInline(string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return (string.Empty, []);
        }

        var sb = new StringBuilder(text.Length);
        var spans = new List<MarkdownSpan>();
        var last = 0;
        foreach (Match m in InlineRegex().Matches(text))
        {
            sb.Append(Unescape(text[last..m.Index]));
            var (inner, bold, italic) =
                m.Groups[1].Success ? (m.Groups[1].Value, true, true) :
                m.Groups[2].Success ? (m.Groups[2].Value, true, false) :
                m.Groups[3].Success ? (m.Groups[3].Value, true, false) :
                m.Groups[4].Success ? (m.Groups[4].Value, false, true) :
                (m.Groups[5].Value, false, false);
            var code = m.Groups[5].Success;
            if (!code)
            {
                inner = Unescape(inner); // `code` is literal: \* stays \*
            }

            if ((bold || italic || code) && inner.Length > 0)
            {
                spans.Add(new MarkdownSpan(sb.Length, inner.Length, bold, italic, code));
            }

            sb.Append(inner);
            last = m.Index + m.Length;
        }

        sb.Append(Unescape(text[last..]));
        return (sb.ToString(), spans);
    }

    private static MarkdownBlock InlineBlock(MarkdownBlockKind kind, string raw, int level = 1)
    {
        var (text, spans) = ParseInline(raw);
        return new MarkdownBlock(kind, text, spans, Math.Clamp(level, 1, 9));
    }

    /// <summary>Soft line breaks join with a space; a line ending in two spaces or a backslash keeps a hard break (\v in Word).</summary>
    private static string JoinParagraphLines(List<string> lines)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < lines.Count; i++)
        {
            var line = lines[i];
            var hardBreak = line.EndsWith("  ", StringComparison.Ordinal) || line.TrimEnd().EndsWith('\\');
            var content = line.Trim();
            if (content.EndsWith('\\')) content = content[..^1].TrimEnd();
            sb.Append(content);
            if (i < lines.Count - 1)
            {
                sb.Append(hardBreak ? '\v' : ' ');
            }
        }

        return sb.ToString();
    }

    private static int IndentLevel(string indent)
    {
        var width = 0;
        foreach (var ch in indent)
        {
            width += ch == '\t' ? 4 : 1;
        }

        return 1 + width / 2;
    }

    private static MarkdownBlock? ParseTable(List<string> tableLines)
    {
        var rows = tableLines
            .Where(l => !TableSeparatorRegex().IsMatch(l))
            .Select(SplitTableRow)
            .Where(r => r.Length > 0)
            .ToList();
        if (rows.Count == 0)
        {
            return null;
        }

        var headers = rows[0];
        var body = rows.Skip(1)
            .Select(r => r.Length == headers.Length
                ? r
                : r.Concat(Enumerable.Repeat(string.Empty, Math.Max(0, headers.Length - r.Length))).Take(headers.Length).ToArray())
            .ToArray();
        return new MarkdownBlock(MarkdownBlockKind.Table, string.Empty, [], 1, headers, body);
    }

    private static string[] SplitTableRow(string line)
    {
        var content = line.Trim();
        if (content.StartsWith('|')) content = content[1..];
        if (content.EndsWith('|') && !content.EndsWith("\\|", StringComparison.Ordinal)) content = content[..^1];

        var cells = new List<string>();
        var sb = new StringBuilder();
        for (var i = 0; i < content.Length; i++)
        {
            if (content[i] == '\\' && i + 1 < content.Length && content[i + 1] == '|')
            {
                sb.Append('|');
                i++;
            }
            else if (content[i] == '|')
            {
                cells.Add(ParseInline(sb.ToString().Trim()).Text);
                sb.Clear();
            }
            else
            {
                sb.Append(content[i]);
            }
        }

        cells.Add(ParseInline(sb.ToString().Trim()).Text);
        return cells.ToArray();
    }

    private static string Unescape(string text) =>
        text.Replace(@"\*", "*", StringComparison.Ordinal)
            .Replace(@"\_", "_", StringComparison.Ordinal)
            .Replace(@"\`", "`", StringComparison.Ordinal)
            .Replace(@"\#", "#", StringComparison.Ordinal);
}
