using System.Globalization;
using System.Security;
using System.Text;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>Formatting options of <see cref="WordScriptToolkit.InsertMarkdown"/>.</summary>
internal sealed record MarkdownWordOptions(
    string? FontName,
    float? FontSize,
    int? TextColorBgr,
    int? HeadingColorBgr,
    float? LineSpacingMultiple,
    float? SpaceAfterPt,
    bool Justify);

/// <summary>A list item (bookmark at its paragraph) the writer formats afterwards with Word's own list commands.</summary>
internal sealed record MarkdownListItem(string Bookmark, int Level, bool Numbered, int Run);

/// <summary>Result of <see cref="MarkdownWordXml.Build"/>.</summary>
internal sealed record MarkdownWordXmlResult(
    string Xml,
    IReadOnlyList<MarkdownListItem> ListItems,
    IReadOnlyList<string> TableBookmarks,
    IReadOnlyList<(string Bookmark, int Level)> HeadingBookmarks,
    int Headings,
    int Paragraphs,
    int Tables,
    int CodeBlocks,
    int InlineCode);

/// <summary>
/// Turns parsed Markdown blocks into one Flat-OPC WordprocessingML package for <c>Range.InsertXML</c>: the whole
/// content goes into Word in a single COM call instead of several calls per paragraph, run and table cell (a
/// 260-paragraph document: about 15 s of frozen Word before, well under a second now). Formatting matches what
/// the paragraph-by-paragraph writer produced: built-in Heading styles (mapped by their built-in names, so any UI
/// language works), the theme font/size/colour, spacing, justification, quotes, **bold**/*italic*, `code` and
/// fenced code blocks, tables and page breaks. Lists and table styling are applied afterwards through COM (a few
/// calls per list/table), located by the hidden bookmarks this builder adds.
/// </summary>
internal static class MarkdownWordXml
{
    private const string WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string HeadingStylePrefix = "OfficeAiMdHeading";
    internal const string CodeFont = "Consolas";
    internal const string CodeTextHex = "1E293B";
    internal const string CodeFillHex = "F1F5F9";

    public static MarkdownWordXmlResult Build(IReadOnlyList<MarkdownBlock> blocks, MarkdownWordOptions o, string bookmarkPrefix)
    {
        var body = new StringBuilder();
        var lists = new List<MarkdownListItem>();
        var tables = new List<string>();
        var headings = new List<(string, int)>();
        int headingCount = 0, paragraphCount = 0, codeBlocks = 0, inlineCode = 0, bookmarkId = 0, listRun = 0;
        var pageBreakBefore = false;
        MarkdownBlockKind? previous = null;

        string NextBookmark(string kind) => $"{bookmarkPrefix}{kind}{++bookmarkId}";

        for (var i = 0; i < blocks.Count; i++)
        {
            var block = blocks[i];
            if (block.Kind == MarkdownBlockKind.PageBreak)
            {
                pageBreakBefore = true;
                continue;
            }

            var isList = block.Kind is MarkdownBlockKind.Bullet or MarkdownBlockKind.Numbered;
            if (isList && previous != block.Kind)
            {
                listRun++; // a new list starts (a different kind or anything in between restarts numbering)
            }

            switch (block.Kind)
            {
                case MarkdownBlockKind.Table:
                    if (previous == MarkdownBlockKind.Table)
                    {
                        body.Append("<w:p/>"); // two tables in a row would merge into one
                    }

                    var tableBookmark = NextBookmark("T");
                    tables.Add(tableBookmark);
                    AppendTable(body, block, o, tableBookmark, bookmarkId, pageBreakBefore);
                    break;

                case MarkdownBlockKind.CodeBlock:
                    AppendCodeBlock(body, block.Text, o, pageBreakBefore);
                    codeBlocks++;
                    break;

                case MarkdownBlockKind.Heading:
                {
                    var level = Math.Clamp(block.Level, 1, 9);
                    var bookmark = NextBookmark("H");
                    headings.Add((bookmark, level));
                    var pPr = $"<w:pStyle w:val=\"{HeadingStylePrefix}{level}\"/>" + (pageBreakBefore ? "<w:pageBreakBefore/>" : string.Empty);
                    var runBase = RunFont(o.FontName) + Color(o.HeadingColorBgr);
                    AppendParagraph(body, pPr, runBase, block, italic: false, bookmark, bookmarkId, ref inlineCode);
                    headingCount++;
                    break;
                }

                default:
                {
                    string? bookmark = null;
                    if (isList)
                    {
                        bookmark = NextBookmark("L");
                        lists.Add(new MarkdownListItem(bookmark, block.Level, block.Kind == MarkdownBlockKind.Numbered, listRun));
                    }
                    else
                    {
                        paragraphCount++;
                    }

                    var pPr = new StringBuilder();
                    if (pageBreakBefore) pPr.Append("<w:pageBreakBefore/>");
                    var spacing = Spacing(o);
                    if (spacing.Length > 0) pPr.Append(spacing);
                    if (block.Kind == MarkdownBlockKind.Quote) pPr.Append("<w:ind w:left=\"567\"/>"); // 1 cm
                    if (o.Justify && block.Kind is MarkdownBlockKind.Paragraph or MarkdownBlockKind.Quote) pPr.Append("<w:jc w:val=\"both\"/>");
                    var runBase = RunFont(o.FontName) + Color(o.TextColorBgr) + Size(o.FontSize);
                    AppendParagraph(body, pPr.ToString(), runBase, block, block.Kind == MarkdownBlockKind.Quote, bookmark, bookmarkId, ref inlineCode);
                    break;
                }
            }

            pageBreakBefore = false;
            previous = block.Kind;
        }

        return new MarkdownWordXmlResult(
            Package(body.ToString(), headingCount > 0),
            lists,
            tables,
            headings,
            headingCount,
            paragraphCount,
            tables.Count,
            codeBlocks,
            inlineCode);
    }

    private static void AppendParagraph(
        StringBuilder body,
        string pPr,
        string runBase,
        MarkdownBlock block,
        bool italic,
        string? bookmark,
        int bookmarkId,
        ref int inlineCode)
    {
        body.Append("<w:p>");
        if (pPr.Length > 0) body.Append("<w:pPr>").Append(pPr).Append("</w:pPr>");
        if (bookmark is not null) body.Append($"<w:bookmarkStart w:id=\"{bookmarkId}\" w:name=\"{bookmark}\"/>");

        var text = block.Text.Replace("\r", string.Empty).Replace("\n", "\v");
        // Split the text at every span boundary; each piece gets the run properties of the spans covering it.
        var cuts = new SortedSet<int> { 0, text.Length };
        foreach (var span in block.Spans)
        {
            cuts.Add(Math.Clamp(span.Start, 0, text.Length));
            cuts.Add(Math.Clamp(span.Start + span.Length, 0, text.Length));
        }

        var points = cuts.ToArray();
        for (var k = 0; k < points.Length - 1; k++)
        {
            int from = points[k], to = points[k + 1];
            if (to <= from) continue;
            bool bold = false, ital = italic, code = false;
            foreach (var span in block.Spans)
            {
                if (span.Start <= from && span.Start + span.Length >= to)
                {
                    bold |= span.Bold;
                    ital |= span.Italic;
                    code |= span.Code;
                }
            }

            if (code && block.Spans.Any(s => s.Code && s.Start == from)) inlineCode++;
            var rPr = new StringBuilder();
            rPr.Append(code ? CodeRunFont() : FontOnly(runBase));
            if (bold) rPr.Append("<w:b/><w:bCs/>");
            if (ital) rPr.Append("<w:i/><w:iCs/>");
            rPr.Append(code ? $"<w:color w:val=\"{CodeTextHex}\"/>" : ColorOnly(runBase));
            rPr.Append(SizeOnly(runBase));
            if (code) rPr.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{CodeFillHex}\"/>");
            AppendRun(body, rPr.ToString(), text[from..to]);
        }

        if (bookmark is not null) body.Append($"<w:bookmarkEnd w:id=\"{bookmarkId}\"/>");
        body.Append("</w:p>");
    }

    private static void AppendCodeBlock(StringBuilder body, string code, MarkdownWordOptions o, bool pageBreakBefore)
    {
        var lines = code.Replace("\t", "    ").Split('\n');
        var size = Math.Max(8f, (o.FontSize is > 0 ? o.FontSize.Value : 11f) - 1.5f);
        var rPr = CodeRunFont() + $"<w:color w:val=\"{CodeTextHex}\"/>" + Size(size);
        for (var i = 0; i < lines.Length; i++)
        {
            var first = i == 0;
            var last = i == lines.Length - 1;
            body.Append("<w:p><w:pPr>");
            if (!last) body.Append("<w:keepNext/>");
            body.Append("<w:keepLines/>");
            if (first && pageBreakBefore) body.Append("<w:pageBreakBefore/>");
            body.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{CodeFillHex}\"/>");
            body.Append($"<w:spacing w:before=\"{(first ? 80 : 0)}\" w:after=\"{(last ? 160 : 0)}\" w:line=\"240\" w:lineRule=\"auto\"/>");
            body.Append("<w:ind w:left=\"120\" w:right=\"120\"/><w:jc w:val=\"left\"/>");
            body.Append("<w:rPr>").Append(rPr).Append("</w:rPr></w:pPr>");
            if (lines[i].Length > 0) AppendRun(body, rPr, lines[i].Replace("\v", string.Empty));
            body.Append("</w:p>");
        }
    }

    private static void AppendTable(StringBuilder body, MarkdownBlock block, MarkdownWordOptions o, string bookmark, int bookmarkId, bool pageBreakBefore)
    {
        var headers = block.Headers ?? [];
        var rows = block.Rows ?? [];
        var cols = Math.Max(1, headers.Length);
        var colWidth = 9638 / cols; // twips across a 17 cm text width; StyleTable then fits the table to the window
        body.Append("<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid>");
        for (var c = 0; c < cols; c++) body.Append($"<w:gridCol w:w=\"{colWidth}\"/>");
        body.Append("</w:tblGrid>");

        var all = new List<string[]> { headers };
        all.AddRange(rows);
        var runBase = RunFont(o.FontName) + Size(o.FontSize);
        for (var r = 0; r < all.Count; r++)
        {
            body.Append("<w:tr>");
            for (var c = 0; c < cols; c++)
            {
                var text = c < all[r].Length ? all[r][c] ?? string.Empty : string.Empty;
                body.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{colWidth}\" w:type=\"dxa\"/></w:tcPr><w:p>");
                var firstCell = r == 0 && c == 0;
                if (firstCell && pageBreakBefore) body.Append("<w:pPr><w:pageBreakBefore/></w:pPr>");
                if (firstCell) body.Append($"<w:bookmarkStart w:id=\"{bookmarkId}\" w:name=\"{bookmark}\"/>");
                if (text.Length > 0) AppendRun(body, runBase, text.Replace("\r", string.Empty).Replace("\n", "\v"));
                if (firstCell) body.Append($"<w:bookmarkEnd w:id=\"{bookmarkId}\"/>");
                body.Append("</w:p></w:tc>");
            }

            body.Append("</w:tr>");
        }

        body.Append("</w:tbl>");
    }

    /// <summary>
    /// One fully styled table (header colours and bold, stripes on rows 3, 5, …, borders, font, repeating header)
    /// as a Flat-OPC package for a single Range.InsertXML: <see cref="WordScriptToolkit.CreateStyledTable"/> used to
    /// write and shade cell by cell, and Word re-laid out the whole table after each change (300×6: ~20 s).
    /// A bookmark in the first cell lets the caller find the table.
    /// </summary>
    public static string BuildStyledTable(
        string[] headers, string[][] rows, int? headerBg, int? headerFg, int? stripeBg,
        string? fontName, float? fontSize, bool fitWindow, string bookmark)
    {
        var cols = Math.Max(1, headers.Length);
        var colWidth = 9638 / cols;
        var border = "w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"";
        var body = new StringBuilder();
        body.Append("<w:tbl><w:tblPr>")
            .Append(fitWindow ? "<w:tblW w:w=\"5000\" w:type=\"pct\"/>" : "<w:tblW w:w=\"0\" w:type=\"auto\"/>")
            .Append($"<w:tblBorders><w:top {border}/><w:left {border}/><w:bottom {border}/><w:right {border}/><w:insideH {border}/><w:insideV {border}/></w:tblBorders>")
            .Append("<w:tblLayout w:type=\"autofit\"/><w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid>");
        for (var c = 0; c < cols; c++) body.Append($"<w:gridCol w:w=\"{colWidth}\"/>");
        body.Append("</w:tblGrid>");

        var runBase = RunFont(fontName) + Size(fontSize);
        var headerRun = runBase + "<w:b/><w:bCs/>" + Color(headerFg);
        for (var r = 0; r <= rows.Length; r++)
        {
            var cells = r == 0 ? headers : rows[r - 1] ?? [];
            int? fill = r == 0 ? headerBg : (r % 2 == 0 ? stripeBg : null); // rows[1] is table row 3
            body.Append(r == 0 ? "<w:tr><w:trPr><w:tblHeader/></w:trPr>" : "<w:tr>");
            for (var c = 0; c < cols; c++)
            {
                var text = c < cells.Length ? cells[c] ?? string.Empty : string.Empty;
                body.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{colWidth}\" w:type=\"dxa\"/>");
                if (fill is { } f) body.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{BgrToHex(f)}\"/>");
                body.Append("</w:tcPr><w:p>");
                var rPr = r == 0 ? headerRun : runBase;
                if (rPr.Length > 0) body.Append("<w:pPr><w:rPr>").Append(rPr).Append("</w:rPr></w:pPr>");
                if (r == 0 && c == 0) body.Append($"<w:bookmarkStart w:id=\"1\" w:name=\"{bookmark}\"/>");
                if (text.Length > 0) AppendRun(body, rPr, text.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\n', '\v'));
                if (r == 0 && c == 0) body.Append("<w:bookmarkEnd w:id=\"1\"/>");
                body.Append("</w:p></w:tc>");
            }

            body.Append("</w:tr>");
        }

        body.Append("</w:tbl>");
        return Package(body.ToString(), withHeadingStyles: false);
    }

    /// <summary>A run; a vertical tab becomes a line break and a tab a tab, characters XML cannot carry are dropped.</summary>
    private static void AppendRun(StringBuilder body, string rPr, string text)
    {
        body.Append("<w:r>");
        if (rPr.Length > 0) body.Append("<w:rPr>").Append(rPr).Append("</w:rPr>");
        var chunk = new StringBuilder();
        void Flush()
        {
            if (chunk.Length == 0) return;
            body.Append("<w:t xml:space=\"preserve\">").Append(SecurityElement.Escape(chunk.ToString())).Append("</w:t>");
            chunk.Clear();
        }

        foreach (var ch in text)
        {
            switch (ch)
            {
                case '\v':
                    Flush();
                    body.Append("<w:br/>");
                    break;
                case '\t':
                    Flush();
                    body.Append("<w:tab/>");
                    break;
                default:
                    if (ch >= 0x20 && ch != '￾' && ch != '￿')
                    {
                        chunk.Append(ch);
                    }

                    break;
            }
        }

        Flush();
        body.Append("</w:r>");
    }

    // Run-property fragments are kept as tagged strings so a run can pick font / colour / size separately.
    private static string RunFont(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return string.Empty;
        var f = SecurityElement.Escape(fontName.Trim());
        return $"<w:rFonts w:ascii=\"{f}\" w:hAnsi=\"{f}\" w:cs=\"{f}\"/>";
    }

    private static string CodeRunFont() =>
        $"<w:rFonts w:ascii=\"{CodeFont}\" w:hAnsi=\"{CodeFont}\" w:eastAsia=\"{CodeFont}\" w:cs=\"{CodeFont}\"/>";

    private static string Color(int? bgr) => bgr is { } c ? $"<w:color w:val=\"{BgrToHex(c)}\"/>" : string.Empty;

    private static string Size(float? pt)
    {
        if (pt is not > 0) return string.Empty;
        var half = (int)Math.Round(pt.Value * 2, MidpointRounding.AwayFromZero);
        return $"<w:sz w:val=\"{half}\"/><w:szCs w:val=\"{half}\"/>";
    }

    private static string FontOnly(string runBase) => Take(runBase, "<w:rFonts");
    private static string ColorOnly(string runBase) => Take(runBase, "<w:color");
    private static string SizeOnly(string runBase) => Take(runBase, "<w:sz ") + Take(runBase, "<w:szCs");

    private static string Take(string fragments, string tag)
    {
        var at = fragments.IndexOf(tag, StringComparison.Ordinal);
        if (at < 0) return string.Empty;
        var end = fragments.IndexOf("/>", at, StringComparison.Ordinal);
        return end < 0 ? string.Empty : fragments[at..(end + 2)];
    }

    private static string Spacing(MarkdownWordOptions o)
    {
        var attrs = new StringBuilder();
        if (o.SpaceAfterPt.HasValue)
        {
            attrs.Append(CultureInfo.InvariantCulture, $" w:after=\"{(int)Math.Round(Math.Max(0f, o.SpaceAfterPt.Value) * 20)}\"");
        }

        if (o.LineSpacingMultiple is > 0)
        {
            attrs.Append(CultureInfo.InvariantCulture, $" w:line=\"{(int)Math.Round(240 * o.LineSpacingMultiple.Value)}\" w:lineRule=\"auto\"");
        }

        return attrs.Length == 0 ? string.Empty : $"<w:spacing{attrs}/>";
    }

    /// <summary>Word colours are BGR integers (r + g·256 + b·65536); OOXML wants RRGGBB.</summary>
    internal static string BgrToHex(int bgr)
    {
        int r = bgr & 0xFF, g = (bgr >> 8) & 0xFF, b = (bgr >> 16) & 0xFF;
        return $"{r:X2}{g:X2}{b:X2}";
    }

    private static string Package(string body, bool withHeadingStyles)
    {
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" standalone=\"yes\"?><?mso-application progid=\"Word.Document\"?>");
        sb.Append("<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">");
        sb.Append("<pkg:part pkg:name=\"/_rels/.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\"><pkg:xmlData>");
        sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        sb.Append("</pkg:xmlData></pkg:part>");
        if (withHeadingStyles)
        {
            sb.Append("<pkg:part pkg:name=\"/word/_rels/document.xml.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\"><pkg:xmlData>");
            sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            sb.Append("</pkg:xmlData></pkg:part>");
        }

        sb.Append("<pkg:part pkg:name=\"/word/document.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"><pkg:xmlData>");
        sb.Append($"<w:document xmlns:w=\"{WordNs}\"><w:body>").Append(body).Append("</w:body></w:document>");
        sb.Append("</pkg:xmlData></pkg:part>");
        if (withHeadingStyles)
        {
            // Only the built-in names: Word maps "heading N" to the document's own Heading N style (its look, its
            // place in the table of contents), whatever language the user interface is in.
            sb.Append("<pkg:part pkg:name=\"/word/styles.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"><pkg:xmlData>");
            sb.Append($"<w:styles xmlns:w=\"{WordNs}\">");
            for (var n = 1; n <= 9; n++)
            {
                sb.Append($"<w:style w:type=\"paragraph\" w:styleId=\"{HeadingStylePrefix}{n}\"><w:name w:val=\"heading {n}\"/></w:style>");
            }

            sb.Append("</w:styles></pkg:xmlData></pkg:part>");
        }

        sb.Append("</pkg:package>");
        return sb.ToString();
    }
}
