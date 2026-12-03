using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Performance;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class WordScriptToolkit
{
    /// <summary>
    /// Writes Markdown content into the document with real Word formatting: # headings → built-in Heading styles,
    /// paragraphs → Normal, - / 1. items → bullet / numbered lists (indent = level), &gt; quotes, | pipe tables |
    /// (styled like <see cref="CreateStyledTable"/>), **bold**, *italic*, and a line <c>\pagebreak</c>.
    /// Default: appends at the end of the document. <paramref name="after"/>: inserts right after that range's paragraph.
    /// <paramref name="replaceDocument"/>: clears the document first. Returns a short summary for verification.
    /// </summary>
    public string InsertMarkdown(
        string markdown,
        dynamic? after = null,
        bool replaceDocument = false,
        string? fontName = null,
        float? fontSize = null,
        string? textColorHex = null,
        string? headingColorHex = null,
        float? lineSpacingMultiple = null,
        float? spaceAfterPt = null,
        bool justify = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(InsertMarkdown));
        var blocks = MarkdownBlockParser.Parse(markdown);
        if (blocks.Count == 0)
        {
            return "Không có nội dung Markdown để chèn.";
        }

        dynamic d = doc ?? Document;
        int? textColor = TryParseColorOrNull(textColorHex);
        int? headingColor = TryParseColorOrNull(headingColorHex);

        // pos = start of an EMPTY paragraph that the next block is written into.
        int pos;
        if (replaceDocument)
        {
            d.Content.Delete();
            pos = (int)d.Content.Start;
        }
        else if (after is not null)
        {
            dynamic anchorPara = after.Paragraphs[(int)after.Paragraphs.Count].Range;
            pos = (int)anchorPara.End;
            if (pos >= (int)d.Content.End)
            {
                d.Content.InsertParagraphAfter();
                pos = (int)d.Paragraphs.Last.Range.Start;
            }
            else
            {
                d.Range(pos, pos).InsertBefore("\r");
            }
        }
        else
        {
            dynamic lastPara = d.Paragraphs.Last.Range;
            var lastText = Convert.ToString((object?)lastPara.Text) ?? string.Empty;
            if (lastText.Trim('\r', '\n', ' ', '\a').Length == 0 && (int)lastPara.Tables.Count == 0)
            {
                pos = (int)lastPara.Start;
            }
            else
            {
                d.Content.InsertParagraphAfter();
                pos = (int)d.Paragraphs.Last.Range.Start;
            }
        }

        int startPos = pos;
        int headings = 0, paragraphs = 0, listItems = 0, tables = 0, codeBlocks = 0, inlineCode = 0;
        bool pageBreakBeforeNext = false;
        var listRun = new List<(int Start, int Level)>();
        var warnings = new List<string>();
        MarkdownBlockKind? listKind = null;

        // Fast path: the whole content in one InsertXML call. Falls back to the paragraph-by-paragraph writer below
        // only when Word refuses the XML before anything was written.
        var xmlResult = DisableXmlInsertForTests ? null : TryInsertMarkdownXml(
            d,
            pos,
            blocks,
            new MarkdownWordOptions(fontName, fontSize, textColor, headingColor, lineSpacingMultiple, spaceAfterPt, justify));
        if (xmlResult is not null)
        {
            return xmlResult;
        }

        void FlushList()
        {
            if (listRun.Count == 0) return;
            ApplyListFormat(d, listRun, listKind == MarkdownBlockKind.Numbered, warnings);
            listRun.Clear();
            listKind = null;
        }

        for (var i = 0; i < blocks.Count; i++)
        {
            ScriptKeepAlive.Pulse();
            var block = blocks[i];
            if (block.Kind == MarkdownBlockKind.PageBreak)
            {
                pageBreakBeforeNext = true;
                continue;
            }

            var isList = block.Kind is MarkdownBlockKind.Bullet or MarkdownBlockKind.Numbered;
            if (!isList || listKind != block.Kind)
            {
                FlushList();
            }

            if (block.Kind == MarkdownBlockKind.Table)
            {
                dynamic tbl = CreateStyledTable(d.Range(pos, pos), block.Headers!, block.Rows ?? [], fontName: fontName, fontSize: fontSize);
                if (pageBreakBeforeNext)
                {
                    try { tbl.Rows[1].Range.ParagraphFormat.PageBreakBefore = -1; } catch { }
                    pageBreakBeforeNext = false;
                }

                tables++;
                pos = (int)tbl.Range.End;
                if (i < blocks.Count - 1)
                {
                    dynamic next = d.Range(pos, pos).Paragraphs[1].Range;
                    var nextText = Convert.ToString((object?)next.Text) ?? string.Empty;
                    // Word keeps a paragraph after every table; reuse it when empty, otherwise open a new one.
                    bool reusable = nextText.Trim('\r', '\n', '\a').Length == 0 && (int)next.Tables.Count == 0;
                    if (!reusable)
                    {
                        d.Range(pos, pos).InsertBefore("\r");
                    }
                }

                continue;
            }

            if (block.Kind == MarkdownBlockKind.CodeBlock)
            {
                pos = WriteCodeBlock(d, pos, block.Text, fontSize, pageBreakBeforeNext);
                pageBreakBeforeNext = false;
                codeBlocks++;
                if (blocks.Skip(i + 1).Any(b => b.Kind != MarkdownBlockKind.PageBreak))
                {
                    d.Range(pos, pos).InsertAfter("\r");
                    pos += 1;
                    // The new paragraph inherits the code look: give it back the body formatting.
                    try
                    {
                        dynamic nextPara = d.Range(pos, pos).Paragraphs[1].Range;
                        nextPara.Style = -1;
                        nextPara.ParagraphFormat.Reset();
                        nextPara.Font.Reset();
                    }
                    catch { }
                }

                continue;
            }

            // Write the block into the empty paragraph at pos.
            var text = block.Text.Replace("\r", string.Empty).Replace("\n", "\v");
            dynamic r = d.Range(pos, pos);
            if (text.Length > 0) r.InsertAfter(text);
            r = d.Range(pos, pos + text.Length);
            dynamic para = r.Paragraphs[1].Range;

            try { para.ListFormat.RemoveNumbers(); } catch { }
            if (block.Kind == MarkdownBlockKind.Heading)
            {
                para.Style = -(Math.Clamp(block.Level, 1, 9) + 1); // wdStyleHeading1..9
                try { r.Font.Reset(); } catch { }
                if (!string.IsNullOrWhiteSpace(fontName)) r.Font.Name = fontName.Trim();
                if (headingColor.HasValue) r.Font.Color = headingColor.Value;
                headings++;
            }
            else
            {
                para.Style = -1; // wdStyleNormal
                try { para.ParagraphFormat.Reset(); } catch { }
                try { r.Font.Reset(); } catch { }
                if (!string.IsNullOrWhiteSpace(fontName)) r.Font.Name = fontName.Trim();
                if (fontSize is > 0) r.Font.Size = fontSize.Value;
                if (textColor.HasValue) r.Font.Color = textColor.Value;
                dynamic pf = para.ParagraphFormat;
                if (lineSpacingMultiple is > 0)
                {
                    pf.LineSpacingRule = 5; // wdLineSpaceMultiple
                    pf.LineSpacing = 12f * lineSpacingMultiple.Value;
                }

                if (spaceAfterPt.HasValue) pf.SpaceAfter = Math.Max(0f, spaceAfterPt.Value);
                if (justify && block.Kind is MarkdownBlockKind.Paragraph or MarkdownBlockKind.Quote) pf.Alignment = 3;
                if (block.Kind == MarkdownBlockKind.Quote)
                {
                    pf.LeftIndent = 1f * PointsPerCm;
                    r.Font.Italic = -1;
                }

                if (isList)
                {
                    listKind = block.Kind;
                    listRun.Add((pos, block.Level));
                    listItems++;
                }
                else
                {
                    paragraphs++;
                }
            }

            foreach (var span in block.Spans)
            {
                ScriptKeepAlive.Pulse();
                dynamic sr = d.Range(pos + span.Start, pos + span.Start + span.Length);
                if (span.Bold) sr.Font.Bold = -1;
                if (span.Italic) sr.Font.Italic = -1;
                if (span.Code)
                {
                    try
                    {
                        SetCodeFont(sr.Font);
                        sr.Font.Color = CodeTextColor;
                        sr.Font.Shading.BackgroundPatternColor = CodeBackgroundColor;
                        inlineCode++;
                    }
                    catch { }
                }
            }

            if (pageBreakBeforeNext)
            {
                para.ParagraphFormat.PageBreakBefore = -1;
                pageBreakBeforeNext = false;
            }

            pos += text.Length;
            bool hasMoreContent = blocks.Skip(i + 1).Any(b => b.Kind != MarkdownBlockKind.PageBreak);
            if (hasMoreContent)
            {
                d.Range(pos, pos).InsertAfter("\r"); // split: the next empty paragraph starts after this mark
                pos += 1;
            }
        }

        FlushList();
        NotifyWritten((object)d.Range(startPos, Math.Max(startPos, pos)));
        var summary = $"Đã chèn Markdown: {headings} heading, {paragraphs} đoạn, {listItems} mục danh sách, {tables} bảng" +
                      (codeBlocks > 0 ? $", {codeBlocks} khối code" : string.Empty) +
                      (inlineCode > 0 ? $", {inlineCode} đoạn code ngắn" : string.Empty) + ".";
        return warnings.Count == 0 ? summary : summary + " Cảnh báo: " + string.Join("; ", warnings.Distinct()) + ".";
    }

    /// <summary>
    /// Writes <paramref name="blocks"/> into the empty paragraph at <paramref name="pos"/> with one Range.InsertXML
    /// call, then applies what XML alone does not give the same result for: Word's list commands (numbering that
    /// restarts per list, nested levels) and <see cref="StyleTable"/> (header colours, stripes, fit to window), plus a
    /// check that every heading got its Heading style. Returns null when Word refused the XML (nothing written).
    /// </summary>
    private string? TryInsertMarkdownXml(dynamic d, int pos, IReadOnlyList<MarkdownBlock> blocks, MarkdownWordOptions options)
    {
        var prefix = "_OfficeAiMd" + Guid.NewGuid().ToString("N")[..6];
        var built = MarkdownWordXml.Build(blocks, options, prefix);

        int before = (int)d.Content.End;
        try
        {
            d.Range(pos, pos).InsertXML(built.Xml);
        }
        catch
        {
            if ((int)d.Content.End != before)
            {
                throw; // something was written: do not write it a second time
            }

            return null;
        }

        ScriptKeepAlive.Pulse();
        int end = pos + ((int)d.Content.End - before);
        var warnings = new List<string>();
        var bookmarks = d.Bookmarks;

        dynamic? Bookmark(string name)
        {
            try { return (bool)bookmarks.Exists(name) ? bookmarks.Item(name) : null; }
            catch { return null; }
        }

        // Headings: the styles part maps "heading N" to the document's own style; re-apply it if a document lacked it.
        foreach (var (name, level) in built.HeadingBookmarks)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic? bm = Bookmark(name);
                if (bm is null) continue;
                dynamic para = bm.Range.Paragraphs[1];
                if (Convert.ToInt32((object?)para.OutlineLevel) != level)
                {
                    para.Style = -(level + 1);
                }
            }
            catch { }
        }

        // Lists: one run per list, as in the paragraph writer (numbering restarts at each new list).
        foreach (var run in built.ListItems.GroupBy(item => item.Run))
        {
            ScriptKeepAlive.Pulse();
            var items = new List<(int Start, int Level)>();
            foreach (var item in run)
            {
                ScriptKeepAlive.Pulse();
                dynamic? bm = Bookmark(item.Bookmark);
                if (bm is not null) items.Add(((int)bm.Range.Start, item.Level));
            }

            if (items.Count > 0)
            {
                ApplyListFormat(d, items, run.First().Numbered, warnings);
            }
        }

        // Tables: the same styling CreateStyledTable gives a table.
        foreach (var name in built.TableBookmarks)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic? bm = Bookmark(name);
                if (bm is null) continue;
                dynamic tbl = bm.Range.Tables[1];
                StyleTable(tbl, fontName: options.FontName, fontSize: options.FontSize, repeatHeader: true, autoFitWindow: true);
            }
            catch (Exception ex)
            {
                warnings.Add($"không định dạng được bảng ({ex.GetType().Name}: {ex.Message})");
            }
        }

        foreach (var name in built.HeadingBookmarks.Select(h => h.Bookmark)
                     .Concat(built.ListItems.Select(l => l.Bookmark))
                     .Concat(built.TableBookmarks))
        {
            try { Bookmark(name)?.Delete(); } catch { }
        }

        NotifyWritten((object)d.Range(pos, Math.Max(pos, end)));
        var summary = $"Đã chèn Markdown: {built.Headings} heading, {built.Paragraphs} đoạn, {built.ListItems.Count} mục danh sách, {built.Tables} bảng" +
                      (built.CodeBlocks > 0 ? $", {built.CodeBlocks} khối code" : string.Empty) +
                      (built.InlineCode > 0 ? $", {built.InlineCode} đoạn code ngắn" : string.Empty) + ".";
        return warnings.Count == 0 ? summary : summary + " Cảnh báo: " + string.Join("; ", warnings.Distinct()) + ".";
    }

    /// <summary>Bullet / number formatting of one list (the paragraphs starting at the given positions).</summary>
    private static void ApplyListFormat(dynamic d, IReadOnlyList<(int Start, int Level)> listRun, bool numbered, List<string> warnings)
    {
        try
        {
            dynamic listRange = d.Range(listRun[0].Start, listRun[^1].Start);
            listRange.End = (int)d.Range(listRun[^1].Start, listRun[^1].Start).Paragraphs[1].Range.End;
            if (listRun.All(item => item.Level <= 1))
            {
                if (numbered) listRange.ListFormat.ApplyNumberDefault();
                else listRange.ListFormat.ApplyBulletDefault();
            }
            else
            {
                // The default bullet/number templates have a single level, so nested items need an outline template.
                listRange.ListFormat.ApplyListTemplate(CreateMultiLevelListTemplate(d, numbered), false, 2 /* wdListApplyToSelection */);
                foreach (var (start, level) in listRun)
                {
                    ScriptKeepAlive.Pulse();
                    try { d.Range(start, start).Paragraphs[1].Range.ListFormat.ListLevelNumber = level; } catch { }
                }
            }
        }
        catch (Exception ex)
        {
            // Text is already in place; report so the agent can fix the list formatting itself.
            warnings.Add($"không áp dụng được định dạng danh sách ({ex.GetType().Name}: {ex.Message})");
        }
    }

    private const string CodeFontName = "Consolas";

    /// <summary>
    /// Consolas for every font slot: Word files box-drawing characters (├── │ └──, used in folder trees) under the East
    /// Asian slot, so setting only Font.Name left them in the body font and the line mixed.
    /// </summary>
    private static void SetCodeFont(dynamic font)
    {
        font.Name = CodeFontName;
        try { font.NameAscii = CodeFontName; } catch { }
        try { font.NameOther = CodeFontName; } catch { }
        try { font.NameFarEast = CodeFontName; } catch { }
    }

    /// <summary>
    /// Writes a fenced code block into the empty paragraph at <paramref name="pos"/>: one paragraph per code line,
    /// Consolas on a light grey background, single spacing, indentation kept, the block kept on one page when it fits.
    /// Returns the position right after the last code line (before its paragraph mark).
    /// </summary>
    private static int WriteCodeBlock(dynamic d, int pos, string code, float? bodyFontSize, bool pageBreakBefore)
    {
        // Leading spaces matter in code; tabs become 4 spaces so the indentation looks the same in Word.
        var lines = code.Replace("\t", "    ").Split('\n');
        var text = string.Join("\r", lines.Select(l => l.Replace("\v", string.Empty)));
        dynamic r = d.Range(pos, pos);
        r.InsertAfter(text);
        dynamic block = d.Range(pos, pos + text.Length);
        int count;
        try { count = (int)block.Paragraphs.Count; } catch { count = lines.Length; }

        try { block.ListFormat.RemoveNumbers(); } catch { }
        block.Style = -1; // wdStyleNormal
        try { block.ParagraphFormat.Reset(); } catch { }
        try { block.Font.Reset(); } catch { }

        dynamic font = block.Font;
        SetCodeFont(font);
        font.Size = Math.Max(8f, (bodyFontSize is > 0 ? bodyFontSize.Value : 11f) - 1.5f);
        font.Color = CodeTextColor;

        dynamic pf = block.ParagraphFormat;
        pf.Alignment = 0;
        pf.LineSpacingRule = 0; // single
        pf.SpaceBefore = 0f;
        pf.SpaceAfter = 0f;
        pf.LeftIndent = 6f;
        pf.RightIndent = 6f;
        pf.KeepTogether = -1;
        pf.KeepWithNext = -1;
        pf.Shading.BackgroundPatternColor = CodeBackgroundColor;

        try
        {
            dynamic first = block.Paragraphs[1].Range.ParagraphFormat;
            first.SpaceBefore = 4f;
            if (pageBreakBefore) first.PageBreakBefore = -1;
            dynamic last = block.Paragraphs[count].Range.ParagraphFormat;
            last.SpaceAfter = 8f;
            last.KeepWithNext = 0; // the block stays together, but need not stick to what follows
        }
        catch { }

        return pos + text.Length;
    }

    /// <summary>9-level list template: bullets • ◦ ▪ or numbers 1. a. i., each level indented 0.63 cm more.</summary>
    private static dynamic CreateMultiLevelListTemplate(dynamic doc, bool numbered)
    {
        const float step = 18f; // points per level
        string[] bullets = ["•", "◦", "▪"];
        int[] numberStyles = [0 /* arabic */, 4 /* lowercase letter */, 2 /* lowercase roman */];
        dynamic template = Step("ListTemplates.Add", () => doc.ListTemplates.Add(true))!;
        for (var lvl = 1; lvl <= 9; lvl++)
        {
            ScriptKeepAlive.Pulse();
            dynamic level = template.ListLevels[lvl];
            var n = lvl;
            if (numbered)
            {
                Step("NumberFormat", () => level.NumberFormat = $"%{n}.");
                Step("NumberStyle", () => level.NumberStyle = numberStyles[(n - 1) % 3]);
            }
            else
            {
                Step("NumberFormat", () => level.NumberFormat = bullets[(n - 1) % 3]);
                Step("NumberStyle", () => level.NumberStyle = 23); // wdListNumberStyleBullet
            }

            Step("TrailingCharacter", () => level.TrailingCharacter = 0); // tab
            Step("Alignment", () => level.Alignment = 0);
            Step("TextPosition", () => level.TextPosition = step * n);
            Step("TabPosition", () => level.TabPosition = step * n);
            Step("NumberPosition", () => level.NumberPosition = step * (n - 1));
            try { level.StartAt = 1; } catch { }
        }

        return template;

        static object? Step(string name, Func<object?> action)
        {
            try { return action(); }
            catch (Exception ex) { throw new InvalidOperationException($"{name}: {ex.Message}", ex); }
        }
    }
}
