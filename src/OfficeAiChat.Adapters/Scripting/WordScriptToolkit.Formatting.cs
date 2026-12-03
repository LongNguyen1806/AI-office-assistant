using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Performance;
using System.Text.RegularExpressions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class WordScriptToolkit
{
    public void SetPageMarginsCm(
        double topCm = 2.0,
        double bottomCm = 2.0,
        double leftCm = 3.0,
        double rightCm = 1.5,
        bool landscape = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(SetPageMarginsCm));
        ValidateMarginCm(topCm, nameof(topCm));
        ValidateMarginCm(bottomCm, nameof(bottomCm));
        ValidateMarginCm(leftCm, nameof(leftCm));
        ValidateMarginCm(rightCm, nameof(rightCm));

        dynamic d = doc ?? Document;
        int secCount = Convert.ToInt32((object?)d.Sections.Count);
        int targetOrientation = landscape ? 1 : 0;

        for (var s = 1; s <= secCount; s++)
        {
            ScriptKeepAlive.Pulse();
            dynamic sec = GetComItem((object)d.Sections, s);
            dynamic ps = sec.PageSetup;
            try
            {
                int current = SafeInt(() => ps.Orientation, targetOrientation);
                if (current != targetOrientation)
                {
                    ps.Orientation = targetOrientation;
                }
            }
            catch
            {
                try { ps.Orientation = targetOrientation; } catch { }
            }

            ps.TopMargin = (float)(topCm * PointsPerCm);
            ps.BottomMargin = (float)(bottomCm * PointsPerCm);
            ps.LeftMargin = (float)(leftCm * PointsPerCm);
            ps.RightMargin = (float)(rightCm * PointsPerCm);
        }
    }

    public void FormatRange(
        dynamic range,
        string? fontName = null,
        float? fontSize = null,
        bool? bold = null,
        bool? italic = null,
        bool? underline = null,
        string? colorHex = null,
        int? alignment = null,
        float? lineSpacingMultiple = null,
        float? spaceBeforePt = null,
        float? spaceAfterPt = null,
        float? firstLineIndentCm = null)
    {
        EnsureWritable(nameof(FormatRange));
        if (range is null) throw new ArgumentNullException(nameof(range));

        dynamic font = range.Font;
        if (!string.IsNullOrWhiteSpace(fontName)) font.Name = fontName.Trim();
        if (fontSize.HasValue && fontSize.Value > 0) font.Size = fontSize.Value;
        if (bold.HasValue) font.Bold = bold.Value ? -1 : 0;
        if (italic.HasValue) font.Italic = italic.Value ? -1 : 0;
        if (underline.HasValue) font.Underline = underline.Value ? 1 : 0;
        if (!string.IsNullOrWhiteSpace(colorHex)) font.Color = ParseHexToOleBgr(colorHex);

        bool touchesParagraph = alignment.HasValue || lineSpacingMultiple.HasValue ||
                                spaceBeforePt.HasValue || spaceAfterPt.HasValue || firstLineIndentCm.HasValue;
        if (touchesParagraph)
        {
            dynamic pf = range.ParagraphFormat;
            if (alignment.HasValue) pf.Alignment = Math.Clamp(alignment.Value, 0, 3);
            if (lineSpacingMultiple.HasValue && lineSpacingMultiple.Value > 0)
            {
                pf.LineSpacingRule = 5; // wdLineSpaceMultiple
                pf.LineSpacing = 12f * lineSpacingMultiple.Value;
            }

            if (spaceBeforePt.HasValue) pf.SpaceBefore = Math.Max(0f, spaceBeforePt.Value);
            if (spaceAfterPt.HasValue) pf.SpaceAfter = Math.Max(0f, spaceAfterPt.Value);
            if (firstLineIndentCm.HasValue) pf.FirstLineIndent = firstLineIndentCm.Value * PointsPerCm;
        }

        NotifyWritten((object)range);
    }

    public void ApplyHeading(dynamic range, int level, string? text = null)
    {
        EnsureWritable(nameof(ApplyHeading));
        if (range is null) throw new ArgumentNullException(nameof(range));
        if (level < 1 || level > 9)
        {
            throw new ArgumentOutOfRangeException(nameof(level), "Cấp Heading phải từ 1 đến 9.");
        }

        dynamic target = range;
        if (text is not null && (int)range.Start == (int)range.End)
        {
            // A cursor position (e.g. the end of the document): the heading becomes its own paragraph there —
            // never merged into the paragraph that already holds text (which would also restyle that text).
            dynamic para = range.Paragraphs[1].Range;
            string paraText = Convert.ToString((object?)para.Text) ?? string.Empty;
            if (paraText.Trim('\r', '\n', '\a', ' ', '\t').Length > 0)
            {
                bool atParagraphStart = (int)range.Start == (int)para.Start;
                if (atParagraphStart)
                {
                    range.InsertBefore("\r");
                    para = range.Document.Range((int)range.Start, (int)range.Start).Paragraphs[1].Range;
                }
                else
                {
                    para.InsertParagraphAfter();
                    para = para.Paragraphs[(int)para.Paragraphs.Count].Range;
                }
            }

            dynamic inner = para.Duplicate;
            inner.End = (int)para.End - 1;
            inner.Text = text.TrimEnd('\r', '\n');
            inner.Style = -(level + 1);
            NotifyWritten((object)inner);
            return;
        }

        if (text is not null)
        {
            bool handledInPlace = false;
            try
            {
                // Keep the trailing paragraph mark (\r) intact when applying a heading to a Paragraph.Range,
                // otherwise range.Text = text deletes the paragraph break and merges adjacent headings/tables.
                string existing = Convert.ToString((object?)range.Text) ?? string.Empty;
                if (existing.EndsWith('\r') || existing.EndsWith('\n'))
                {
                    int start = Convert.ToInt32((object)range.Start);
                    int end = Convert.ToInt32((object)range.End);
                    if (end > start)
                    {
                        dynamic inner = range.Duplicate;
                        inner.End = end - 1;
                        inner.Text = text.TrimEnd('\r', '\n');
                        target = inner;
                        handledInPlace = true;
                    }
                }
            }
            catch
            {
                handledInPlace = false;
            }

            if (!handledInPlace)
            {
                range.Text = text;
            }
        }

        // Word WdBuiltinStyle constants: wdStyleHeading1 = -2 ... wdStyleHeading9 = -10 (locale-independent).
        target.Style = -(level + 1);
        NotifyWritten((object)target);
    }

    public int ReplaceAll(
        string findText,
        string replaceText,
        bool matchCase = false,
        bool matchWholeWord = false,
        dynamic? scopeRange = null)
    {
        EnsureWritable(nameof(ReplaceAll));
        if (string.IsNullOrEmpty(findText))
        {
            throw new ArgumentException("Chuỗi cần tìm không được để trống.", nameof(findText));
        }

        if (findText.Length > MaxFindTextLength)
        {
            throw new ArgumentException(
                $"Chuỗi cần tìm dài {findText.Length} ký tự; Word chỉ tìm được tối đa {MaxFindTextLength} ký tự. Hãy tìm một đoạn đặc trưng ngắn hơn.",
                nameof(findText));
        }

        var replacement = (replaceText ?? string.Empty).Replace("\r\n", "\r").Replace('\n', '\r');

        dynamic scope = scopeRange ?? Document.Content;
        int start = (int)scope.Start;
        int end = (int)scope.End;

        // Find each match, then write the replacement as plain text. Word's own "replace all" caps the replacement at
        // 255 characters and reads ^ codes in it (^p = new paragraph, ^2 = auto-number...), which mangled user text.
        // In the search text, ^ is escaped as ^^ so it is matched literally.
        // Matches are replaced from the END backwards, and the next search covers only the text BEFORE the last
        // match: neither the inserted text nor, with Track Changes on, the deleted text (which stays in the
        // document as a revision) is ever searched again, and the positions still to search never move.
        var pattern = findText.Replace("^", "^^");

        // Fast path (one Word call instead of ~5 per match, rule R2): Word's own replace-all is safe when the
        // replacement is short plain text — no ^ codes, no paragraph breaks, at most 255 characters — and Track
        // Changes is off (then deleted text could be searched again). The count comes from the scope's text.
        if (replacement.Length <= MaxFindTextLength && replacement.IndexOfAny(['^', '\r', '\a', '\v', '\f']) < 0 &&
            !SafeBool(() => Document.TrackRevisions))
        {
            var expected = CountMatches(Convert.ToString((object?)scope.Text) ?? string.Empty, findText, matchCase, matchWholeWord);
            if (expected == 0)
            {
                return 0;
            }

            dynamic all = scope.Duplicate;
            dynamic replaceFind = all.Find;
            try { replaceFind.ClearFormatting(); } catch { }
            try { replaceFind.Replacement.ClearFormatting(); } catch { }

            // FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Forward,
            // Wrap (0 = wdFindStop: only this scope), Format, ReplaceWith, Replace (2 = wdReplaceAll).
            if (Convert.ToBoolean((object?)replaceFind.Execute(
                    pattern, matchCase, matchWholeWord, false, false, false, true, 0, false, replacement, 2)))
            {
                NotifyWritten((object)scope);
                return expected;
            }
        }

        var count = 0;
        while (start < end && count < MaxReplacements)
        {
            dynamic hit = scope.Duplicate;
            hit.SetRange(start, end);
            dynamic find = hit.Find;
            try { find.ClearFormatting(); } catch { }

            // Positional Find.Execute: FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike,
            // MatchAllWordForms, Forward (false = from the end), Wrap (0 = wdFindStop), Format, ReplaceWith,
            // Replace (0 = wdReplaceNone).
            bool found = Convert.ToBoolean((object?)find.Execute(
                pattern, matchCase, matchWholeWord, false, false, false, false, 0, false, string.Empty, 0));
            if (!found)
            {
                break;
            }

            int hitStart = (int)hit.Start;
            int hitEnd = (int)hit.End;
            if (hitStart < start || hitEnd > end || hitEnd <= hitStart)
            {
                break;
            }

            hit.Text = replacement;
            count++;
            end = hitStart;
        }

        if (count > 0)
        {
            NotifyWritten((object)scope);
        }

        return count;
    }

    private const int MaxFindTextLength = 255;

    /// <summary>Occurrences of <paramref name="find"/> as Word's Find counts them (case, whole word).</summary>
    internal static int CountMatches(string text, string find, bool matchCase, bool matchWholeWord)
    {
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.CurrentCultureIgnoreCase;
        var count = 0;
        for (var i = text.IndexOf(find, comparison); i >= 0; i = text.IndexOf(find, i + Math.Max(1, find.Length), comparison))
        {
            if (matchWholeWord &&
                ((i > 0 && char.IsLetterOrDigit(text[i - 1])) || (i + find.Length < text.Length && char.IsLetterOrDigit(text[i + find.Length]))))
            {
                continue;
            }

            count++;
        }

        return count;
    }
    private const int MaxReplacements = 10_000;

    public void SetHeaderFooter(
        string? headerText = null,
        string? footerText = null,
        bool addPageNumbers = false,
        int pageNumberAlignment = 2,
        bool differentFirstPage = false,
        dynamic? doc = null)
    {
        EnsureWritable(nameof(SetHeaderFooter));

        dynamic d = doc ?? Document;
        int secCount = Convert.ToInt32((object?)d.Sections.Count);
        int align = Math.Clamp(pageNumberAlignment, 0, 4);

        for (var s = 1; s <= secCount; s++)
        {
            ScriptKeepAlive.Pulse();
            dynamic sec = GetComItem((object)d.Sections, s);

            if (headerText is not null)
            {
                dynamic hdr = GetComItem((object)sec.Headers, 1); // wdHeaderFooterPrimary = 1
                hdr.Range.Text = headerText;
            }

            if (footerText is not null || addPageNumbers)
            {
                dynamic ftr = GetComItem((object)sec.Footers, 1);
                if (footerText is not null)
                {
                    ftr.Range.Text = footerText;
                }

                if (addPageNumbers)
                {
                    AddPageNumberField(ftr, align);
                }
            }

            // Last: PageNumbers.Add (used before) silently reset "different first page". 0 = first page shows the
            // same header/footer; -1 = the first page (e.g. a cover) has its own, empty one.
            try { sec.PageSetup.DifferentFirstPageHeaderFooter = differentFirstPage ? -1 : 0; } catch { }
        }
    }

    /// <summary>
    /// A PAGE field in its own paragraph at the end of the footer, aligned like the old PageNumbers alignment
    /// (0 left, 1 center, 2 right, 3 inside, 4 outside → right). Skipped when the footer already has one.
    /// </summary>
    private static void AddPageNumberField(dynamic footer, int pageNumberAlignment)
    {
        dynamic story = footer.Range;
        int fieldCount = SafeInt(() => story.Fields.Count, 0);
        for (var i = 1; i <= fieldCount; i++)
        {
            ScriptKeepAlive.Pulse();
            if (SafeInt(() => story.Fields[i].Type, 0) == 33 /* wdFieldPage */)
            {
                return;
            }
        }

        string existing = Convert.ToString((object?)story.Text) ?? string.Empty;
        if (existing.Trim('\r', '\n', ' ', '\t').Length > 0)
        {
            story.InsertParagraphAfter();
        }

        dynamic lastPara = footer.Range.Paragraphs[(int)footer.Range.Paragraphs.Count].Range;
        lastPara.ParagraphFormat.Alignment = pageNumberAlignment switch { 0 => 0, 1 => 1, _ => 2 };
        dynamic at = lastPara.Duplicate;
        at.Collapse(1); // wdCollapseStart
        footer.Range.Fields.Add(at, 33 /* wdFieldPage */);
    }

    public void InsertToc(
        dynamic range,
        int upperLevel = 1,
        int lowerLevel = 3,
        bool includePageNumbers = true)
    {
        EnsureWritable(nameof(InsertToc));
        if (range is null) throw new ArgumentNullException(nameof(range));

        int upper = Math.Clamp(upperLevel, 1, 9);
        int lower = Math.Clamp(lowerLevel, upper, 9);

        dynamic toc = Document.TablesOfContents.Add(
            range,
            true,
            upper,
            lower,
            false,
            string.Empty,
            true,
            includePageNumbers,
            string.Empty,
            true,
            true,
            true);
        try { toc.Update(); } catch { }
        NotifyWritten((object)range);
    }
}
