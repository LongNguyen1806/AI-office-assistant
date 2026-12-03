using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Documents;
using OfficeAiChat.Core.Performance;

namespace OfficeAiChat.Adapters;

public sealed partial class WordAdapter
{
    /// <summary>
    /// Marks what the AI just wrote with Word's yellow highlighter. The old marking painted Font.Shading over the range:
    /// it overwrote shading the AI had set (grey code backgrounds), and "Xong" could only clear paragraphs
    /// whose shading was uniformly yellow, so every paragraph that also held other shading stayed yellow. The
    /// highlighter is a separate layer: one call clears it for any range, and shading is never touched. Highlights the
    /// user already had inside the range are remembered (hidden bookmarks) and put back on clear.
    /// </summary>
    private void MarkSoftYellowHighlight(dynamic doc, dynamic range)
    {
        try
        {
            range.HighlightColorIndex = WdYellowHighlight;
            _lastHighlightBookmarkId = HighlighterMarkPrefix + Guid.NewGuid().ToString("N")[..8];
            doc.Bookmarks.Add(_lastHighlightBookmarkId, range);
        }
        catch
        {
            // Ignore highlight errors on unsupported ranges.
        }
    }

    /// <summary>
    /// Before an AI edit: clear the previous AI mark, then remember the user's own highlighter marks of the whole
    /// document. Remembering them here — not when marking — matters: text the AI inserts next to a highlighted
    /// paragraph inherits that highlight (Word's typing behaviour), and the AI's own earlier marks are yellow too; read
    /// at marking time, both were taken for the user's highlights and put back after "Xong".
    /// </summary>
    private void BeginEditMarking(dynamic doc)
    {
        ClearLastHighlightInternal(doc);
        try { PreserveUserHighlights(doc, doc.Content); } catch { }
    }

    /// <summary>
    /// Remembers the user's own highlighter marks in <paramref name="range"/> (not earlier AI marks).
    /// Large documents: Word reports a document with tables as "mixed" and Find can return the whole document as one
    /// highlighted stretch, so a stretch is never walked word by word when it is long (rule R4): it is split into
    /// paragraphs, and only short mixed paragraphs into words. Neighbouring pieces of one colour are kept as one span,
    /// and the whole walk stops at <see cref="PreserveHighlightsBudgetMs"/> (what was not reached is not remembered;
    /// the [perf] log says so).
    /// </summary>
    private void PreserveUserHighlights(dynamic doc, dynamic range)
    {
        int existing;
        try { existing = Convert.ToInt32((object)range.HighlightColorIndex); } catch { return; }
        if (existing == 0)
        {
            return; // nothing highlighted in the range: the common case, one COM call
        }

        var total = System.Diagnostics.Stopwatch.StartNew();
        var budget = TimeBudget.Start(PreserveHighlightsBudgetMs);
        List<(int Start, int End)> aiMarks = MarkedSpans(doc, HighlightBookmarkPrefix);
        int start = (int)range.Start, end = (int)range.End;
        int kept = 0, pieces = 0;
        int spanStart = -1, spanEnd = -1, spanColor = 0;

        void KeepSpan(int s, int e, int color)
        {
            if (kept >= MaxKeptHighlights)
            {
                return;
            }

            try
            {
                var name = $"{KeepHighlightPrefix}{color}_{Guid.NewGuid().ToString("N")[..8]}";
                dynamic keptRange = doc.Range(s, e);
                doc.Bookmarks.Add(name, keptRange);
                _keptHighlightText[name] = Convert.ToString((object?)keptRange.Text) ?? string.Empty;
                kept++;
            }
            catch { }
        }

        void Flush()
        {
            if (spanColor > 0 && spanEnd > spanStart)
            {
                KeepSpan(spanStart, spanEnd, spanColor);
            }

            spanColor = 0;
            spanStart = spanEnd = -1;
        }

        void Add(int s, int e, int color)
        {
            pieces++;
            s = Math.Max(s, start);
            e = Math.Min(e, end);
            if (e <= s)
            {
                return;
            }

            if (color is <= 0 or WdUndefined || aiMarks.Any(m => s >= m.Start && e <= m.End))
            {
                Flush();
                return;
            }

            if (color == spanColor && s <= spanEnd + 1)
            {
                spanEnd = Math.Max(spanEnd, e);
                return;
            }

            Flush();
            (spanStart, spanEnd, spanColor) = (s, e, color);
        }

        void AddWords(dynamic part)
        {
            foreach (dynamic word in part.Words)
            {
                ScriptKeepAlive.Pulse();
                if (budget.Expired) return;
                try { Add((int)word.Start, (int)word.End, Convert.ToInt32((object)word.HighlightColorIndex)); } catch { }
            }
        }

        void AddMixed(dynamic part, int s, int e)
        {
            if (e - s <= WordSplitMaxChars)
            {
                AddWords(part);
                return;
            }

            foreach (dynamic para in part.Paragraphs)
            {
                ScriptKeepAlive.Pulse();
                if (budget.Expired) return;
                try
                {
                    dynamic pr = para.Range;
                    int ps = (int)pr.Start, pe = (int)pr.End;
                    int color = Convert.ToInt32((object)pr.HighlightColorIndex);
                    if (color != WdUndefined)
                    {
                        Add(ps, pe, color);
                    }
                    else if (pe - ps <= WordSplitMaxChars)
                    {
                        AddWords(pr);
                    }
                    else
                    {
                        Flush(); // a huge mixed paragraph: not remembered (would cost a word-by-word walk)
                    }
                }
                catch { }
            }
        }

        if (existing != WdUndefined)
        {
            Add(start, end, existing); // the whole range carries one highlight colour
            Flush();
            return;
        }

        // Mixed: walk the highlighted runs (Find on highlight).
        try
        {
            dynamic r = range.Duplicate;
            dynamic find = r.Find;
            find.ClearFormatting();
            find.Text = string.Empty;
            find.Highlight = 1;
            find.Format = true;
            find.Forward = true;
            find.Wrap = 0; // wdFindStop
            for (var guard = 0; guard < 2000 && !budget.Expired && (bool)find.Execute(); guard++)
            {
                ScriptKeepAlive.Pulse();
                int rs = (int)r.Start, re = (int)r.End;
                if (rs >= end || re <= rs)
                {
                    break;
                }

                int color = Convert.ToInt32((object)r.HighlightColorIndex);
                if (color == WdUndefined)
                {
                    AddMixed(r, rs, re);
                }
                else
                {
                    Add(rs, re, color);
                }

                r.SetRange(re, re); // continue after this run (the run may have been split above)
            }
        }
        catch
        {
            // Best effort: never fail the edit over remembering highlights.
        }

        Flush();
        PerfLog.Record("PreserveUserHighlights", "Word", total.ElapsedMilliseconds, PreserveHighlightsBudgetMs, budget.WasHit,
            new Dictionary<string, long> { ["pieces"] = pieces, ["kept"] = kept, ["docChars"] = end - start });
    }

    private static List<(int Start, int End)> MarkedSpans(dynamic doc, string prefix)
    {
        var spans = new List<(int, int)>();
        foreach (string name in (List<string>)BookmarkNames(doc, prefix))
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic r = doc.Bookmarks.Item(name).Range;
                spans.Add(((int)r.Start, (int)r.End));
            }
            catch { }
        }

        return spans;
    }

    /// <summary>Names of the (hidden) bookmarks starting with <paramref name="prefix"/>.</summary>
    private static List<string> BookmarkNames(dynamic doc, string prefix)
    {
        var names = new List<string>();
        var original = false;
        var captured = false;
        try
        {
            original = (bool)doc.Bookmarks.ShowHidden;
            captured = true;
            if (!original)
            {
                doc.Bookmarks.ShowHidden = true;
            }

            int count = (int)doc.Bookmarks.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    string name = Convert.ToString((object?)doc.Bookmarks.Item(i).Name) ?? string.Empty;
                    if (name.StartsWith(prefix, StringComparison.Ordinal))
                    {
                        names.Add(name);
                    }
                }
                catch { }
            }
        }
        catch { }
        finally
        {
            if (captured)
            {
                try { doc.Bookmarks.ShowHidden = original; } catch { }
            }
        }

        return names;
    }

    /// <summary>
    /// Removes an AI mark: the highlighter — one call, like selecting the text and choosing "No Color" — and, only for
    /// a mark left by an older version (<paramref name="legacy"/>), the soft-yellow shading it may have painted.
    /// </summary>
    private static void ClearMark(dynamic range, bool legacy)
    {
        try
        {
            // A bookmark cannot hold the document's final paragraph mark, but a mark over the whole document (or up to
            // its end) highlighted it too: extend to the real end so no yellow mark is left after the last paragraph.
            dynamic content = range.Document.Content;
            if ((int)range.End >= (int)content.End - 1)
            {
                range = range.Document.Range((int)range.Start, (int)content.End);
            }
        }
        catch { }

        try { range.HighlightColorIndex = 0; } catch { }
        if (legacy && MayHoldSoftYellowShading(range))
        {
            ClearRangeShading(range);
        }
    }

    /// <summary>
    /// Cheap pre-check (a few reads for the whole range) before the paragraph-by-paragraph shading clean-up: only a
    /// range whose shading is soft yellow, or mixed (soft yellow next to other shading), can need it.
    /// </summary>
    private static bool MayHoldSoftYellowShading(dynamic range)
    {
        foreach (var read in new Func<int>[]
                 {
                     () => (int)range.Font.Shading.BackgroundPatternColor,
                     () => (int)range.ParagraphFormat.Shading.BackgroundPatternColor,
                     () => (int)range.Shading.BackgroundPatternColor
                 })
        {
            try
            {
                var color = read();
                if (color is SoftYellowWdColor or WdUndefined)
                {
                    return true;
                }
            }
            catch
            {
                return true; // unknown: let the clean-up decide
            }
        }

        return false;
    }

    /// <summary>Names of the hidden AI-highlight and keep bookmarks, read in one pass (ShowHidden toggled once).</summary>
    private static (List<string> Marks, List<string> Keeps) MarkBookmarkNames(dynamic doc)
    {
        var marks = new List<string>();
        var keeps = new List<string>();
        var original = false;
        var captured = false;
        try
        {
            original = (bool)doc.Bookmarks.ShowHidden;
            captured = true;
            if (!original)
            {
                doc.Bookmarks.ShowHidden = true;
            }

            int count = (int)doc.Bookmarks.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    string name = Convert.ToString((object?)doc.Bookmarks.Item(i).Name) ?? string.Empty;
                    if (name.StartsWith(HighlightBookmarkPrefix, StringComparison.Ordinal)) marks.Add(name);
                    else if (name.StartsWith(KeepHighlightPrefix, StringComparison.Ordinal)) keeps.Add(name);
                }
                catch { }
            }
        }
        catch { }
        finally
        {
            if (captured)
            {
                try { doc.Bookmarks.ShowHidden = original; } catch { }
            }
        }

        return (marks, keeps);
    }

    /// <summary>Puts back the user's own highlights remembered before the AI edit.</summary>
    private void RestoreUserHighlights(dynamic doc, IEnumerable<string> keepNames)
    {
        foreach (string name in keepNames)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic bm = doc.Bookmarks.Item(name);
                var parts = name[KeepHighlightPrefix.Length..].Split('_');
                if (int.TryParse(parts[0], out var color) && color > 0)
                {
                    dynamic? target = bm.Range;
                    if (_keptHighlightText.TryGetValue(name, out var original) && original.Length > 0)
                    {
                        // The bookmark may have grown around text the AI inserted: re-highlight only the original text.
                        // Table text has more characters than positions ("\r\a" cell ends), so locate the original from
                        // the end it is anchored to rather than by character offset across the whole range.
                        var now = Convert.ToString((object?)target.Text) ?? string.Empty;
                        int start = (int)target.Start, end = (int)target.End;
                        if (now.EndsWith(original, StringComparison.Ordinal))
                        {
                            target = doc.Range(end - original.Length, end); // the AI inserted before it (the usual case)
                        }
                        else if (now.StartsWith(original, StringComparison.Ordinal))
                        {
                            target = doc.Range(start, start + original.Length); // the AI inserted after it
                        }
                        else if (now.IndexOf(original, StringComparison.Ordinal) is var at and >= 0 && now.Length == end - start)
                        {
                            target = doc.Range(start + at, start + at + original.Length);
                        }
                        else if (!string.Equals(now, original, StringComparison.Ordinal))
                        {
                            target = null; // the AI rewrote that text: nothing of the user's left to restore exactly
                        }
                    }

                    if (target is not null)
                    {
                        target.HighlightColorIndex = color;
                    }
                }

                _keptHighlightText.Remove(name);
                bm.Delete();
            }
            catch { }
        }
    }

    /// <summary>
    /// "Xong": removes every AI mark (this edit's and any left over, also from earlier sessions) and puts back the
    /// user's own highlights. A mark is one HighlightColorIndex = 0 call whatever the document's length; Word does not
    /// redraw until the end (ScreenUpdating off), and the bookmarks are listed once.
    /// </summary>
    private bool ClearLastHighlightInternal(dynamic doc)
    {
        var cleared = false;
        _lastHighlightBookmarkId = null;

        object? screenUpdating = null;
        try
        {
            screenUpdating = (object?)_wordApp.ScreenUpdating;
            _wordApp.ScreenUpdating = false;
        }
        catch
        {
            screenUpdating = null;
        }

        try
        {
            (List<string> marks, List<string> keeps) = ((List<string>, List<string>))MarkBookmarkNames(doc);
            foreach (var name in marks)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic bm = doc.Bookmarks.Item(name);
                    ClearMark(bm.Range, legacy: !name.StartsWith(HighlighterMarkPrefix, StringComparison.Ordinal));
                    bm.Delete();
                    cleared = true;
                }
                catch { }
            }

            // The user's own highlights the AI marked over come back once every AI mark is gone.
            RestoreUserHighlights(doc, keeps);

            // Fallback (older versions): soft-yellow shading on the selection whose bookmark was removed earlier.
            // The highlighter is not cleared here: on a plain selection it could be the user's own.
            try
            {
                dynamic selRange = GetSelection().Range;
                if (MayHoldSoftYellowShading(selRange) && ClearRangeShading(selRange))
                {
                    cleared = true;
                }
            }
            catch { }
        }
        finally
        {
            if (screenUpdating is not null)
            {
                try { _wordApp.ScreenUpdating = screenUpdating; } catch { }
                if (screenUpdating is true)
                {
                    try { _wordApp.ScreenRefresh(); } catch { }
                }
            }
        }

        return cleared;
    }

    private static bool ClearRangeShading(dynamic range)
    {
        var touched = false;
        var inTable = false;
        try { inTable = (bool)range.Information(12 /* wdWithInTable */); } catch { }

        // Level 1: Character & Range level shading (only clear SoftYellowWdColor).
        try
        {
            if ((int)range.Font.Shading.BackgroundPatternColor == SoftYellowWdColor)
            {
                ResetShadingObject(range.Font.Shading);
                touched = true;
            }
        }
        catch { }

        try
        {
            if ((int)range.Shading.BackgroundPatternColor == SoftYellowWdColor)
            {
                ResetShadingObject(range.Shading);
                touched = true;
            }
        }
        catch { }

        // Level 2: Paragraph level shading (only clear SoftYellowWdColor).
        try
        {
            dynamic paras = range.Paragraphs;
            try
            {
                if ((int)paras.Shading.BackgroundPatternColor == SoftYellowWdColor)
                {
                    ResetShadingObject(paras.Shading);
                    touched = true;
                }
            }
            catch { }

            foreach (dynamic p in paras)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    try
                    {
                        if ((int)p.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Shading);
                            touched = true;
                        }
                    }
                    catch { }

                    try
                    {
                        if ((int)p.Range.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Range.Shading);
                            touched = true;
                        }
                    }
                    catch { }

                    try
                    {
                        var fontBg = (int)p.Range.Font.Shading.BackgroundPatternColor;
                        if (fontBg == SoftYellowWdColor)
                        {
                            ResetShadingObject(p.Range.Font.Shading);
                            touched = true;
                        }
                        else if (fontBg == WdUndefined)
                        {
                            // Soft yellow mixed with other shading (e.g. grey code): clear only the yellow words.
                            foreach (dynamic w in p.Range.Words)
                            {
                                ScriptKeepAlive.Pulse();
                                try
                                {
                                    if ((int)w.Font.Shading.BackgroundPatternColor == SoftYellowWdColor)
                                    {
                                        ResetShadingObject(w.Font.Shading);
                                        touched = true;
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }
                catch { }
            }
        }
        catch { }

        // Level 3: Table Cell level shading (preserve non-highlight cell backgrounds).
        if (inTable)
        {
            try
            {
                dynamic cells = range.Cells;
                int cellCount = (int)cells.Count;
                for (var c = 1; c <= cellCount; c++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic cell = cells.Item(c);
                        if ((int)cell.Shading.BackgroundPatternColor == SoftYellowWdColor)
                        {
                            ResetShadingObject(cell.Shading);
                            try { ResetShadingObject(cell.Range.Font.Shading); } catch { }
                            try
                            {
                                cell.Range.Paragraphs.Shading.Texture = 0;
                                cell.Range.Paragraphs.Shading.BackgroundPatternColor = WdColorAutomatic;
                            }
                            catch { }
                            touched = true;
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        return touched;
    }

    private static void ResetShadingObject(dynamic shading)
    {
        shading.Texture = 0;
        shading.BackgroundPatternColor = WdColorAutomatic;
        shading.ForegroundPatternColor = WdColorAutomatic;
    }
}
