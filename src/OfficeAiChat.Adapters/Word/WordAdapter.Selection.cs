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
    public Task<PinnedSelection?> CaptureCurrentSelectionAsync()
    {
        return Task.FromResult(InvokeOnUi<PinnedSelection?>(() =>
        {
            try
            {
                if (TryGetDocument() is null)
                {
                    return null;
                }

                dynamic doc = ActiveDoc();
                dynamic sel = GetSelection();
                var pinClock = Stopwatch.StartNew();
                long msText = 0, msTrim = 0, msFormat = 0, msStructure = 0, msImages = 0;
                string rawText = Convert.ToString((object?)sel.Text) ?? string.Empty;
                var cleaned = NormalizeWordText(rawText);
                msText = pinClock.ElapsedMilliseconds;

                int selInlineCount = 0;
                int selShapeCount = 0;
                try { selInlineCount = (int)sel.InlineShapes.Count; } catch { }
                try { selShapeCount = (int)sel.ShapeRange.Count; } catch { }

                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    if (selInlineCount == 0 && selShapeCount == 0)
                    {
                        return null;
                    }

                    return CaptureVisualSelectionOnUi(doc, sel, selInlineCount, selShapeCount);
                }

                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                dynamic range = sel.Range;

                while (true)
                {
                    string rangeText = Convert.ToString((object?)range.Text) ?? string.Empty;
                    if (string.IsNullOrEmpty(rangeText))
                    {
                        break;
                    }

                    if (rangeText.StartsWith('\r') || rangeText.StartsWith('\a'))
                    {
                        int prevStart = (int)range.Start;
                        range.MoveStart(1 /* wdCharacter */, 1);
                        if ((int)range.Start == prevStart || (int)range.Start >= (int)range.End)
                        {
                            break;
                        }
                    }
                    else if (rangeText.EndsWith('\r') || rangeText.EndsWith('\a'))
                    {
                        int prevEnd = (int)range.End;
                        range.MoveEnd(1 /* wdCharacter */, -1);
                        if ((int)range.End == prevEnd || (int)range.End <= (int)range.Start)
                        {
                            break;
                        }
                    }
                    else
                    {
                        break;
                    }
                }

                try { doc.Bookmarks.Add(pinId, range); } catch { }
                msTrim = pinClock.ElapsedMilliseconds;

                var formatSummary = ReadFormatSummary(range);
                msFormat = pinClock.ElapsedMilliseconds;
                var structured = ReadStructuredContent(range);
                msStructure = pinClock.ElapsedMilliseconds;
                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;

                IReadOnlyList<OfficeImagePayload>? attachedImages = null;
                try
                {
                    int rangeInlineCount = 0;
                    try { rangeInlineCount = (int)range.InlineShapes.Count; } catch { }
                    if (rangeInlineCount > 0 || selShapeCount > 0)
                    {
                        // One picture at a time: the WordOpenXML of the whole selection carries every picture in it
                        // (tens of MB in a photo report, rule R9).
                        var extracted = new List<OfficeImagePayload>();
                        // B6: the first picture always, more while time allows. Each costs ~100 ms of COM plus a few
                        // hundred ms of decoding/resizing in .NET (measured on W-L), so the allowance is small.
                        // The budget counts attempts, not successes: a picture that cannot be extracted (linked, an
                        // unsupported format) must not make the loop try every picture of a long selection.
                        var imageBudget = TimeBudget.Start(200);
                        var attempts = 0;
                        foreach (dynamic ils in range.InlineShapes)
                        {
                            ScriptKeepAlive.Pulse();
                            if (extracted.Count >= 4 || attempts >= 6 || (attempts > 0 && imageBudget.Expired)) break;
                            attempts++;
                            try
                            {
                                string? xml = Convert.ToString((object?)ils.Range.WordOpenXML);
                                extracted.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{extracted.Count + 1}", "Hình trong vùng ghim", maxImages: 1));
                            }
                            catch { }
                        }

                        if (extracted.Count == 0 && selShapeCount > 0)
                        {
                            foreach (dynamic shp in sel.ShapeRange)
                            {
                                ScriptKeepAlive.Pulse();
                                if (extracted.Count >= 4) break;
                                try
                                {
                                    string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                                    extracted.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{extracted.Count + 1}", "Hình trong vùng ghim", maxImages: 1));
                                }
                                catch { }
                            }
                        }

                        if (extracted.Count > 0)
                        {
                            attachedImages = extracted;
                        }
                    }
                }
                catch { }

                msImages = pinClock.ElapsedMilliseconds;
                PerfLog.Record("CaptureSelection", "Word", msImages, 1000, counts: new Dictionary<string, long>
                {
                    ["chars"] = cleaned.Length,
                    ["images"] = attachedImages?.Count ?? 0,
                    ["msText"] = msText,
                    ["msTrim"] = msTrim - msText,
                    ["msFormat"] = msFormat - msTrim,
                    ["msStructure"] = msStructure - msFormat,
                    ["msImages"] = msImages - msStructure,
                });

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    cleaned,
                    "Vùng chọn Word",
                    words,
                    formatSummary,
                    structured,
                    attachedImages);
            }
            catch
            {
                return null;
            }
        }));
    }

    private static string ReadFormatSummary(dynamic range)
    {
        var parts = new List<string>();
        var fontName = SafeGetFontName(range);
        if (!string.IsNullOrEmpty(fontName)) parts.Add($"Font {fontName}");

        var fontSize = SafeGetFontSize(range);
        if (fontSize > 0 && fontSize < 1000f) parts.Add($"{fontSize:0.#}pt");

        var align = SafeGetAlignment(range) switch
        {
            0 => "Căn trái",
            1 => "Căn giữa",
            2 => "Căn phải",
            3 => "Căn đều 2 bên",
            _ => null
        };
        if (align is not null) parts.Add(align);

        try
        {
            if ((bool)range.Information(12 /* wdWithInTable */))
            {
                parts.Add("Nằm trong Bảng (Table)");
            }
        }
        catch { }

        try
        {
            int omathCount = (int)range.OMaths.Count;
            if (omathCount > 0)
            {
                parts.Add($"Chứa {omathCount} công thức toán (OMath)");
            }
        }
        catch { }

        return parts.Count > 0 ? string.Join(", ", parts) : "Định dạng mặc định Word";
    }

    private static string? ReadStructuredContent(dynamic range)
    {
        try
        {
            if ((bool)range.Information(12 /* wdWithInTable */) && (int)range.Tables.Count >= 1)
            {
                dynamic tbl = range.Tables.Item(1);
                int allRows = (int)tbl.Rows.Count;
                int rows = Math.Min(30, allRows);
                int cols = Math.Min(12, (int)tbl.Columns.Count);
                var sb = new StringBuilder("<table>\n");

                // Fast path: the table's WordprocessingML in one call (exact for merged cells) instead of up to 360 cell
                // reads. Not for tables with pictures (their bytes would come along) or very long tables.
                var grid = new string[rows, cols];
                for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++) grid[r, c] = string.Empty;
                if (allRows <= 1000 && SafeInt(() => tbl.Range.InlineShapes.Count, 1) == 0 &&
                    WordTableXml.TryFill(SafeString(() => tbl.Range.WordOpenXML), grid))
                {
                    for (var r = 0; r < rows; r++)
                    {
                        ScriptKeepAlive.Pulse();
                        sb.Append("  <tr>");
                        for (var c = 0; c < cols; c++) sb.Append($"<td>{NormalizeWordText(grid[r, c])}</td>");
                        sb.AppendLine("</tr>");
                    }

                    sb.Append("</table>");
                    return sb.ToString();
                }

                var seenCellStarts = new HashSet<int>();
                for (var r = 1; r <= rows; r++)
                {
                    ScriptKeepAlive.Pulse();
                    sb.Append("  <tr>");
                    for (var c = 1; c <= cols; c++)
                    {
                        ScriptKeepAlive.Pulse();
                        try
                        {
                            dynamic cellRange = tbl.Cell(r, c).Range;
                            try
                            {
                                int cellStart = (int)cellRange.Start;
                                if (!seenCellStarts.Add(cellStart))
                                {
                                    continue;
                                }
                            }
                            catch { }

                            var val = NormalizeWordText(Convert.ToString((object?)cellRange.Text) ?? string.Empty);
                            sb.Append($"<td>{val}</td>");
                        }
                        catch
                        {
                            // Merged or irregular cell coordinates in Word tables.
                        }
                    }
                    sb.AppendLine("</tr>");
                }
                sb.Append("</table>");
                return sb.ToString();
            }

            if ((int)range.End - (int)range.Start > 1500)
            {
                return null; // more than ~120 words: not worth a word-by-word walk
            }

            int wordCount = (int)range.Words.Count;
            if (wordCount > 120)
            {
                return null;
            }

            var inlineSb = new StringBuilder();
            var hasFormatting = false;
            foreach (dynamic w in range.Words)
            {
                ScriptKeepAlive.Pulse();
                string wt = Convert.ToString((object?)w.Text) ?? string.Empty;
                var bold = false;
                var italic = false;
                try { bold = (int)w.Bold == -1; } catch { }
                try { italic = (int)w.Italic == -1; } catch { }

                if (bold && italic)
                {
                    inlineSb.Append($"<b><i>{wt}</i></b>");
                    hasFormatting = true;
                }
                else if (bold)
                {
                    inlineSb.Append($"<b>{wt}</b>");
                    hasFormatting = true;
                }
                else if (italic)
                {
                    inlineSb.Append($"<i>{wt}</i>");
                    hasFormatting = true;
                }
                else
                {
                    inlineSb.Append(wt);
                }
            }

            return hasFormatting ? NormalizeWordText(inlineSb.ToString()) : null;
        }
        catch
        {
            return null;
        }
    }
}
