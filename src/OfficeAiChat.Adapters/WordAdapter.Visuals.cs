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
    public async Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync()
    {
        var total = Stopwatch.StartNew();
        string? savedPath = null;
        try { savedPath = InvokeOnUi(() => SavedFilePath(TryGetDocument())); } catch { }
        int? pageCount = null;
        if (savedPath is not null)
        {
            pageCount = (await Task.Run(() => WordPackageIndex.TryGet(savedPath)).ConfigureAwait(false))?.PageCount;
        }

        var result = InvokeOnUi<IReadOnlyList<VisualItemDescriptor>>(() =>
        {
            if (TryGetDocument() is null)
            {
                return [];
            }

            dynamic doc = ActiveDoc();
            IReadOnlyList<VisualItemDescriptor> listed = ListWordVisualsOnUi(doc, 30, TimeBudget.Start(600));
            var items = listed.ToList();

            // Pages are always inspectable, so list them too: the agent can pick page:N in the same step instead of
            // guessing the ID. The page count is not asked from Word (ComputeStatistics lays out the whole document,
            // seconds on a long one); it comes from the saved file, else the first pages are listed without a total.
            var shown = Math.Min(pageCount ?? MaxListedPages, MaxListedPages);
            for (var p = 1; p <= shown; p++)
            {
                items.Add(new VisualItemDescriptor($"page:{p}", "Page", pageCount is int n ? $"Trang {p}/{n}" : $"Trang {p}", $"Trang {p}"));
            }

            return items;
        });

        PerfLog.Record("ListVisuals", "Word", total.ElapsedMilliseconds, 1000, counts: new Dictionary<string, long> { ["items"] = result.Count });
        return result;
    }

    public Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default)
    {
        return Task.FromResult(InvokeOnUi<OfficeImagePayload?>(() =>
        {
            if (TryGetDocument() is null || string.IsNullOrWhiteSpace(visualId))
            {
                return null;
            }

            return ExtractWordVisualOnUi(ActiveDoc(), visualId.Trim());
        }));
    }

    private static void AppendWordVisualContext(StringBuilder sb, dynamic doc, TimeBudget budget, WordPackageIndex? index)
    {
        if (budget.Expired)
        {
            return;
        }

        try
        {
            int inlineCount = SafeCount(() => doc.InlineShapes.Count);
            int shapeCount = SafeCount(() => doc.Shapes.Count);
            var items = ListWordVisualsOnUi(doc, 12, budget);
            if (inlineCount == 0 && shapeCount == 0 && items.Count == 0)
            {
                return;
            }

            var pages = index?.PageCount is int p ? $", {p} trang" : string.Empty;
            sb.AppendLine($"[HÌNH ẢNH & ĐỐI TƯỢNG TRỰC QUAN] ({inlineCount} hình inline, {shapeCount} shape nổi{pages}):");
            foreach (var item in items)
            {
                ScriptKeepAlive.Pulse();
                var size = item.WidthPx > 0 && item.HeightPx > 0 ? $" | {item.WidthPx}x{item.HeightPx}px" : string.Empty;
                var alt = string.IsNullOrWhiteSpace(item.AltText) ? string.Empty : $" | Mô tả: {item.AltText}";
                sb.AppendLine($"- [{item.Id}] ({item.Kind}) {item.Label} | {item.Location}{size}{alt}");
            }

            var totalCount = inlineCount + shapeCount;
            if (totalCount > items.Count)
            {
                sb.AppendLine($"... còn {totalCount - items.Count} đối tượng khác (gọi office_inspect_visual(\"list\") để xem đủ).");
            }

            sb.AppendLine("(Nếu cần nhìn nội dung ảnh/biểu đồ/trang, gọi office_inspect_visual với ID như \"inline:1\", \"shape:1\" hoặc \"page:1\".)");
        }
        catch { }
    }

    /// <summary>
    /// The first <paramref name="maxItems"/> pictures / charts / shapes, walked with the collections' enumerators
    /// (rule R1) and stopped when <paramref name="budget"/> runs out (rule R3).
    /// </summary>
    private static IReadOnlyList<VisualItemDescriptor> ListWordVisualsOnUi(dynamic doc, int maxItems, TimeBudget? budget)
    {
        var items = new List<VisualItemDescriptor>();
        try
        {
            var i = 0;
            foreach (dynamic ils in doc.InlineShapes)
            {
                ScriptKeepAlive.Pulse();
                i++;
                if (items.Count >= maxItems || budget?.Expired == true)
                {
                    break;
                }

                try
                {
                    var kind = GetWordShapeKind(ils, isInline: true);
                    var wPx = PointsToPx(SafeDouble(() => ils.Width));
                    var hPx = PointsToPx(SafeDouble(() => ils.Height));
                    var page = SafePageNumber(ils.Range);
                    var alt = SafeWordAltText(ils);
                    var label = string.IsNullOrWhiteSpace(alt) ? $"{kind} #{i}" : $"{kind} #{i}: {ShortLabel(alt)}";
                    items.Add(new VisualItemDescriptor($"inline:{i}", kind, label, $"Trang {page}", wPx, hPx, alt));
                }
                catch { }
            }

            var s = 0;
            foreach (dynamic shp in doc.Shapes)
            {
                ScriptKeepAlive.Pulse();
                s++;
                if (items.Count >= maxItems || budget?.Expired == true)
                {
                    break;
                }

                try
                {
                    var kind = GetWordShapeKind(shp, isInline: false);
                    var name = SafeString(() => shp.Name);
                    var alt = SafeWordAltText(shp);
                    var wPx = PointsToPx(SafeDouble(() => shp.Width));
                    var hPx = PointsToPx(SafeDouble(() => shp.Height));
                    int page = 1;
                    try { page = SafePageNumber(shp.Anchor); } catch { }
                    var label = !string.IsNullOrWhiteSpace(name) ? name : $"{kind} #{s}";
                    items.Add(new VisualItemDescriptor($"shape:{s}", kind, label, $"Trang {page}", wPx, hPx, alt));
                }
                catch { }
            }
        }
        catch { }

        return items;
    }

    private PinnedSelection? CaptureVisualSelectionOnUi(dynamic doc, dynamic sel, int selInlineCount, int selShapeCount)
    {
        try
        {
            var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
            string label = "Hình ảnh Word";
            string kind = "Picture";
            int pageNum = 1;
            var images = new List<OfficeImagePayload>();

            if (selInlineCount > 0)
            {
                dynamic ils = sel.InlineShapes[1];
                kind = GetWordShapeKind(ils, isInline: true);
                var alt = SafeWordAltText(ils);
                label = string.IsNullOrWhiteSpace(alt) ? $"{kind} đã chọn" : $"{kind}: {ShortLabel(alt)}";
                if (selInlineCount > 1)
                {
                    label = $"{selInlineCount} đối tượng ({label})";
                }
                pageNum = SafePageNumber(ils.Range);

                string? xml = null;
                try { xml = Convert.ToString((object?)sel.Range.WordOpenXML); } catch { }
                if (string.IsNullOrWhiteSpace(xml))
                {
                    try { xml = Convert.ToString((object?)ils.Range.WordOpenXML); } catch { }
                }

                images.AddRange(OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, pinId, label, maxImages: 4));

                if (images.Count == 0)
                {
                    var pageImg = RenderWordPageOnUi(doc, pageNum, pinId, $"Trang {pageNum} ({label})");
                    if (pageImg is not null)
                    {
                        images.Add(pageImg);
                    }
                }

                if (images.Count == 0)
                {
                    return null;
                }

                try { doc.Bookmarks.Add(pinId, sel.Range); } catch { }

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    $"[Hình ảnh Word: {label}]",
                    $"Trang {pageNum} · {label}",
                    0,
                    $"Word {kind} ({images.Count} ảnh)",
                    null,
                    images);
            }
            else if (selShapeCount > 0)
            {
                var shapes = OfficeShapeInspector.CollectShapeRange((object)sel.ShapeRange, maxCount: 32);
                if (shapes.Count == 0)
                {
                    return null;
                }

                var shapeMeta = OfficeShapeInspector.DescribeShapeRange(shapes, OfficeAppType.Word);
                var plainText = OfficeShapeInspector.ExtractPlainTextFromShapes(shapes);
                var namesSummary = OfficeShapeInspector.FormatShapeNamesSummary(shapes, maxListed: 3);
                kind = shapes.Count == 1 ? GetWordShapeKind(shapes[0], isInline: false) : "Shapes";
                label = shapes.Count == 1
                    ? (SafeString(() => ((dynamic)shapes[0]).Name) ?? $"{kind} đã chọn")
                    : $"{shapes.Count} đối tượng ({namesSummary})";

                var pages = new List<int>();
                var seenB64 = new HashSet<string>(StringComparer.Ordinal);
                bool hasVectorOrComposite = false;

                for (var i = 0; i < shapes.Count; i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic shp = shapes[i];
                    try
                    {
                        var p = SafePageNumber(shp.Anchor);
                        if (!pages.Contains(p))
                        {
                            pages.Add(p);
                        }
                    }
                    catch { }

                    var shpKind = GetWordShapeKind(shp, isInline: false);
                    if (shpKind == "Picture")
                    {
                        try
                        {
                            string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                            foreach (var img in OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, $"{pinId}_{i + 1}", label, maxImages: 4))
                            {
                                ScriptKeepAlive.Pulse();
                                if (images.Count >= 6) break;
                                if (seenB64.Add(img.Base64Data))
                                {
                                    images.Add(img);
                                }
                            }
                        }
                        catch { }
                    }
                    else
                    {
                        hasVectorOrComposite = true;
                    }
                }

                if (pages.Count > 0)
                {
                    pageNum = pages[0];
                }
                else
                {
                    pages.Add(1);
                }

                if (hasVectorOrComposite || images.Count == 0)
                {
                    foreach (var p in pages.Take(2))
                    {
                        ScriptKeepAlive.Pulse();
                        if (images.Count >= 6) break;
                        var pageImg = RenderWordPageOnUi(doc, p, $"{pinId}_p{p}", $"Trang {p} ({label})");
                        if (pageImg is not null)
                        {
                            images.Add(pageImg);
                        }
                    }
                }

                if (images.Count == 0 && string.IsNullOrWhiteSpace(shapeMeta) && string.IsNullOrWhiteSpace(plainText))
                {
                    return null;
                }

                try { doc.Bookmarks.Add(pinId, ((dynamic)shapes[0]).Anchor); } catch { }

                var pinText = !string.IsNullOrWhiteSpace(plainText)
                    ? plainText
                    : (shapes.Count > 1 ? $"[Cụm {shapes.Count} đối tượng Word: {label}]" : $"[Đối tượng Word: {label}]");
                var pinWords = !string.IsNullOrWhiteSpace(plainText)
                    ? plainText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length
                    : 0;
                var formatSummary = images.Count > 0
                    ? $"Word {kind} ({images.Count} ảnh)"
                    : $"Word {kind} ({shapes.Count} đối tượng)";

                return new PinnedSelection(
                    pinId,
                    OfficeAppType.Word,
                    pinText,
                    $"Trang {pageNum} · {label}",
                    pinWords,
                    formatSummary,
                    string.IsNullOrWhiteSpace(shapeMeta) ? null : shapeMeta,
                    images.Count > 0 ? images : null);
            }

            return null;
        }
        catch
        {
            return null;
        }
    }

    private OfficeImagePayload? ExtractWordVisualOnUi(dynamic doc, string visualId)
    {
        if (visualId.StartsWith("page:", StringComparison.OrdinalIgnoreCase))
        {
            if (int.TryParse(visualId[5..].Trim(), out var pageNum))
            {
                return RenderWordPageOnUi(doc, pageNum, visualId, $"Trang {pageNum}");
            }

            return null;
        }

        if (visualId.StartsWith("inline:", StringComparison.OrdinalIgnoreCase))
        {
            if (!int.TryParse(visualId[7..].Trim(), out var idx) || idx < 1)
            {
                return null;
            }

            try
            {
                int count = (int)doc.InlineShapes.Count;
                if (idx > count) return null;

                dynamic ils = doc.InlineShapes.Item(idx);
                var kind = GetWordShapeKind(ils, isInline: true);
                var alt = SafeWordAltText(ils);
                var label = string.IsNullOrWhiteSpace(alt) ? $"{kind} #{idx}" : $"{kind} #{idx}: {ShortLabel(alt)}";
                var page = SafePageNumber(ils.Range);

                if (kind == "Picture" || kind == "InlineShape")
                {
                    string? xml = null;
                    try { xml = Convert.ToString((object?)ils.Range.WordOpenXML); } catch { }
                    var extracted = OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, visualId, label, maxImages: 1);
                    if (extracted.Count > 0)
                    {
                        return extracted[0];
                    }
                }
                else
                {
                    // A chart / SmartArt alone, not its whole page (a page full of photos renders several times
                    // slower). Measured safe on a chart linked to a missing workbook: it draws the cached image.
                    try
                    {
                        object? bits = ils.Range.EnhMetaFileBits;
                        if (bits is byte[] emf && emf.Length > 0)
                        {
                            var image = OfficeImageNormalizer.RenderEnhMetaFileBits(emf, visualId, $"{label} (trang {page})", "WordInlineEnhMetaFile");
                            if (image is not null)
                            {
                                return image;
                            }
                        }
                    }
                    catch { }
                }

                return RenderWordPageOnUi(doc, page, visualId, $"Trang {page} (chứa {label})");
            }
            catch
            {
                return null;
            }
        }

        if (visualId.StartsWith("shape:", StringComparison.OrdinalIgnoreCase))
        {
            var key = visualId[6..].Trim();
            if (string.IsNullOrEmpty(key)) return null;

            try
            {
                dynamic? shp = null;
                int count = (int)doc.Shapes.Count;
                if (int.TryParse(key, out var idx) && idx >= 1 && idx <= count)
                {
                    shp = doc.Shapes.Item(idx);
                }
                else
                {
                    for (var s = 1; s <= count; s++)
                    {
                        ScriptKeepAlive.Pulse();
                        dynamic candidate = doc.Shapes.Item(s);
                        if (string.Equals(SafeString(() => candidate.Name), key, StringComparison.OrdinalIgnoreCase))
                        {
                            shp = candidate;
                            break;
                        }
                    }
                }

                if (shp is null) return null;

                var kind = GetWordShapeKind(shp, isInline: false);
                var name = SafeString(() => shp.Name);
                var label = string.IsNullOrWhiteSpace(name) ? $"Shape {key}" : name;
                int page = 1;
                try { page = SafePageNumber(shp.Anchor); } catch { }

                if (kind == "Picture")
                {
                    try
                    {
                        string? xml = Convert.ToString((object?)shp.Anchor.Paragraphs.Item(1).Range.WordOpenXML);
                        var extracted = OpenXmlImageExtractor.ExtractFromWordOpenXml(xml, visualId, label, maxImages: 1);
                        if (extracted.Count == 1)
                        {
                            return extracted[0];
                        }
                    }
                    catch { }
                }

                return RenderWordPageOnUi(doc, page, visualId, $"Trang {page} (chứa {label})");
            }
            catch
            {
                return null;
            }
        }

        return null;
    }

    private OfficeImagePayload? RenderWordPageOnUi(dynamic doc, int pageNum, string id, string label)
    {
        try
        {
            if (pageNum < 1) pageNum = 1;
            dynamic win = _boundWindow ?? doc.ActiveWindow;
            dynamic pane = win.Panes.Item(1);

            // Not Pages.Count: it lays out the whole document (seconds on a long one, rule R8). Item(n) lays out up
            // to page n and throws past the end.
            dynamic page = pane.Pages.Item(pageNum);
            object? rawBits = page.EnhMetaFileBits;
            if (rawBits is byte[] emfBytes && emfBytes.Length > 0)
            {
                return OfficeImageNormalizer.RenderEnhMetaFileBits(emfBytes, id, label, "WordPageEnhMetaFile");
            }
        }
        catch
        {
            // Pages collection may be unavailable in Draft/Outline view.
        }

        return null;
    }

    private static string GetWordShapeKind(dynamic shape, bool isInline)
    {
        try { if ((int)shape.HasChart != 0) return "Chart"; } catch { }
        try { if ((int)shape.HasSmartArt != 0) return "SmartArt"; } catch { }
        try
        {
            int type = (int)shape.Type;
            if (isInline)
            {
                return type switch
                {
                    3 or 4 => "Picture",
                    12 => "Chart",
                    15 => "SmartArt",
                    1 or 2 => "OLE",
                    _ => "InlineShape"
                };
            }

            return type switch
            {
                13 or 11 => "Picture",
                3 => "Chart",
                6 => "Group",
                17 => "TextBox",
                7 or 10 => "OLE",
                _ => "Shape"
            };
        }
        catch
        {
            return isInline ? "InlineShape" : "Shape";
        }
    }

    private static int SafePageNumber(dynamic range)
    {
        try
        {
            int p = (int)range.Information(3 /* wdActiveEndPageNumber */);
            return p > 0 ? p : 1;
        }
        catch
        {
            return 1;
        }
    }

    private static string? SafeWordAltText(dynamic shape)
    {
        var alt = SafeString(() => shape.AlternativeText);
        if (!string.IsNullOrWhiteSpace(alt)) return ShortLabel(alt, 80);
        var title = SafeString(() => shape.Title);
        return string.IsNullOrWhiteSpace(title) ? null : ShortLabel(title, 80);
    }

    private static string ShortLabel(string text, int max = 48)
    {
        var oneLine = text.Replace('\r', ' ').Replace('\n', ' ').Trim();
        return oneLine.Length <= max ? oneLine : oneLine[..max] + "…";
    }
}
