using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

public sealed partial class PowerPointAdapter
{
    public Task<PinnedSelection?> CaptureCurrentSelectionAsync()
    {
        return Task.FromResult(InvokeOnUi<PinnedSelection?>(() =>
        {
            try
            {
                if (TryGetWindow() is null)
                {
                    return null;
                }

                dynamic pres = Pres();
                dynamic sel = Win().Selection;
                int selType = (int)sel.Type;
                dynamic slide = Win().View.Slide;
                int slideId = (int)slide.SlideID;
                int slideIndex = (int)slide.SlideIndex;

                if (selType == 1 /* ppSelectionSlides */)
                {
                    var slidePinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                    var slideImg = ExportSlideToPayload(pres, slide, slidePinId, $"Slide {slideIndex}");
                    if (slideImg is null)
                    {
                        return null;
                    }

                    return new PinnedSelection(
                        slidePinId,
                        OfficeAppType.PowerPoint,
                        $"[Slide {slideIndex} PowerPoint]",
                        $"Slide {slideIndex}",
                        0,
                        $"PowerPoint Slide {slideIndex}",
                        null,
                        [slideImg]);
                }

                dynamic textRange;
                string shapeName;

                if (selType == 3 /* ppSelectionText */)
                {
                    textRange = sel.TextRange;
                    dynamic shape = textRange.Parent.Parent;
                    shapeName = Convert.ToString((object?)shape.Name) ?? string.Empty;
                }
                else if (selType == 2 /* ppSelectionShapes */)
                {
                    var selectedShapes = OfficeShapeInspector.CollectShapeRange((object)sel.ShapeRange, maxCount: 32);
                    if (selectedShapes.Count == 0)
                    {
                        return null;
                    }

                    dynamic firstShape = selectedShapes[0];
                    shapeName = Convert.ToString((object?)firstShape.Name) ?? "Shape";
                    var firstKind = ClassifyPowerPointShape(firstShape);

                    if (selectedShapes.Count == 1)
                    {
                        var hasText = false;
                        try
                        {
                            if ((int)firstShape.HasTextFrame != 0 && (int)firstShape.TextFrame.HasText != 0)
                            {
                                var probeText = Convert.ToString((object?)firstShape.TextFrame.TextRange.Text) ?? string.Empty;
                                hasText = !string.IsNullOrWhiteSpace(probeText);
                            }
                        }
                        catch { }

                        if (hasText)
                        {
                            textRange = firstShape.TextFrame.TextRange;
                            var textPinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                            string rawShapeText = Convert.ToString((object?)textRange.Text) ?? string.Empty;
                            var cleanedShapeText = rawShapeText.Replace('\r', '\n').Trim();
                            if (string.IsNullOrWhiteSpace(cleanedShapeText) || string.IsNullOrEmpty(shapeName))
                            {
                                return null;
                            }

                            int tStart = (int)textRange.Start;
                            int tLen = (int)textRange.Length;
                            _pins[textPinId] = (slideId, shapeName, tStart, tLen);

                            var singleMeta = OfficeShapeInspector.DescribeShapeRange(selectedShapes, OfficeAppType.PowerPoint);
                            IReadOnlyList<OfficeImagePayload>? shapeVisuals = null;
                            if (firstKind is "Picture" or "Chart" or "SmartArt" or "Group" or "Table" ||
                                IsStyledNonPlaceholderShape(selectedShapes[0]))
                            {
                                var exported = ExportShapeSelectionVisualsOnUi(
                                    pres,
                                    slide,
                                    (object)sel.ShapeRange,
                                    selectedShapes,
                                    textPinId,
                                    slideIndex,
                                    $"{shapeName} (Slide {slideIndex})");
                                if (exported.Count > 0)
                                {
                                    shapeVisuals = exported;
                                }
                            }

                            var shapeWords = cleanedShapeText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                            return new PinnedSelection(
                                textPinId,
                                OfficeAppType.PowerPoint,
                                cleanedShapeText,
                                $"Slide {slideIndex} · {shapeName}",
                                shapeWords,
                                $"PowerPoint Slide {slideIndex} ({shapeName})",
                                string.IsNullOrWhiteSpace(singleMeta) ? null : singleMeta,
                                shapeVisuals);
                        }
                    }

                    var visualPinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                    var contentBuilder = new StringBuilder();
                    var plainTextAll = OfficeShapeInspector.ExtractPlainTextFromShapes(selectedShapes);
                    if (!string.IsNullOrWhiteSpace(plainTextAll))
                    {
                        contentBuilder.AppendLine(plainTextAll);
                    }

                    foreach (var shpObj in selectedShapes)
                    {
                        ScriptKeepAlive.Pulse();
                        var st = ExtractShapeStructuredText(shpObj);
                        if (!string.IsNullOrWhiteSpace(st))
                        {
                            contentBuilder.AppendLine(st);
                        }
                    }

                    var contentText = contentBuilder.ToString().Trim();
                    var shapeMeta = OfficeShapeInspector.DescribeShapeRange(selectedShapes, OfficeAppType.PowerPoint);
                    var structuredContent = !string.IsNullOrWhiteSpace(contentText) && !string.IsNullOrWhiteSpace(shapeMeta)
                        ? $"{contentText}\n\n{shapeMeta}"
                        : (!string.IsNullOrWhiteSpace(contentText) ? contentText : shapeMeta);

                    var namesSummary = OfficeShapeInspector.FormatShapeNamesSummary(selectedShapes, maxListed: 3);
                    var single = selectedShapes.Count == 1;
                    var location = single
                        ? $"Slide {slideIndex} · {shapeName}"
                        : $"Slide {slideIndex} · {selectedShapes.Count} đối tượng ({namesSummary})";
                    var visualLabel = single
                        ? $"{shapeName} (Slide {slideIndex})"
                        : $"{selectedShapes.Count} đối tượng ({namesSummary}) - Slide {slideIndex}";
                    var formatSummary = single
                        ? $"PowerPoint {firstKind} ({shapeName})"
                        : $"PowerPoint {selectedShapes.Count} đối tượng ({namesSummary})";

                    var visuals = ExportShapeSelectionVisualsOnUi(
                        pres,
                        slide,
                        (object)sel.ShapeRange,
                        selectedShapes,
                        visualPinId,
                        slideIndex,
                        visualLabel);

                    if (visuals.Count == 0 && string.IsNullOrWhiteSpace(contentText) && string.IsNullOrWhiteSpace(shapeMeta))
                    {
                        return null;
                    }

                    var pinText = !string.IsNullOrWhiteSpace(contentText)
                        ? contentText
                        : (single
                            ? $"[Đối tượng PowerPoint: {shapeName}]"
                            : $"[Cụm {selectedShapes.Count} đối tượng PowerPoint: {namesSummary}]");
                    var pinWords = !string.IsNullOrWhiteSpace(contentText)
                        ? contentText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length
                        : 0;

                    return new PinnedSelection(
                        visualPinId,
                        OfficeAppType.PowerPoint,
                        pinText,
                        location,
                        pinWords,
                        formatSummary,
                        string.IsNullOrWhiteSpace(structuredContent) ? null : structuredContent,
                        visuals.Count > 0 ? visuals : null);
                }
                else
                {
                    return null;
                }

                if (string.IsNullOrEmpty(shapeName))
                {
                    return null;
                }

                string rawText = Convert.ToString((object?)textRange.Text) ?? string.Empty;
                var cleaned = rawText.Replace('\r', '\n').Trim();
                if (string.IsNullOrWhiteSpace(cleaned))
                {
                    return null;
                }

                int start = (int)textRange.Start;
                int length = (int)textRange.Length;
                var pinId = "_OfficeAiPin_" + Guid.NewGuid().ToString("N")[..8];
                _pins[pinId] = (slideId, shapeName, start, length);

                var words = cleaned.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                return new PinnedSelection(
                    pinId,
                    OfficeAppType.PowerPoint,
                    cleaned,
                    $"Slide {slideIndex} · {shapeName}",
                    words,
                    $"PowerPoint Slide {slideIndex} ({shapeName})");
            }
            catch
            {
                return null;
            }
        }));
    }

    private List<OfficeImagePayload> ExportShapeSelectionVisualsOnUi(
        dynamic pres,
        dynamic slide,
        object shapeRangeObj,
        IReadOnlyList<object> shapes,
        string pinId,
        int slideIndex,
        string label)
    {
        var results = new List<OfficeImagePayload>();
        if (shapes.Count == 0)
        {
            return results;
        }

        // Primary: Hybrid WYSIWYG Slide Export + Crop to union bounding box when inside slide bounds.
        var bounds = OfficeShapeInspector.ComputeUnionBoundsPt(shapes);
        double slideW = SafeDouble(() => pres.PageSetup.SlideWidth);
        double slideH = SafeDouble(() => pres.PageSetup.SlideHeight);
        if (bounds is not null && slideW > 0 && slideH > 0)
        {
            double ix1 = Math.Max(0, bounds.Left);
            double iy1 = Math.Max(0, bounds.Top);
            double ix2 = Math.Min(slideW, bounds.Right);
            double iy2 = Math.Min(slideH, bounds.Bottom);
            double shapeArea = Math.Max(1.0, bounds.Width * bounds.Height);
            double interArea = Math.Max(0.0, ix2 - ix1) * Math.Max(0.0, iy2 - iy1);

            if (interArea / shapeArea >= 0.85)
            {
                double pad = Math.Clamp(Math.Max(bounds.Width, bounds.Height) * 0.05, 8.0, 24.0);
                double normLeft = Math.Clamp((bounds.Left - pad) / slideW, 0.0, 1.0);
                double normTop = Math.Clamp((bounds.Top - pad) / slideH, 0.0, 1.0);
                double normRight = Math.Clamp((bounds.Right + pad) / slideW, 0.0, 1.0);
                double normBottom = Math.Clamp((bounds.Bottom + pad) / slideH, 0.0, 1.0);

                double spanNorm = Math.Max(normRight - normLeft, normBottom - normTop);
                int desiredW = spanNorm > 0.02 ? (int)Math.Ceiling(960.0 / spanNorm) : 3072;
                int exportW = Math.Clamp(desiredW, 1536, 3072);
                int exportH = Math.Max(1, (int)Math.Round(exportW * (slideH / slideW)));

                var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_crop_{Guid.NewGuid():N}.png");
                try
                {
                    slide.Export(tempPath, "PNG", exportW, exportH);
                    var cropped = OfficeImageNormalizer.NormalizeCroppedRegionFromFile(
                        tempPath,
                        normLeft,
                        normTop,
                        normRight,
                        normBottom,
                        pinId,
                        label,
                        "PowerPointSlideCrop");
                    if (cropped is not null)
                    {
                        results.Add(cropped);
                        return results;
                    }
                }
                catch { }
                finally
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                }
            }
        }

        // Fallback 1: ShapeRange.Export (or single Shape.Export).
        var primarySourceKind = shapes.Count > 1
            ? "PowerPointShapeRange"
            : $"PowerPoint{ClassifyPowerPointShape((dynamic)shapes[0])}";
        var rangeImg = ExportShapeToPayload((dynamic)shapeRangeObj, pinId, label, primarySourceKind);
        if (rangeImg is null && shapes.Count == 1)
        {
            rangeImg = ExportShapeToPayload((dynamic)shapes[0], pinId, label, primarySourceKind);
        }

        if (rangeImg is not null)
        {
            results.Add(rangeImg);
            return results;
        }

        // Fallback 2: Export each shape individually if combined ShapeRange.Export failed.
        if (shapes.Count > 1)
        {
            var limit = Math.Min(6, shapes.Count);
            for (var i = 0; i < limit; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic shp = shapes[i];
                string sName = SafeString(() => shp.Name) ?? $"Shape {i + 1}";
                var sKind = ClassifyPowerPointShape(shp);
                var singleImg = ExportShapeToPayload(shp, $"{pinId}_{i + 1}", $"{sName} (Slide {slideIndex})", $"PowerPoint{sKind}");
                if (singleImg is not null)
                {
                    results.Add(singleImg);
                }
            }

            if (results.Count > 0)
            {
                return results;
            }
        }

        // Fallback 3: Full slide export.
        var slideImg = ExportSlideToPayload(pres, slide, pinId, $"Slide {slideIndex} ({label})");
        if (slideImg is not null)
        {
            results.Add(slideImg);
        }

        return results;
    }

    private static bool IsStyledNonPlaceholderShape(object shapeObj)
    {
        try
        {
            dynamic shape = shapeObj;
            int type = 0;
            try { type = (int)shape.Type; } catch { }
            if (type == 14 /* msoPlaceholder */)
            {
                return false;
            }

            try
            {
                if (Convert.ToInt32((object?)shape.Fill.Visible) != 0)
                {
                    return true;
                }
            }
            catch { }

            try
            {
                if (Convert.ToInt32((object?)shape.Line.Visible) != 0)
                {
                    return true;
                }
            }
            catch { }
        }
        catch { }

        return false;
    }
}
