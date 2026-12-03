using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

public sealed partial class PowerPointAdapter
{
    public Task<IReadOnlyList<VisualItemDescriptor>> ListVisualsAsync()
    {
        return Task.FromResult(InvokeOnUi<IReadOnlyList<VisualItemDescriptor>>(() =>
        {
            if (TryGetWindow() is null)
            {
                return [];
            }

            return ListSlideVisualsOnUi(Pres(), Win().View.Slide, maxItems: 35);
        }));
    }

    public Task<OfficeImagePayload?> ExtractVisualImageAsync(string visualId, CancellationToken cancellationToken = default)
    {
        return Task.FromResult(InvokeOnUi<OfficeImagePayload?>(() =>
        {
            if (TryGetWindow() is null || string.IsNullOrWhiteSpace(visualId))
            {
                return null;
            }

            return ExtractPptVisualOnUi(Pres(), Win().View.Slide, visualId.Trim());
        }));
    }

    private static void AppendSlideVisualsContext(StringBuilder sb, dynamic activeSlide, int activeSlideIndex, int totalSlides)
    {
        try
        {
            var visualItems = CollectSlideShapes(activeSlide, activeSlideIndex, maxItems: 12);
            sb.AppendLine($"[HÌNH ẢNH & ĐỐI TƯỢNG TRỰC QUAN — Slide {activeSlideIndex}/{totalSlides}]:");
            if (visualItems.Count > 0)
            {
                foreach (var item in visualItems)
                {
                    ScriptKeepAlive.Pulse();
                    var size = item.WidthPx > 0 && item.HeightPx > 0 ? $" | {item.WidthPx}x{item.HeightPx}px" : string.Empty;
                    var alt = string.IsNullOrWhiteSpace(item.AltText) ? string.Empty : $" | Mô tả: {item.AltText}";
                    sb.AppendLine($"- [{item.Id}] ({item.Kind}) {item.Label}{size}{alt}");
                }
            }
            else
            {
                sb.AppendLine($"- [slide:{activeSlideIndex}] (Slide) Toàn bộ Slide {activeSlideIndex}");
            }

            sb.AppendLine($"(Dùng office_inspect_visual với ID \"slide:<số>\" [1..{totalSlides}] để xem ảnh toàn slide hoặc \"slide:{activeSlideIndex}:shape:<tên>\" để xem từng đối tượng.)");
        }
        catch { }
    }

    private static IReadOnlyList<VisualItemDescriptor> ListSlideVisualsOnUi(dynamic pres, dynamic activeSlide, int maxItems)
    {
        var list = new List<VisualItemDescriptor>();
        try
        {
            int activeIdx = (int)activeSlide.SlideIndex;
            int totalSlides = (int)pres.Slides.Count;
            list.Add(new VisualItemDescriptor(
                $"slide:{activeIdx}",
                "Slide",
                $"Toàn bộ Slide {activeIdx}/{totalSlides}",
                $"Slide {activeIdx}",
                0,
                0,
                totalSlides > 1 ? $"Có thể xem slide khác bằng slide:1..{totalSlides}" : null));

            foreach (var item in CollectSlideShapes(activeSlide, activeIdx, Math.Max(1, maxItems - 1)))
            {
                ScriptKeepAlive.Pulse();
                list.Add(item);
            }
        }
        catch { }

        return list;
    }

    private static List<VisualItemDescriptor> CollectSlideShapes(dynamic slide, int slideIndex, int maxItems)
    {
        var items = new List<VisualItemDescriptor>();
        try
        {
            foreach (dynamic shape in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                if (items.Count >= maxItems)
                {
                    break;
                }

                var kind = ClassifyPowerPointShape(shape);
                var hasText = false;
                try { hasText = (int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0; } catch { }
                if (kind == "Shape" && hasText)
                {
                    continue;
                }

                var shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
                var wPx = PointsToPx(SafeDouble(() => shape.Width));
                var hPx = PointsToPx(SafeDouble(() => shape.Height));
                var alt = SafeString(() => shape.AlternativeText);
                items.Add(new VisualItemDescriptor(
                    $"slide:{slideIndex}:shape:{shapeName}",
                    kind,
                    shapeName,
                    $"Slide {slideIndex}",
                    wPx,
                    hPx,
                    alt));
            }
        }
        catch { }

        return items;
    }

    private static OfficeImagePayload? ExtractPptVisualOnUi(dynamic pres, dynamic activeSlide, string visualId)
    {
        try
        {
            if (visualId.StartsWith("slide:", StringComparison.OrdinalIgnoreCase))
            {
                var rest = visualId[6..];
                var shapeSep = rest.IndexOf(":shape:", StringComparison.OrdinalIgnoreCase);
                if (shapeSep > 0)
                {
                    if (!int.TryParse(rest[..shapeSep].Trim(), out var slideNum) || slideNum < 1 || slideNum > (int)pres.Slides.Count)
                    {
                        return null;
                    }

                    var shapeKey = rest[(shapeSep + 7)..].Trim();
                    if (string.IsNullOrEmpty(shapeKey)) return null;

                    dynamic slide = pres.Slides[slideNum];
                    var shape = FindShape(slide, shapeKey);
                    if (shape is null) return null;

                    var kind = ClassifyPowerPointShape(shape);
                    var shapeName = Convert.ToString((object?)shape.Name) ?? shapeKey;
                    return ExportShapeToPayload(shape, visualId, $"{shapeName} (Slide {slideNum})", $"PowerPoint{kind}");
                }

                if (int.TryParse(rest.Trim(), out var sIdx) && sIdx >= 1 && sIdx <= (int)pres.Slides.Count)
                {
                    dynamic slide = pres.Slides[sIdx];
                    return ExportSlideToPayload(pres, slide, visualId, $"Slide {sIdx}");
                }

                return null;
            }

            if (visualId.StartsWith("shape:", StringComparison.OrdinalIgnoreCase))
            {
                var shapeKey = visualId[6..].Trim();
                if (string.IsNullOrEmpty(shapeKey)) return null;

                var shape = FindShape(activeSlide, shapeKey);
                if (shape is null) return null;

                int slideIndex = (int)activeSlide.SlideIndex;
                var kind = ClassifyPowerPointShape(shape);
                var shapeName = Convert.ToString((object?)shape.Name) ?? shapeKey;
                return ExportShapeToPayload(shape, visualId, $"{shapeName} (Slide {slideIndex})", $"PowerPoint{kind}");
            }
        }
        catch
        {
            return null;
        }

        return null;
    }

    private static dynamic? FindShape(dynamic slide, string nameOrIndex)
    {
        try
        {
            return slide.Shapes[nameOrIndex];
        }
        catch { }

        try
        {
            if (int.TryParse(nameOrIndex, out var idx) && idx >= 1 && idx <= (int)slide.Shapes.Count)
            {
                return slide.Shapes[idx];
            }

            foreach (dynamic candidate in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                var n = Convert.ToString((object?)candidate.Name);
                if (string.Equals(n, nameOrIndex, StringComparison.OrdinalIgnoreCase))
                {
                    return candidate;
                }
            }
        }
        catch { }

        return null;
    }

    private static OfficeImagePayload? ExportShapeToPayload(dynamic shape, string id, string label, string sourceKind)
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_shape_{Guid.NewGuid():N}.png");
        try
        {
            // ppShapeFormatPNG = 2, ppRelativeToSlide = 1
            shape.Export(tempPath, 2, 0, 0, 1);
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, sourceKind);
        }
        catch
        {
            return null;
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    private static OfficeImagePayload? ExportSlideToPayload(dynamic pres, dynamic slide, string id, string label)
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_ppt_slide_{Guid.NewGuid():N}.png");
        try
        {
            double slideW = 0;
            double slideH = 0;
            try
            {
                slideW = Convert.ToDouble((object?)pres.PageSetup.SlideWidth);
                slideH = Convert.ToDouble((object?)pres.PageSetup.SlideHeight);
            }
            catch { }

            int exportW = 1536;
            int exportH = slideW > 0 && slideH > 0 ? Math.Max(1, (int)Math.Round(exportW * (slideH / slideW))) : 864;
            slide.Export(tempPath, "PNG", exportW, exportH);
            return OfficeImageNormalizer.NormalizeFromFile(tempPath, id, label, "PowerPointSlideExport");
        }
        catch
        {
            return null;
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    private static string ClassifyPowerPointShape(dynamic shape)
    {
        try { if ((int)shape.HasChart != 0) return "Chart"; } catch { }
        try { if ((int)shape.HasSmartArt != 0) return "SmartArt"; } catch { }
        try { if ((int)shape.HasTable != 0) return "Table"; } catch { }
        try
        {
            int type = (int)shape.Type;
            return type switch
            {
                13 or 11 => "Picture",
                6 => "Group",
                7 or 10 => "OLE",
                _ => "Shape"
            };
        }
        catch
        {
            return "Shape";
        }
    }
}
