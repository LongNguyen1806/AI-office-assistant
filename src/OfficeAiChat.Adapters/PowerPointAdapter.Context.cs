using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

public sealed partial class PowerPointAdapter
{
    public Task<string> GetDocumentContextAsync(string? activePinId = null)
    {
        return Task.FromResult(InvokeOnUi(() =>
        {
            try
            {
                if (TryGetWindow() is null)
                {
                    return string.Empty;
                }

                dynamic pres = Pres();
                string name = Convert.ToString((object?)pres.Name) ?? "Presentation";
                int totalSlides = (int)pres.Slides.Count;
                dynamic activeSlide = Win().View.Slide;
                int activeSlideIndex = (int)activeSlide.SlideIndex;
                bool isHidden = false;
                try { isHidden = (int)activeSlide.SlideShowTransition.Hidden != 0; } catch { }

                var sb = new StringBuilder();
                sb.AppendLine($"PowerPoint: {name} ({totalSlides} slide, đang mở Slide {activeSlideIndex}{(isHidden ? " [Slide đang ẩn]" : string.Empty)})");

                var remainingChars = 5500;
                AppendSlideShapesRecursive(sb, (object)activeSlide.Shapes, 0, ref remainingChars);
                AppendSlideExtras(sb, activeSlide, activeSlideIndex);
                AppendAllSlidesOutline(sb, pres, activeSlideIndex, totalSlides);
                AppendSlideVisualsContext(sb, activeSlide, activeSlideIndex, totalSlides);

                return sb.ToString().Trim();
            }
            catch
            {
                return string.Empty;
            }
        }));
    }

    private static void AppendSlideShapesRecursive(StringBuilder sb, object shapesObj, int depth, ref int remainingChars)
    {
        if (depth > 4 || remainingChars <= 0)
        {
            return;
        }

        try
        {
            dynamic shapes = shapesObj;
            foreach (dynamic shape in shapes)
            {
                ScriptKeepAlive.Pulse();
                if (remainingChars <= 0)
                {
                    break;
                }

                try
                {
                    string shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
                    int shapeType = 0;
                    try { shapeType = (int)shape.Type; } catch { }

                    if (shapeType == 6 /* msoGroup */)
                    {
                        try
                        {
                            AppendSlideShapesRecursive(sb, (object)shape.GroupItems, depth + 1, ref remainingChars);
                            continue;
                        }
                        catch { }
                    }

                    bool hasText = false;
                    try { hasText = (int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0; } catch { }
                    if (hasText)
                    {
                        string text = (Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', '\n').Trim();
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            var cap = Math.Min(1200, Math.Max(80, remainingChars));
                            var snippet = text.Length > cap ? text[..cap] + "…" : text;
                            var line = $"[{shapeName}]: {snippet}";
                            sb.AppendLine(line);
                            remainingChars -= line.Length;
                        }
                    }

                    bool hasTable = false;
                    try { hasTable = (int)shape.HasTable != 0; } catch { }
                    if (hasTable)
                    {
                        var tableText = FormatPowerPointTable((object)shape.Table, shapeName);
                        if (!string.IsNullOrWhiteSpace(tableText))
                        {
                            sb.AppendLine(tableText);
                            remainingChars -= tableText.Length;
                        }
                    }

                    bool hasSmartArt = false;
                    try { hasSmartArt = (int)shape.HasSmartArt != 0; } catch { }
                    if (hasSmartArt)
                    {
                        var smartText = FormatPowerPointSmartArt((object)shape.SmartArt, shapeName);
                        if (!string.IsNullOrWhiteSpace(smartText))
                        {
                            sb.AppendLine(smartText);
                            remainingChars -= smartText.Length;
                        }
                    }

                    bool hasChart = false;
                    try { hasChart = (int)shape.HasChart != 0; } catch { }
                    if (hasChart)
                    {
                        var chartText = FormatPowerPointChart((object)shape.Chart, shapeName);
                        if (!string.IsNullOrWhiteSpace(chartText))
                        {
                            sb.AppendLine(chartText);
                            remainingChars -= chartText.Length;
                        }
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private static string ExtractShapeStructuredText(object shapeObj)
    {
        var sb = new StringBuilder();
        try
        {
            dynamic shape = shapeObj;
            string shapeName = Convert.ToString((object?)shape.Name) ?? "Shape";
            int shapeType = 0;
            try { shapeType = (int)shape.Type; } catch { }

            if (shapeType == 6 /* msoGroup */)
            {
                var budget = 3000;
                AppendSlideShapesRecursive(sb, (object)shape.GroupItems, depth: 1, ref budget);
            }
            else
            {
                try
                {
                    if ((int)shape.HasTable != 0)
                    {
                        sb.AppendLine(FormatPowerPointTable((object)shape.Table, shapeName));
                    }
                }
                catch { }

                try
                {
                    if ((int)shape.HasSmartArt != 0)
                    {
                        sb.AppendLine(FormatPowerPointSmartArt((object)shape.SmartArt, shapeName));
                    }
                }
                catch { }

                try
                {
                    if ((int)shape.HasChart != 0)
                    {
                        sb.AppendLine(FormatPowerPointChart((object)shape.Chart, shapeName));
                    }
                }
                catch { }
            }
        }
        catch { }

        return sb.ToString().Trim();
    }

    private static string FormatPowerPointTable(object tableObj, string shapeName)
    {
        try
        {
            dynamic tbl = tableObj;
            int rows = (int)tbl.Rows.Count;
            int cols = (int)tbl.Columns.Count;
            if (rows <= 0 || cols <= 0) return string.Empty;

            var maxRows = Math.Min(12, rows);
            var maxCols = Math.Min(10, cols);
            var sb = new StringBuilder();
            sb.AppendLine($"[Bảng {shapeName} ({rows}x{cols})]:");
            for (var r = 1; r <= maxRows; r++)
            {
                ScriptKeepAlive.Pulse();
                var cells = new List<string>(maxCols);
                for (var c = 1; c <= maxCols; c++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var val = (Convert.ToString((object?)tbl.Cell(r, c).Shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', ' ').Replace('\n', ' ').Trim();
                        cells.Add(val);
                    }
                    catch
                    {
                        cells.Add(string.Empty);
                    }
                }

                sb.AppendLine($"  Hàng {r}: {string.Join(" | ", cells)}");
            }

            if (rows > maxRows || cols > maxCols)
            {
                sb.AppendLine($"  ... (hiển thị {maxRows}x{maxCols}/{rows}x{cols})");
            }

            return sb.ToString().TrimEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string FormatPowerPointSmartArt(object smartArtObj, string shapeName)
    {
        try
        {
            dynamic sa = smartArtObj;
            var sb = new StringBuilder();
            sb.AppendLine($"[SmartArt {shapeName}]:");
            var count = 0;
            foreach (dynamic node in sa.AllNodes)
            {
                ScriptKeepAlive.Pulse();
                if (count >= 40) break;
                try
                {
                    int level = 1;
                    try { level = Math.Clamp((int)node.Level, 1, 6); } catch { }
                    string text = (Convert.ToString((object?)node.TextFrame2.TextRange.Text) ?? string.Empty)
                        .Replace('\r', ' ').Replace('\n', ' ').Trim();
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        sb.AppendLine($"{new string(' ', (level - 1) * 2)}- {text}");
                        count++;
                    }
                }
                catch { }
            }

            return count > 0 ? sb.ToString().TrimEnd() : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string FormatPowerPointChart(object chartObj, string shapeName)
    {
        try
        {
            dynamic ch = chartObj;
            string title = string.Empty;
            try
            {
                if ((bool)ch.HasTitle)
                {
                    title = (Convert.ToString((object?)ch.ChartTitle.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                }
            }
            catch { }

            int chartType = 0;
            try { chartType = (int)ch.ChartType; } catch { }

            var sb = new StringBuilder();
            sb.AppendLine(string.IsNullOrWhiteSpace(title)
                ? $"[Biểu đồ {shapeName}] (ChartType={chartType})"
                : $"[Biểu đồ {shapeName}] Tiêu đề: \"{title}\" (ChartType={chartType})");

            // No Chart.SeriesCollection() / ChartData here (rule R5, DOC/large-document-performance-process.md): on a
            // chart linked to an external workbook that call kills Word, and PowerPoint shares the same chart engine.
            sb.AppendLine("  (Xem nội dung bằng office_inspect_visual; không đọc SeriesCollection/ChartData nếu biểu đồ liên kết file ngoài.)");
            return sb.ToString().TrimEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    private static void AppendSlideExtras(StringBuilder sb, dynamic activeSlide, int slideIndex)
    {
        // Speaker Notes
        try
        {
            var notesParts = new List<string>();
            foreach (dynamic nShape in activeSlide.NotesPage.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)nShape.HasTextFrame == 0 || (int)nShape.TextFrame.HasText == 0)
                    {
                        continue;
                    }

                    // Skip slide number placeholder (ppPlaceholderSlideNumber = 13).
                    try
                    {
                        if ((int)nShape.PlaceholderFormat.Type == 13)
                        {
                            continue;
                        }
                    }
                    catch { }

                    var noteText = (Convert.ToString((object?)nShape.TextFrame.TextRange.Text) ?? string.Empty)
                        .Replace('\r', '\n').Trim();
                    if (!string.IsNullOrWhiteSpace(noteText))
                    {
                        notesParts.Add(noteText);
                    }
                }
                catch { }
            }

            if (notesParts.Count > 0)
            {
                var combined = string.Join("\n", notesParts);
                if (combined.Length > 1500) combined = combined[..1500] + "…";
                sb.AppendLine($"[Ghi chú diễn giả (Speaker Notes) Slide {slideIndex}]: {combined}");
            }
        }
        catch { }

        // Comments
        try
        {
            int cCount = (int)activeSlide.Comments.Count;
            if (cCount > 0)
            {
                sb.AppendLine($"[Bình luận Slide {slideIndex}] ({cCount} bình luận):");
                var max = Math.Min(15, cCount);
                for (var i = 1; i <= max; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic cm = activeSlide.Comments[i];
                        var author = SafeString(() => cm.Author) ?? "Ẩn danh";
                        var cText = (Convert.ToString((object?)cm.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(cText))
                        {
                            if (cText.Length > 200) cText = cText[..200] + "…";
                            sb.AppendLine($"- {author}: {cText}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        // Hyperlinks
        try
        {
            int hCount = (int)activeSlide.Hyperlinks.Count;
            if (hCount > 0)
            {
                sb.AppendLine($"[Liên kết (Hyperlinks) Slide {slideIndex}]:");
                var max = Math.Min(15, hCount);
                for (var i = 1; i <= max; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hl = activeSlide.Hyperlinks[i];
                        var label = SafeString(() => hl.TextToDisplay) ?? "Link";
                        var addr = SafeString(() => hl.Address) ?? SafeString(() => hl.SubAddress) ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(addr))
                        {
                            sb.AppendLine($"- {label} -> {addr}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }
    }

    private static void AppendAllSlidesOutline(StringBuilder sb, dynamic pres, int activeSlideIndex, int totalSlides)
    {
        try
        {
            try
            {
                dynamic secProps = pres.SectionProperties;
                int secCount = (int)secProps.Count;
                if (secCount > 0)
                {
                    var secList = new List<string>();
                    for (var s = 1; s <= Math.Min(15, secCount); s++)
                    {
                        ScriptKeepAlive.Pulse();
                        try
                        {
                            string secName = Convert.ToString((object?)secProps.Name(s)) ?? $"Section {s}";
                            int firstSlide = (int)secProps.FirstSlide(s);
                            secList.Add($"{secName} (từ Slide {firstSlide})");
                        }
                        catch { }
                    }

                    if (secList.Count > 0)
                    {
                        sb.AppendLine($"[Các phần (Sections)]: {string.Join(", ", secList)}");
                    }
                }
            }
            catch { }

            if (totalSlides <= 1)
            {
                return;
            }

            sb.AppendLine($"[Mục lục toàn bộ {totalSlides} Slide]:");
            var maxSlides = Math.Min(40, totalSlides);
            for (var i = 1; i <= maxSlides; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic s = pres.Slides[i];
                    var title = TryGetSlideTitle((object)s);
                    var hidden = false;
                    try { hidden = (int)s.SlideShowTransition.Hidden != 0; } catch { }

                    int tables = 0, charts = 0, pics = 0, smarts = 0;
                    CountSlideElements((object)s.Shapes, depth: 0, ref tables, ref charts, ref pics, ref smarts);
                    var notesLen = SafeSlideNotesFlag((object)s);

                    var flags = new List<string>();
                    if (i == activeSlideIndex) flags.Add("ĐANG MỞ");
                    if (hidden) flags.Add("ẨN");
                    var flagText = flags.Count > 0 ? " [" + string.Join(", ", flags) + "]" : string.Empty;

                    var counts = new List<string>();
                    if (tables > 0) counts.Add($"{tables} bảng");
                    if (charts > 0) counts.Add($"{charts} biểu đồ");
                    if (pics > 0) counts.Add($"{pics} ảnh");
                    if (smarts > 0) counts.Add($"{smarts} SmartArt");
                    if (notesLen) counts.Add("có ghi chú");
                    var countText = counts.Count > 0 ? $" ({string.Join(", ", counts)})" : string.Empty;

                    var titleText = string.IsNullOrWhiteSpace(title) ? "(không tiêu đề)" : $"\"{title}\"";
                    sb.AppendLine($"- Slide {i}{flagText}: {titleText}{countText}");
                }
                catch { }
            }

            if (totalSlides > maxSlides)
            {
                sb.AppendLine($"... (hiển thị {maxSlides}/{totalSlides} slide; dùng office_query duyệt doc.Slides[i] để xem phần còn lại).");
            }
        }
        catch { }
    }

    private static string? TryGetSlideTitle(object slideObj)
    {
        try
        {
            dynamic slide = slideObj;
            try
            {
                if ((int)slide.Shapes.HasTitle != 0)
                {
                    var t = (Convert.ToString((object?)slide.Shapes.Title.TextFrame.TextRange.Text) ?? string.Empty)
                        .Replace('\r', ' ').Replace('\n', ' ').Trim();
                    if (!string.IsNullOrWhiteSpace(t))
                    {
                        return t.Length <= 80 ? t : t[..80] + "…";
                    }
                }
            }
            catch { }

            foreach (dynamic shape in slide.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0)
                    {
                        var t = (Convert.ToString((object?)shape.TextFrame.TextRange.Text) ?? string.Empty)
                            .Replace('\r', ' ').Replace('\n', ' ').Trim();
                        if (!string.IsNullOrWhiteSpace(t))
                        {
                            return t.Length <= 80 ? t : t[..80] + "…";
                        }
                    }
                }
                catch { }
            }
        }
        catch { }

        return null;
    }

    private static void CountSlideElements(object shapesObj, int depth, ref int tables, ref int charts, ref int pics, ref int smarts)
    {
        if (depth > 3) return;
        try
        {
            dynamic shapes = shapesObj;
            foreach (dynamic shape in shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    int t = 0;
                    try { t = (int)shape.Type; } catch { }
                    if (t == 6 /* msoGroup */)
                    {
                        CountSlideElements((object)shape.GroupItems, depth + 1, ref tables, ref charts, ref pics, ref smarts);
                        continue;
                    }

                    if (t == 13 || t == 11) pics++;
                    try { if ((int)shape.HasTable != 0) tables++; } catch { }
                    try { if ((int)shape.HasChart != 0) charts++; } catch { }
                    try { if ((int)shape.HasSmartArt != 0) smarts++; } catch { }
                }
                catch { }
            }
        }
        catch { }
    }

    private static bool SafeSlideNotesFlag(object slideObj)
    {
        try
        {
            dynamic slide = slideObj;
            foreach (dynamic nShape in slide.NotesPage.Shapes)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    if ((int)nShape.HasTextFrame == 0 || (int)nShape.TextFrame.HasText == 0) continue;
                    try { if ((int)nShape.PlaceholderFormat.Type == 13) continue; } catch { }
                    var text = Convert.ToString((object?)nShape.TextFrame.TextRange.Text);
                    if (!string.IsNullOrWhiteSpace(text)) return true;
                }
                catch { }
            }
        }
        catch { }

        return false;
    }
}
