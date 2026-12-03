using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// High-level PowerPoint COM scripting helpers exposed as <c>ppt</c> inside AI-generated Office scripts.
/// Provides slide/layout diagnostics (with overlap and out-of-bounds checks), slide &amp; background creation,
/// styled TextBoxes/Shapes/Tables, mathematical alignment and distribution, deck font restyling, and Speaker Notes.
/// </summary>
public sealed partial class PowerPointScriptToolkit
{
    private readonly dynamic _pptApp;
    private readonly object? _presentation;
    private readonly object? _activeWindow;
    private readonly bool _isReadOnly;

    public PowerPointScriptToolkit(
        dynamic pptApp,
        object? presentation = null,
        object? activeWindow = null,
        bool isReadOnly = false)
    {
        _pptApp = pptApp ?? throw new ArgumentNullException(nameof(pptApp));
        _presentation = presentation;
        _activeWindow = activeWindow;
        _isReadOnly = isReadOnly;
    }

    private dynamic Presentation => _presentation ?? _pptApp.ActivePresentation;

    private dynamic ActiveSlide => _activeWindow is not null
        ? ((dynamic)_activeWindow).View.Slide
        : _pptApp.ActiveWindow.View.Slide;

    public int HexColor(string hex) => ParseHexToOleBgr(hex);

    public string InspectSlideLayout(dynamic? slide = null)
    {
        dynamic s = slide ?? ActiveSlide;
        dynamic pres = Presentation;

        double slideW = SafeDouble(() => pres.PageSetup.SlideWidth);
        double slideH = SafeDouble(() => pres.PageSetup.SlideHeight);
        int slideIdx = SafeInt(() => s.SlideIndex, 1);

        var sb = new StringBuilder();
        sb.AppendLine(string.Format(
            CultureInfo.InvariantCulture,
            "Slide {0} (kích thước {1:0.#}x{2:0.#} pt):",
            slideIdx,
            slideW,
            slideH));

        var boxes = new List<(string Name, double L, double T, double R, double B, bool HasText)>();
        var warnings = new List<string>();

        try
        {
            dynamic shapes = s.Shapes;
            int count = Convert.ToInt32((object?)shapes.Count);
            int limit = Math.Min(count, 60);
            for (var i = 1; i <= limit; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic shp = GetComItem((object)shapes, i);
                    string name = SafeString(() => shp.Name) ?? $"Shape_{i}";
                    int type = SafeInt(() => shp.Type, 0);
                    double l = SafeDouble(() => shp.Left);
                    double t = SafeDouble(() => shp.Top);
                    double w = SafeDouble(() => shp.Width);
                    double h = SafeDouble(() => shp.Height);
                    double r = l + w;
                    double b = t + h;

                    string? text = ReadShapeText(shp);
                    bool hasText = !string.IsNullOrWhiteSpace(text);
                    string fillInfo = ReadFillHexInfo(shp);

                    var snippet = hasText
                        ? $" | text=\"{(text!.Length > 45 ? text[..45] + "…" : text.Replace('\n', ' '))}\""
                        : string.Empty;
                    sb.AppendLine(string.Format(
                        CultureInfo.InvariantCulture,
                        "- {0} (type={1}): ({2:0.#}, {3:0.#}) {4:0.#}x{5:0.#}pt{6}{7}",
                        name,
                        type,
                        l,
                        t,
                        w,
                        h,
                        fillInfo,
                        snippet));

                    if (slideW > 0 && slideH > 0 &&
                        (l < -2 || t < -2 || r > slideW + 2 || b > slideH + 2))
                    {
                        warnings.Add($"OUT_OF_BOUNDS: '{name}' ({l:0.#},{t:0.#}..{r:0.#},{b:0.#}) vượt khỏi kích thước slide ({slideW:0.#}x{slideH:0.#} pt).");
                    }

                    // The text can spill out of its box (AutoSize off, or a fixed-size placeholder): measure it.
                    if (hasText)
                    {
                        CheckTextOverflow(shp, name, l, t, r, b, slideW, slideH, warnings);
                    }

                    boxes.Add((name, l, t, r, b, hasText));
                }
                catch { }
            }

            if (count > limit)
            {
                sb.AppendLine($"... (+{count - limit} shape khác)");
            }
        }
        catch { }

        for (var i = 0; i < boxes.Count; i++)
        {
            ScriptKeepAlive.Pulse();
            if (!boxes[i].HasText) continue;
            for (var j = i + 1; j < boxes.Count; j++)
            {
                ScriptKeepAlive.Pulse();
                if (!boxes[j].HasText) continue;
                double ix = Math.Min(boxes[i].R, boxes[j].R) - Math.Max(boxes[i].L, boxes[j].L);
                double iy = Math.Min(boxes[i].B, boxes[j].B) - Math.Max(boxes[i].T, boxes[j].T);
                if (ix > 6 && iy > 6)
                {
                    warnings.Add($"OVERLAP: '{boxes[i].Name}' và '{boxes[j].Name}' đè lên nhau ({ix:0.#}x{iy:0.#} pt).");
                }
            }
        }

        if (warnings.Count > 0)
        {
            sb.AppendLine("Cảnh báo bố cục:");
            foreach (var w in warnings)
            {
                ScriptKeepAlive.Pulse();
                sb.AppendLine($"! {w}");
            }
        }

        return sb.ToString().TrimEnd();
    }

    /// <summary>
    /// Compares the laid-out text (TextRange.BoundTop/BoundHeight, BoundLeft/BoundWidth) with the shape box and the
    /// slide: TEXT_OVERFLOW when text runs past the box, TEXT_OFF_SLIDE when it runs past the slide edge.
    /// </summary>
    private static void CheckTextOverflow(dynamic shp, string name, double l, double t, double r, double b, double slideW, double slideH, List<string> warnings)
    {
        try
        {
            dynamic tr = shp.TextFrame.TextRange;
            double boundTop = SafeDouble(() => tr.BoundTop);
            double boundHeight = SafeDouble(() => tr.BoundHeight);
            double boundLeft = SafeDouble(() => tr.BoundLeft);
            double boundWidth = SafeDouble(() => tr.BoundWidth);
            if (boundHeight <= 0)
            {
                return;
            }

            double textBottom = boundTop + boundHeight;
            double textRight = boundLeft + boundWidth;
            const double tolerance = 4;
            if (textBottom > b + tolerance || textRight > r + tolerance)
            {
                var parts = new List<string>();
                if (textBottom > b + tolerance) parts.Add($"dọc {textBottom - b:0.#} pt");
                if (textRight > r + tolerance) parts.Add($"ngang {textRight - r:0.#} pt");
                warnings.Add($"TEXT_OVERFLOW: chữ trong '{name}' tràn khỏi khung ({string.Join(", ", parts)}; khung {r - l:0.#}x{b - t:0.#} pt, chữ cần {boundWidth:0.#}x{boundHeight:0.#} pt) → giảm cỡ chữ, rút gọn nội dung hoặc nới khung.");
            }

            if (slideH > 0 && slideW > 0 && (textBottom > slideH + tolerance || textRight > slideW + tolerance))
            {
                warnings.Add($"TEXT_OFF_SLIDE: chữ trong '{name}' chạy ra ngoài mép slide (đáy chữ {textBottom:0.#} pt / slide cao {slideH:0.#} pt).");
            }
        }
        catch
        {
            // Shapes without measurable text (some charts/OLE) are skipped.
        }
    }

    public string InspectDeckOutline(dynamic? pres = null)
    {
        dynamic p = pres ?? Presentation;
        int total = 0;
        try { total = Convert.ToInt32((object?)p.Slides.Count); } catch { }
        if (total == 0)
        {
            return "Bài trình chiếu chưa có slide nào.";
        }

        var sb = new StringBuilder();
        sb.AppendLine($"Tổng số slide: {total}");
        int limit = Math.Min(total, 60);

        for (var i = 1; i <= limit; i++)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic s = GetComItem((object)p.Slides, i);
                int idx = SafeInt(() => s.SlideIndex, i);
                bool hidden = SafeInt(() => s.SlideShowTransition.Hidden, 0) != 0;
                int shapeCount = SafeInt(() => s.Shapes.Count, 0);

                string? title = null;
                try
                {
                    if (SafeInt(() => s.Shapes.HasTitle, 0) != 0)
                    {
                        title = SafeString(() => s.Shapes.Title.TextFrame.TextRange.Text);
                    }
                }
                catch { }

                if (string.IsNullOrWhiteSpace(title))
                {
                    title = FindFirstTextOnSlide(s);
                }

                bool hasNotes = CheckSlideHasNotes(s);
                var hiddenTag = hidden ? " [ẨN]" : string.Empty;
                var notesTag = hasNotes ? " [Notes]" : string.Empty;
                var titleText = string.IsNullOrWhiteSpace(title) ? "(không tiêu đề)" : title.Replace('\r', ' ').Replace('\n', ' ');
                sb.AppendLine($"- Slide {idx}{hiddenTag}: \"{titleText}\" ({shapeCount} shapes){notesTag}");
            }
            catch { }
        }

        if (total > limit)
        {
            sb.AppendLine($"... (+{total - limit} slide khác)");
        }

        return sb.ToString().TrimEnd();
    }

    private static List<object> ResolveShapes(object slideObj, string[] shapeNames)
    {
        var list = new List<object>(shapeNames.Length);
        foreach (var rawName in shapeNames)
        {
            ScriptKeepAlive.Pulse();
            if (string.IsNullOrWhiteSpace(rawName)) continue;
            var found = (object?)FindShapeByName(slideObj, rawName.Trim())
                ?? throw new ArgumentException($"Không tìm thấy shape '{rawName}' trên slide.", nameof(shapeNames));
            list.Add(found);
        }

        return list;
    }

    private static dynamic? FindShapeByName(object slideObj, string name)
    {
        dynamic slide = slideObj;
        try { return slide.Shapes[name]; } catch { }

        try
        {
            dynamic shapes = slide.Shapes;
            int count = Convert.ToInt32((object?)shapes.Count);
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic cand = GetComItem((object)shapes, i);
                if (string.Equals(SafeString(() => cand.Name), name, StringComparison.OrdinalIgnoreCase))
                {
                    return cand;
                }
            }
        }
        catch { }

        return null;
    }

    private static string? ReadShapeText(dynamic shp)
    {
        try
        {
            if (SafeInt(() => shp.HasTextFrame, 0) != 0 && SafeInt(() => shp.TextFrame.HasText, 0) != 0)
            {
                return SafeString(() => shp.TextFrame.TextRange.Text);
            }
        }
        catch { }

        return null;
    }

    private static string ReadFillHexInfo(dynamic shp)
    {
        try
        {
            if (SafeInt(() => shp.Fill.Visible, 0) != 0)
            {
                int ole = SafeInt(() => shp.Fill.ForeColor.RGB, -1);
                if (ole >= 0)
                {
                    int r = ole & 0xFF;
                    int g = (ole >> 8) & 0xFF;
                    int b = (ole >> 16) & 0xFF;
                    return $" | fill=#{r:X2}{g:X2}{b:X2}";
                }
            }
        }
        catch { }

        return string.Empty;
    }

    private static string? FindFirstTextOnSlide(dynamic slide)
    {
        try
        {
            int count = Convert.ToInt32((object?)slide.Shapes.Count);
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                var t = ReadShapeText(GetComItem((object)slide.Shapes, i));
                if (!string.IsNullOrWhiteSpace(t))
                {
                    return t.Length > 60 ? t[..60] + "…" : t;
                }
            }
        }
        catch { }

        return null;
    }

    private static bool CheckSlideHasNotes(dynamic slide)
    {
        try
        {
            dynamic notesShapes = slide.NotesPage.Shapes;
            int count = Convert.ToInt32((object?)notesShapes.Count);
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                dynamic shp = GetComItem((object)notesShapes, i);
                int phType = SafeInt(() => shp.PlaceholderFormat.Type, 0);
                if (phType == 13) continue;
                var txt = ReadShapeText(shp);
                if (!string.IsNullOrWhiteSpace(txt))
                {
                    return true;
                }
            }
        }
        catch { }

        return false;
    }

    private void EnsureWritable(string operation)
    {
        if (_isReadOnly)
        {
            throw new InvalidOperationException(
                $"Không được phép gọi '{operation}' trong chế độ chỉ đọc (office_query). Dùng office_run_script khi cần chỉnh sửa.");
        }
    }

    private static dynamic GetComItemOrSelf(object candidate, int oneBasedIndex)
    {
        dynamic col = candidate;
        try { return col.Item(oneBasedIndex); }
        catch
        {
            try { return col[oneBasedIndex]; }
            catch { return col; }
        }
    }
}
