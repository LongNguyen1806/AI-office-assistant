using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// High-level PowerPoint COM scripting helpers exposed as <c>ppt</c> inside AI-generated Office scripts.
/// Provides slide/layout diagnostics (with overlap and out-of-bounds checks), slide &amp; background creation,
/// styled TextBoxes/Shapes/Tables, mathematical alignment and distribution, deck font restyling, and Speaker Notes.
/// </summary>
public sealed class PowerPointScriptToolkit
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

    public dynamic AddSlide(int? insertAt = null, int layout = 12, string? title = null)
    {
        EnsureWritable(nameof(AddSlide));

        dynamic p = Presentation;
        int count = Convert.ToInt32((object?)p.Slides.Count);
        int index = Math.Clamp(insertAt ?? (count + 1), 1, count + 1);

        // A blank slide (12) has no title placeholder: with a title, use "Title Only" (11) so the title is a real
        // placeholder (outline, accessibility, theme styling) instead of being dropped.
        bool wantsTitle = !string.IsNullOrEmpty(title);
        dynamic slide = p.Slides.Add(index, wantsTitle && layout == 12 ? 11 : layout);

        if (wantsTitle)
        {
            if (SafeInt(() => slide.Shapes.HasTitle, 0) != 0)
            {
                slide.Shapes.Title.TextFrame.TextRange.Text = title;
            }
            else
            {
                // The chosen layout has no title placeholder: put the title in a text box at the top, never drop it.
                double slideW = SafeDouble(() => p.PageSetup.SlideWidth);
                dynamic box = slide.Shapes.AddTextbox(1, 36f, 20f, (float)Math.Max(200, slideW - 72), 60f);
                box.Name = "Title";
                dynamic tr = box.TextFrame.TextRange;
                tr.Text = title;
                tr.Font.Size = 32f;
                tr.Font.Bold = -1;
            }
        }

        return slide;
    }

    public dynamic DuplicateSlide(int slideIndex)
    {
        EnsureWritable(nameof(DuplicateSlide));
        dynamic p = Presentation;
        int count = Convert.ToInt32((object?)p.Slides.Count);
        if (slideIndex < 1 || slideIndex > count)
        {
            throw new ArgumentOutOfRangeException(nameof(slideIndex), $"Chỉ số slide phải từ 1 đến {count}.");
        }

        dynamic source = GetComItem((object)p.Slides, slideIndex);
        object dupResult = source.Duplicate();
        return GetComItemOrSelf(dupResult, 1);
    }

    public void SetSlideBackground(dynamic slide, string colorHex)
    {
        EnsureWritable(nameof(SetSlideBackground));
        if (slide is null) throw new ArgumentNullException(nameof(slide));

        int bgr = ParseHexToOleBgr(colorHex);
        slide.FollowMasterBackground = 0; // msoFalse
        dynamic fill = slide.Background.Fill;
        fill.Visible = -1; // msoTrue
        fill.Solid();
        fill.ForeColor.RGB = bgr;
    }

    public dynamic AddTextBox(
        dynamic slide,
        double left,
        double top,
        double width,
        double height,
        string text,
        string? fontName = null,
        float? fontSize = null,
        bool bold = false,
        string? colorHex = null,
        int alignment = 1,
        bool wordWrap = true)
    {
        EnsureWritable(nameof(AddTextBox));
        if (slide is null) throw new ArgumentNullException(nameof(slide));
        var content = text ?? string.Empty;

        // msoTextOrientationHorizontal = 1
        dynamic shape = slide.Shapes.AddTextbox(1, (float)left, (float)top, (float)width, (float)height);
        dynamic tf = shape.TextFrame;
        try { tf.WordWrap = wordWrap ? -1 : 0; } catch { }
        dynamic tr = tf.TextRange;
        tr.Text = content;

        dynamic font = tr.Font;
        if (!string.IsNullOrWhiteSpace(fontName)) font.Name = fontName.Trim();
        if (fontSize.HasValue && fontSize.Value > 0) font.Size = fontSize.Value;
        font.Bold = bold ? -1 : 0;
        if (!string.IsNullOrWhiteSpace(colorHex)) font.Color.RGB = ParseHexToOleBgr(colorHex);

        // PowerPoint PpParagraphAlignment: 1=Left, 2=Center, 3=Right, 4=Justify.
        try { tr.ParagraphFormat.Alignment = Math.Clamp(alignment, 1, 4); } catch { }
        return shape;
    }

    public dynamic AddStyledShape(
        dynamic slide,
        int autoShapeType,
        double left,
        double top,
        double width,
        double height,
        string? fillHex = null,
        string? lineHex = null,
        float? lineWeightPt = null,
        string? text = null,
        string? fontName = null,
        float? fontSize = null,
        bool bold = false,
        string? textColorHex = null)
    {
        EnsureWritable(nameof(AddStyledShape));
        if (slide is null) throw new ArgumentNullException(nameof(slide));

        dynamic shape = slide.Shapes.AddShape(autoShapeType, (float)left, (float)top, (float)width, (float)height);

        if (!string.IsNullOrWhiteSpace(fillHex))
        {
            if (IsNoneColor(fillHex))
            {
                shape.Fill.Visible = 0;
            }
            else
            {
                shape.Fill.Visible = -1;
                shape.Fill.Solid();
                shape.Fill.ForeColor.RGB = ParseHexToOleBgr(fillHex);
            }
        }

        if (!string.IsNullOrWhiteSpace(lineHex))
        {
            if (IsNoneColor(lineHex))
            {
                shape.Line.Visible = 0;
            }
            else
            {
                shape.Line.Visible = -1;
                shape.Line.ForeColor.RGB = ParseHexToOleBgr(lineHex);
                if (lineWeightPt.HasValue && lineWeightPt.Value > 0)
                {
                    shape.Line.Weight = lineWeightPt.Value;
                }
            }
        }
        else if (lineWeightPt.HasValue && lineWeightPt.Value > 0)
        {
            shape.Line.Visible = -1;
            shape.Line.Weight = lineWeightPt.Value;
        }

        if (text is not null)
        {
            dynamic tr = shape.TextFrame.TextRange;
            tr.Text = text;
            dynamic font = tr.Font;
            if (!string.IsNullOrWhiteSpace(fontName)) font.Name = fontName.Trim();
            if (fontSize.HasValue && fontSize.Value > 0) font.Size = fontSize.Value;
            font.Bold = bold ? -1 : 0;
            if (!string.IsNullOrWhiteSpace(textColorHex)) font.Color.RGB = ParseHexToOleBgr(textColorHex);
            try { tr.ParagraphFormat.Alignment = 2; } catch { } // ppAlignCenter = 2
        }

        return shape;
    }

    public dynamic AddStyledTable(
        dynamic slide,
        double left,
        double top,
        double width,
        double height,
        string[] headers,
        string[][] rows,
        string? headerBgHex = "#1F4E79",
        string? headerTextHex = "#FFFFFF",
        string? bodyBgHex = "#FFFFFF",
        string? stripeBgHex = "#F4F7FA",
        string? fontName = null,
        float fontSize = 12f)
    {
        EnsureWritable(nameof(AddStyledTable));
        if (slide is null) throw new ArgumentNullException(nameof(slide));
        if (headers is null || headers.Length == 0 || headers.Length > 20)
        {
            throw new ArgumentException("Số cột tiêu đề bảng PowerPoint phải từ 1 đến 20.", nameof(headers));
        }

        var rowData = rows ?? [];
        if (rowData.Length > 74)
        {
            // PowerPoint tables hold at most 75 rows (header included); a slide shows far fewer legibly anyway.
            throw new ArgumentOutOfRangeException(nameof(rows),
                $"Bảng PowerPoint tối đa 74 dòng dữ liệu (+1 dòng tiêu đề); đang có {rowData.Length}. Hãy chia sang nhiều slide (khoảng 8–12 dòng mỗi slide để còn đọc được) hoặc tóm tắt số liệu.");
        }

        int cols = headers.Length;
        int totalRows = 1 + rowData.Length;
        dynamic tblShape = slide.Shapes.AddTable(totalRows, cols, (float)left, (float)top, (float)width, (float)height);
        dynamic tbl = tblShape.Table;

        int? hdrBg = TryParseColorOrNull(headerBgHex);
        int? hdrFg = TryParseColorOrNull(headerTextHex);
        int? bodyBg = TryParseColorOrNull(bodyBgHex);
        int? stripeBg = TryParseColorOrNull(stripeBgHex);

        // Hidden while it is filled: a visible table is re-laid out and redrawn after every cell change
        // (75×6 took ~2 min; hidden each change costs a fraction of that). Shown again whatever happens.
        bool hidden = false;
        try { tblShape.Visible = 0; hidden = true; } catch { }
        try
        {
            var name = string.IsNullOrWhiteSpace(fontName) ? null : fontName.Trim();
            // A new table's cells already have a solid fill (from the table style): then only its colour changes.
            bool solid = SafeInt(() => tbl.Cell(1, 1).Shape.Fill.Type, 0) == 1 && (totalRows < 2 || SafeInt(() => tbl.Cell(2, 1).Shape.Fill.Type, 0) == 1);
            for (var c = 0; c < cols; c++)
            {
                ScriptKeepAlive.Pulse();
                StyleTableCell(tbl.Cell(1, c + 1), headers[c] ?? string.Empty, hdrBg, hdrFg, name, fontSize, bold: true, alreadySolid: solid);
            }

            for (var r = 0; r < rowData.Length; r++)
            {
                ScriptKeepAlive.Pulse();
                var sourceRow = rowData[r] ?? [];
                int? cellBg = (r % 2 == 1 && stripeBg.HasValue) ? stripeBg : bodyBg;
                for (var c = 0; c < cols; c++)
                {
                    ScriptKeepAlive.Pulse();
                    string val = c < sourceRow.Length ? (sourceRow[c] ?? string.Empty) : string.Empty;
                    StyleTableCell(tbl.Cell(r + 2, c + 1), val, cellBg, null, name, fontSize, bold: false, alreadySolid: solid);
                }
            }
        }
        finally
        {
            if (hidden)
            {
                try { tblShape.Visible = -1; } catch { }
            }
        }

        return tblShape;
    }

    public void AlignShapes(dynamic slide, string[] shapeNames, string mode)
    {
        EnsureWritable(nameof(AlignShapes));
        if (slide is null) throw new ArgumentNullException(nameof(slide));
        if (shapeNames is null || shapeNames.Length == 0)
        {
            throw new ArgumentException("Cần ít nhất 1 tên shape để căn chỉnh.", nameof(shapeNames));
        }

        var targets = ResolveShapes((object)slide, shapeNames);
        var normMode = (mode ?? string.Empty).Trim().ToLowerInvariant();
        if (normMode != "center_on_slide" && targets.Count < 2)
        {
            throw new ArgumentException($"Chế độ '{mode}' cần ít nhất 2 shape.", nameof(shapeNames));
        }

        switch (normMode)
        {
            case "left":
            {
                double anchor = targets.Min(s => SafeDouble(() => ((dynamic)s).Left));
                foreach (var item in targets) ((dynamic)item).Left = (float)anchor;
                break;
            }
            case "center":
            {
                double avgCenter = targets.Average(s => SafeDouble(() => ((dynamic)s).Left) + SafeDouble(() => ((dynamic)s).Width) / 2.0);
                foreach (var item in targets)
                {
                    ScriptKeepAlive.Pulse();
                    double w = SafeDouble(() => ((dynamic)item).Width);
                    ((dynamic)item).Left = (float)(avgCenter - w / 2.0);
                }
                break;
            }
            case "right":
            {
                double anchor = targets.Max(s => SafeDouble(() => ((dynamic)s).Left) + SafeDouble(() => ((dynamic)s).Width));
                foreach (var item in targets)
                {
                    ScriptKeepAlive.Pulse();
                    double w = SafeDouble(() => ((dynamic)item).Width);
                    ((dynamic)item).Left = (float)(anchor - w);
                }
                break;
            }
            case "top":
            {
                double anchor = targets.Min(s => SafeDouble(() => ((dynamic)s).Top));
                foreach (var item in targets) ((dynamic)item).Top = (float)anchor;
                break;
            }
            case "middle":
            {
                double avgMid = targets.Average(s => SafeDouble(() => ((dynamic)s).Top) + SafeDouble(() => ((dynamic)s).Height) / 2.0);
                foreach (var item in targets)
                {
                    ScriptKeepAlive.Pulse();
                    double h = SafeDouble(() => ((dynamic)item).Height);
                    ((dynamic)item).Top = (float)(avgMid - h / 2.0);
                }
                break;
            }
            case "bottom":
            {
                double anchor = targets.Max(s => SafeDouble(() => ((dynamic)s).Top) + SafeDouble(() => ((dynamic)s).Height));
                foreach (var item in targets)
                {
                    ScriptKeepAlive.Pulse();
                    double h = SafeDouble(() => ((dynamic)item).Height);
                    ((dynamic)item).Top = (float)(anchor - h);
                }
                break;
            }
            case "same_width":
            {
                double refW = SafeDouble(() => ((dynamic)targets[0]).Width);
                foreach (var item in targets) ((dynamic)item).Width = (float)refW;
                break;
            }
            case "same_height":
            {
                double refH = SafeDouble(() => ((dynamic)targets[0]).Height);
                foreach (var item in targets) ((dynamic)item).Height = (float)refH;
                break;
            }
            case "center_on_slide":
            {
                double slideW = SafeDouble(() => Presentation.PageSetup.SlideWidth);
                double slideH = SafeDouble(() => Presentation.PageSetup.SlideHeight);
                if (slideW <= 0 || slideH <= 0)
                {
                    throw new InvalidOperationException("Không đọc được kích thước slide từ PageSetup.");
                }

                double minX = targets.Min(s => SafeDouble(() => ((dynamic)s).Left));
                double minY = targets.Min(s => SafeDouble(() => ((dynamic)s).Top));
                double maxX = targets.Max(s => SafeDouble(() => ((dynamic)s).Left) + SafeDouble(() => ((dynamic)s).Width));
                double maxY = targets.Max(s => SafeDouble(() => ((dynamic)s).Top) + SafeDouble(() => ((dynamic)s).Height));
                double dx = (slideW / 2.0) - ((minX + maxX) / 2.0);
                double dy = (slideH / 2.0) - ((minY + maxY) / 2.0);

                foreach (var item in targets)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic shp = item;
                    shp.Left = (float)(SafeDouble(() => ((dynamic)item).Left) + dx);
                    shp.Top = (float)(SafeDouble(() => ((dynamic)item).Top) + dy);
                }
                break;
            }
            default:
                throw new ArgumentException(
                    $"Mode '{mode}' không hợp lệ. Dùng: left, center, right, top, middle, bottom, same_width, same_height, center_on_slide.",
                    nameof(mode));
        }
    }

    public void DistributeShapes(dynamic slide, string[] shapeNames, bool horizontal = true, double? gapPt = null)
    {
        EnsureWritable(nameof(DistributeShapes));
        if (slide is null) throw new ArgumentNullException(nameof(slide));
        if (shapeNames is null || shapeNames.Length < 2)
        {
            throw new ArgumentException("Cần ít nhất 2 shape để phân bố khoảng cách.", nameof(shapeNames));
        }

        var targets = ResolveShapes((object)slide, shapeNames)
            .OrderBy(s => horizontal ? SafeDouble(() => ((dynamic)s).Left) : SafeDouble(() => ((dynamic)s).Top))
            .ToList();

        if (gapPt.HasValue)
        {
            double cursor = horizontal
                ? SafeDouble(() => ((dynamic)targets[0]).Left)
                : SafeDouble(() => ((dynamic)targets[0]).Top);
            for (var i = 0; i < targets.Count; i++)
            {
                ScriptKeepAlive.Pulse();
                object item = targets[i];
                dynamic shp = item;
                if (horizontal)
                {
                    if (i > 0) shp.Left = (float)cursor;
                    cursor += SafeDouble(() => ((dynamic)item).Width) + gapPt.Value;
                }
                else
                {
                    if (i > 0) shp.Top = (float)cursor;
                    cursor += SafeDouble(() => ((dynamic)item).Height) + gapPt.Value;
                }
            }

            return;
        }

        if (targets.Count < 3)
        {
            return;
        }

        if (horizontal)
        {
            double firstLeft = SafeDouble(() => ((dynamic)targets[0]).Left);
            double lastRight = SafeDouble(() => ((dynamic)targets[^1]).Left) + SafeDouble(() => ((dynamic)targets[^1]).Width);
            double totalWidths = targets.Sum(s => SafeDouble(() => ((dynamic)s).Width));
            double stepGap = (lastRight - firstLeft - totalWidths) / (targets.Count - 1);
            double cursor = firstLeft + SafeDouble(() => ((dynamic)targets[0]).Width) + stepGap;

            for (var i = 1; i < targets.Count - 1; i++)
            {
                ScriptKeepAlive.Pulse();
                object item = targets[i];
                ((dynamic)item).Left = (float)cursor;
                cursor += SafeDouble(() => ((dynamic)item).Width) + stepGap;
            }
        }
        else
        {
            double firstTop = SafeDouble(() => ((dynamic)targets[0]).Top);
            double lastBottom = SafeDouble(() => ((dynamic)targets[^1]).Top) + SafeDouble(() => ((dynamic)targets[^1]).Height);
            double totalHeights = targets.Sum(s => SafeDouble(() => ((dynamic)s).Height));
            double stepGap = (lastBottom - firstTop - totalHeights) / (targets.Count - 1);
            double cursor = firstTop + SafeDouble(() => ((dynamic)targets[0]).Height) + stepGap;

            for (var i = 1; i < targets.Count - 1; i++)
            {
                ScriptKeepAlive.Pulse();
                object item = targets[i];
                ((dynamic)item).Top = (float)cursor;
                cursor += SafeDouble(() => ((dynamic)item).Height) + stepGap;
            }
        }
    }

    public int RestyleDeckFonts(string fontName, float? minFontSize = null, string? textColorHex = null, dynamic? pres = null)
    {
        EnsureWritable(nameof(RestyleDeckFonts));
        if (string.IsNullOrWhiteSpace(fontName))
        {
            throw new ArgumentException("Tên font không được để trống.", nameof(fontName));
        }

        dynamic p = pres ?? Presentation;
        int? colorBgr = TryParseColorOrNull(textColorHex);
        string trimmedFont = fontName.Trim();
        int updated = 0;

        int slideCount = Convert.ToInt32((object?)p.Slides.Count);
        for (var i = 1; i <= slideCount; i++)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic slide = GetComItem((object)p.Slides, i);
                updated += RestyleShapesRecursive((object)slide.Shapes, trimmedFont, minFontSize, colorBgr, depth: 0);
            }
            catch { }
        }

        return updated;
    }

    public void SetNotes(dynamic slide, string notesText)
    {
        EnsureWritable(nameof(SetNotes));
        if (slide is null) throw new ArgumentNullException(nameof(slide));
        var content = notesText ?? string.Empty;

        dynamic notesShapes = slide.NotesPage.Shapes;
        int count = Convert.ToInt32((object?)notesShapes.Count);
        dynamic? targetShape = null;

        for (var i = 1; i <= count; i++)
        {
            ScriptKeepAlive.Pulse();
            dynamic shp = GetComItem((object)notesShapes, i);
            int phType = SafeInt(() => shp.PlaceholderFormat.Type, 0);
            if (phType == 2 /* ppPlaceholderBody */)
            {
                targetShape = shp;
                break;
            }

            if (targetShape is null && phType != 13 /* ppPlaceholderSlideNumber */ && SafeInt(() => shp.HasTextFrame, 0) != 0)
            {
                targetShape = shp;
            }
        }

        if (targetShape is null)
        {
            throw new InvalidOperationException("Slide không có vùng Speaker Notes để ghi nội dung.");
        }

        targetShape.TextFrame.TextRange.Text = content;
    }

    private static int RestyleShapesRecursive(object shapesObj, string fontName, float? minFontSize, int? colorBgr, int depth)
    {
        if (depth > 4)
        {
            return 0;
        }

        int updated = 0;
        dynamic shapes = shapesObj;
        int count = 0;
        try { count = Convert.ToInt32((object?)shapes.Count); } catch { return 0; }

        for (var i = 1; i <= count; i++)
        {
            ScriptKeepAlive.Pulse();
            try
            {
                dynamic shp = GetComItem((object)shapes, i);
                int type = SafeInt(() => shp.Type, 0);
                if (type == 6 /* msoGroup */)
                {
                    try { updated += RestyleShapesRecursive((object)shp.GroupItems, fontName, minFontSize, colorBgr, depth + 1); }
                    catch { }
                    continue;
                }

                if (SafeInt(() => shp.HasTextFrame, 0) != 0 && SafeInt(() => shp.TextFrame.HasText, 0) != 0)
                {
                    ApplyFontUpdate(shp.TextFrame.TextRange.Font, fontName, minFontSize, colorBgr);
                    updated++;
                }

                if (SafeInt(() => shp.HasTable, 0) != 0)
                {
                    try
                    {
                        dynamic tbl = shp.Table;
                        int rows = Convert.ToInt32((object?)tbl.Rows.Count);
                        int cols = Convert.ToInt32((object?)tbl.Columns.Count);
                        for (var r = 1; r <= rows; r++)
                        {
                            ScriptKeepAlive.Pulse();
                            for (var c = 1; c <= cols; c++)
                            {
                                ScriptKeepAlive.Pulse();
                                try
                                {
                                    dynamic cellShape = tbl.Cell(r, c).Shape;
                                    if (SafeInt(() => cellShape.HasTextFrame, 0) != 0 && SafeInt(() => cellShape.TextFrame.HasText, 0) != 0)
                                    {
                                        ApplyFontUpdate(cellShape.TextFrame.TextRange.Font, fontName, minFontSize, colorBgr);
                                        updated++;
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        return updated;
    }

    private static void ApplyFontUpdate(dynamic font, string fontName, float? minFontSize, int? colorBgr)
    {
        font.Name = fontName;
        if (minFontSize.HasValue && minFontSize.Value > 0)
        {
            double cur = SafeDouble(() => font.Size);
            if (cur > 0 && cur < minFontSize.Value)
            {
                font.Size = minFontSize.Value;
            }
        }

        if (colorBgr.HasValue)
        {
            font.Color.RGB = colorBgr.Value;
        }
    }

    private static void StyleTableCell(
        dynamic cell,
        string text,
        int? fillBgr,
        int? fgBgr,
        string? fontName,
        float fontSize,
        bool bold,
        bool alreadySolid)
    {
        // Every property change re-lays out the table, so only what differs from a new table cell is set: body
        // cells are not bold already, an empty cell needs no text or font, Solid() also makes the fill visible.
        dynamic shp = cell.Shape;
        if (text.Length > 0)
        {
            dynamic tr = shp.TextFrame.TextRange;
            tr.Text = text;
            dynamic font = tr.Font;
            if (fontName is not null) font.Name = fontName;
            if (fontSize > 0) font.Size = fontSize;
            if (bold) font.Bold = -1;
            if (fgBgr.HasValue)
            {
                try { font.Color.RGB = fgBgr.Value; } catch { }
            }
        }

        if (fillBgr.HasValue)
        {
            try
            {
                dynamic fill = shp.Fill;
                if (!alreadySolid) fill.Solid();
                fill.ForeColor.RGB = fillBgr.Value;
            }
            catch { }
        }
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
