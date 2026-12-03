using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class PowerPointScriptToolkit
{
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
}
