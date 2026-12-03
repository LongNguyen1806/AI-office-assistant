using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class PowerPointScriptToolkit
{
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
}
