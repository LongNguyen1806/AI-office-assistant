using System.Collections;
using System.Globalization;
using System.Text;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters.Media;

/// <summary>
/// Bounding box of one or more shapes in Office point coordinates (pt).
/// </summary>
public sealed record ShapeBoundsPt(double Left, double Top, double Right, double Bottom)
{
    public double Width => Math.Max(0, Right - Left);
    public double Height => Math.Max(0, Bottom - Top);
}

/// <summary>
/// Reads structured COM/vector metadata (geometry, rotation bounds, OLE BGR colors,
/// connector links, Excel cell anchors, nested GroupItems, and embedded text)
/// across PowerPoint, Word, and Excel shape selections.
/// </summary>
public static class OfficeShapeInspector
{
    public static List<object> CollectShapeRange(object? shapeRangeObj, int maxCount = 32)
    {
        var result = new List<object>();
        if (shapeRangeObj is null || maxCount <= 0)
        {
            return result;
        }

        if (shapeRangeObj is IReadOnlyList<object> list)
        {
            foreach (var item in list)
            {
                if (item is not null)
                {
                    result.Add(item);
                    if (result.Count >= maxCount) break;
                }
            }

            return result;
        }

        try
        {
            dynamic sr = shapeRangeObj;
            int count = (int)sr.Count;
            int limit = Math.Min(count, maxCount);
            for (var i = 1; i <= limit; i++)
            {
                object? item = null;
                try { item = (object?)sr[i]; }
                catch
                {
                    try { item = (object?)sr.Item(i); } catch { }
                }

                if (item is not null)
                {
                    result.Add(item);
                }
            }

            return result;
        }
        catch
        {
            result.Clear();
        }

        if (shapeRangeObj is IEnumerable enumerable)
        {
            try
            {
                foreach (var item in enumerable)
                {
                    if (item is not null)
                    {
                        result.Add(item);
                        if (result.Count >= maxCount) break;
                    }
                }
            }
            catch { }
        }

        return result;
    }

    /// <summary>
    /// Converts Office COM OLE BGR color (0x00BBGGRR) to standard #RRGGBB hex.
    /// </summary>
    public static string? OleRgbToHex(int oleRgb)
    {
        int r = oleRgb & 0xFF;
        int g = (oleRgb >> 8) & 0xFF;
        int b = (oleRgb >> 16) & 0xFF;
        return $"#{r:X2}{g:X2}{b:X2}";
    }

    public static string GetShapeTypeName(object shapeObj)
    {
        dynamic shape = shapeObj;
        try { if (Convert.ToInt32((object?)shape.HasChart) != 0) return "Chart"; } catch { }
        try { if (Convert.ToInt32((object?)shape.HasSmartArt) != 0) return "SmartArt"; } catch { }
        try { if (Convert.ToInt32((object?)shape.HasTable) != 0) return "Table"; } catch { }

        if (TryReadInt(() => shape.Type, out var type))
        {
            return type switch
            {
                1 => "AutoShape",
                2 => "Callout",
                3 => "Chart",
                4 => "Comment",
                5 => "Freeform",
                6 => "Group",
                7 => "EmbeddedOLE",
                8 => "FormControl",
                9 => "Line",
                10 => "LinkedOLE",
                11 => "LinkedPicture",
                12 => "OLEControl",
                13 => "Picture",
                14 => "Placeholder",
                15 => "TextEffect",
                16 => "Media",
                17 => "TextBox",
                18 => "ScriptAnchor",
                19 => "Table",
                20 => "Canvas",
                21 => "Diagram",
                22 => "Ink",
                23 => "InkComment",
                24 => "SmartArt",
                25 => "Slicer",
                26 => "WebVideo",
                27 => "ContentApp",
                28 => "Graphic/SVG",
                29 => "LinkedGraphic",
                30 => "3DModel",
                _ => "Shape"
            };
        }

        return "Shape";
    }

    public static string? GetAutoShapeTypeName(int autoShapeType)
    {
        if (autoShapeType <= 0)
        {
            return null;
        }

        return autoShapeType switch
        {
            1 => "Rectangle",
            2 => "Parallelogram",
            3 => "Trapezoid",
            4 => "Diamond",
            5 => "RoundedRectangle",
            6 => "Octagon",
            7 => "IsoscelesTriangle",
            8 => "RightTriangle",
            9 => "Oval",
            10 => "Hexagon",
            11 => "Cross",
            12 => "RegularPentagon",
            13 => "Can",
            14 => "Cube",
            15 => "Bevel",
            16 => "FoldedCorner",
            17 => "SmileyFace",
            18 => "Donut",
            19 => "NoSymbol",
            20 => "BlockArc",
            21 => "Heart",
            22 => "LightningBolt",
            23 => "Sun",
            24 => "Moon",
            25 => "Arc",
            33 => "RightArrow",
            34 => "LeftArrow",
            35 => "UpArrow",
            36 => "DownArrow",
            37 => "LeftRightArrow",
            38 => "UpDownArrow",
            39 => "QuadArrow",
            41 => "BentArrow",
            42 => "UTurnArrow",
            45 => "CurvedRightArrow",
            46 => "CurvedLeftArrow",
            47 => "CurvedUpArrow",
            48 => "CurvedDownArrow",
            51 => "Pentagon",
            52 => "Chevron",
            61 => "FlowchartProcess",
            62 => "FlowchartAlternateProcess",
            63 => "FlowchartDecision",
            64 => "FlowchartData",
            65 => "FlowchartPredefinedProcess",
            66 => "FlowchartInternalStorage",
            67 => "FlowchartDocument",
            68 => "FlowchartMultidocument",
            69 => "FlowchartTerminator",
            70 => "FlowchartPreparation",
            71 => "FlowchartManualInput",
            72 => "FlowchartManualOperation",
            73 => "FlowchartConnector",
            105 => "RectangularCallout",
            106 => "RoundedRectangularCallout",
            107 => "OvalCallout",
            108 => "CloudCallout",
            151 => "Snip1Rectangle",
            155 => "Round1Rectangle",
            169 => "Frame",
            183 => "Cloud",
            _ => $"AutoShape#{autoShapeType}"
        };
    }

    public static ShapeBoundsPt? ComputeUnionBoundsPt(IReadOnlyList<object> shapes)
    {
        if (shapes.Count == 0)
        {
            return null;
        }

        double minX = double.PositiveInfinity;
        double minY = double.PositiveInfinity;
        double maxX = double.NegativeInfinity;
        double maxY = double.NegativeInfinity;
        bool hasAny = false;

        foreach (var shpObj in shapes)
        {
            if (shpObj is null) continue;
            dynamic shape = shpObj;

            if (!TryReadDouble(() => shape.Left, out var left) ||
                !TryReadDouble(() => shape.Top, out var top) ||
                !TryReadDouble(() => shape.Width, out var width) ||
                !TryReadDouble(() => shape.Height, out var height))
            {
                continue;
            }

            if (width < 0 || height < 0 || (width == 0 && height == 0))
            {
                continue;
            }

            double rotation = TryReadDouble(() => shape.Rotation, out var rot) ? rot : 0.0;
            if (Math.Abs(rotation) > 0.01)
            {
                double cx = left + width / 2.0;
                double cy = top + height / 2.0;
                double rad = rotation * Math.PI / 180.0;
                double cos = Math.Cos(rad);
                double sin = Math.Sin(rad);
                double hw = width / 2.0;
                double hh = height / 2.0;

                ReadOnlySpan<(double dx, double dy)> corners =
                [
                    (-hw, -hh),
                    (hw, -hh),
                    (hw, hh),
                    (-hw, hh)
                ];

                foreach (var (dx, dy) in corners)
                {
                    double rx = cx + dx * cos - dy * sin;
                    double ry = cy + dx * sin + dy * cos;
                    minX = Math.Min(minX, rx);
                    minY = Math.Min(minY, ry);
                    maxX = Math.Max(maxX, rx);
                    maxY = Math.Max(maxY, ry);
                }
            }
            else
            {
                minX = Math.Min(minX, left);
                minY = Math.Min(minY, top);
                maxX = Math.Max(maxX, left + width);
                maxY = Math.Max(maxY, top + height);
            }

            hasAny = true;
        }

        return hasAny ? new ShapeBoundsPt(minX, minY, maxX, maxY) : null;
    }

    public static string ExtractPlainTextFromShapes(IReadOnlyList<object> shapes, int maxChars = 4000)
    {
        if (shapes.Count == 0 || maxChars <= 0)
        {
            return string.Empty;
        }

        var items = new List<(string Name, string Text)>();
        bool singleNonGroup = shapes.Count == 1 && !IsGroupShape(shapes[0]);

        foreach (var shp in shapes)
        {
            CollectTextRecursive(shp, depth: 0, items);
        }

        if (items.Count == 0)
        {
            return string.Empty;
        }

        if (singleNonGroup && items.Count == 1)
        {
            var single = items[0].Text;
            return single.Length > maxChars ? single[..maxChars] : single;
        }

        var sb = new StringBuilder();
        foreach (var (name, text) in items)
        {
            var line = $"[{name}]: {text}";
            if (sb.Length > 0 && sb.Length + line.Length + 1 > maxChars)
            {
                break;
            }

            if (sb.Length > 0) sb.AppendLine();
            sb.Append(line.Length > maxChars ? line[..maxChars] : line);
        }

        return sb.ToString().Trim();
    }

    public static string DescribeShapeRange(object shapeRangeOrListObj, OfficeAppType app, int maxShapes = 24)
    {
        var shapes = CollectShapeRange(shapeRangeOrListObj, maxShapes);
        if (shapes.Count == 0)
        {
            return string.Empty;
        }

        var sb = new StringBuilder();
        sb.AppendLine($"[Cấu trúc đối tượng đang chọn ({app}, {shapes.Count} đối tượng)]");

        int remaining = 5900;
        for (var i = 0; i < shapes.Count && remaining > 0; i++)
        {
            AppendShapeDescription(sb, shapes[i], app, depth: 0, ref remaining);
        }

        return sb.ToString().TrimEnd();
    }

    public static string FormatShapeNamesSummary(IReadOnlyList<object> shapes, int maxListed = 3)
    {
        if (shapes.Count == 0)
        {
            return string.Empty;
        }

        var names = new List<string>(Math.Min(maxListed, shapes.Count));
        var limit = Math.Min(maxListed, shapes.Count);
        for (var i = 0; i < limit; i++)
        {
            names.Add(ReadShapeName(shapes[i]));
        }

        var joined = string.Join(", ", names);
        return shapes.Count > maxListed ? $"{joined} +{shapes.Count - maxListed}" : joined;
    }

    private static void AppendShapeDescription(StringBuilder sb, object shapeObj, OfficeAppType app, int depth, ref int remaining)
    {
        if (shapeObj is null || depth > 3 || remaining <= 0)
        {
            return;
        }

        dynamic shape = shapeObj;
        string name = ReadShapeName(shapeObj);
        string typeName = GetShapeTypeName(shapeObj);
        string typeDetail = typeName;

        if (TryReadInt(() => shape.AutoShapeType, out var autoType))
        {
            var autoName = GetAutoShapeTypeName(autoType);
            if (!string.IsNullOrEmpty(autoName))
            {
                typeDetail = $"{typeName} ({autoName})";
            }
        }

        var parts = new List<string> { name, typeDetail };

        // Geometry
        bool hasPos = TryReadDouble(() => shape.Left, out var left);
        bool hasTop = TryReadDouble(() => shape.Top, out var top);
        hasPos = hasPos && hasTop;
        bool hasSize = TryReadDouble(() => shape.Width, out var width);
        bool hasHeight = TryReadDouble(() => shape.Height, out var height);
        hasSize = hasSize && hasHeight;
        if (hasPos || hasSize)
        {
            var geo = new StringBuilder();
            if (hasPos)
            {
                geo.Append(string.Format(CultureInfo.InvariantCulture, "pos=({0:0.#}, {1:0.#})pt", left, top));
            }

            if (hasSize)
            {
                if (geo.Length > 0) geo.Append(", ");
                geo.Append(string.Format(CultureInfo.InvariantCulture, "size={0:0.#}x{1:0.#}pt", width, height));
            }

            if (TryReadDouble(() => shape.Rotation, out var rot) && Math.Abs(rot) > 0.1)
            {
                geo.Append(string.Format(CultureInfo.InvariantCulture, ", rot={0:0.#}°", rot));
            }

            parts.Add(geo.ToString());
        }

        // Excel cell anchors
        if (app == OfficeAppType.Excel)
        {
            string? tl = ReadSafeString(() => shape.TopLeftCell.Address[false, false]);
            string? br = ReadSafeString(() => shape.BottomRightCell.Address[false, false]);
            if (!string.IsNullOrWhiteSpace(tl))
            {
                parts.Add(!string.IsNullOrWhiteSpace(br) && !string.Equals(tl, br, StringComparison.OrdinalIgnoreCase)
                    ? $"cells={tl}:{br}"
                    : $"cells={tl}");
            }
        }

        // Fill
        var fillDesc = ReadFillDescription(shape);
        if (!string.IsNullOrEmpty(fillDesc))
        {
            parts.Add(fillDesc);
        }

        // Line / Arrows
        var lineDesc = ReadLineDescription(shape);
        if (!string.IsNullOrEmpty(lineDesc))
        {
            parts.Add(lineDesc);
        }

        // Connector links
        var connDesc = ReadConnectorDescription(shape);
        if (!string.IsNullOrEmpty(connDesc))
        {
            parts.Add(connDesc);
        }

        // Alt text
        var alt = ReadSafeString(() => shape.AlternativeText);
        if (!string.IsNullOrWhiteSpace(alt))
        {
            var altClipped = alt.Replace('\r', ' ').Replace('\n', ' ').Trim();
            if (altClipped.Length > 120) altClipped = altClipped[..120] + "…";
            parts.Add($"alt=\"{altClipped}\"");
        }

        // Text snippet (direct shape text)
        var directText = TryReadDirectShapeText(shapeObj);
        if (!string.IsNullOrEmpty(directText))
        {
            var singleLineText = directText.Replace("\n", " / ");
            if (singleLineText.Length > 300) singleLineText = singleLineText[..300] + "…";
            parts.Add($"text=\"{singleLineText}\"");
        }

        var indent = depth > 0 ? new string(' ', depth * 2) : string.Empty;
        var bullet = $"{indent}- {string.Join(" | ", parts)}";
        if (bullet.Length > remaining)
        {
            bullet = bullet[..remaining];
        }

        sb.AppendLine(bullet);
        remaining -= bullet.Length + 1;

        if (IsGroupShape(shapeObj) && depth < 3 && remaining > 0)
        {
            try
            {
                var children = CollectShapeRange((object?)shape.GroupItems, maxCount: 16);
                foreach (var child in children)
                {
                    if (remaining <= 0) break;
                    AppendShapeDescription(sb, child, app, depth + 1, ref remaining);
                }
            }
            catch { }
        }
    }

    private static string? ReadFillDescription(dynamic shape)
    {
        try
        {
            dynamic fill = shape.Fill;
            if (TryReadBoolLike(() => fill.Visible, out var visible))
            {
                if (!visible)
                {
                    return "fill=none";
                }
            }

            if (TryReadInt(() => fill.ForeColor.RGB, out var rgb))
            {
                return $"fill={OleRgbToHex(rgb)}";
            }
        }
        catch { }

        return null;
    }

    private static string? ReadLineDescription(dynamic shape)
    {
        try
        {
            dynamic line = shape.Line;
            if (TryReadBoolLike(() => line.Visible, out var visible))
            {
                if (!visible)
                {
                    return "line=none";
                }
            }

            var lineParts = new List<string>();
            if (TryReadInt(() => line.ForeColor.RGB, out var rgb))
            {
                lineParts.Add(OleRgbToHex(rgb)!);
            }

            if (TryReadDouble(() => line.Weight, out var weight) && weight > 0)
            {
                lineParts.Add(string.Format(CultureInfo.InvariantCulture, "{0:0.#}pt", weight));
            }

            bool beginArrow = TryReadInt(() => line.BeginArrowheadStyle, out var bas) && bas > 1;
            bool endArrow = TryReadInt(() => line.EndArrowheadStyle, out var eas) && eas > 1;
            if (beginArrow && endArrow) lineParts.Add("arrow=both");
            else if (endArrow) lineParts.Add("arrow=end");
            else if (beginArrow) lineParts.Add("arrow=begin");

            return lineParts.Count > 0 ? $"line={string.Join(" ", lineParts)}" : null;
        }
        catch
        {
            return null;
        }
    }

    private static string? ReadConnectorDescription(dynamic shape)
    {
        try
        {
            if (!TryReadBoolLike(() => shape.Connector, out var isConnector) || !isConnector)
            {
                return null;
            }

            dynamic cf = shape.ConnectorFormat;
            string? begin = null;
            string? end = null;
            if (TryReadBoolLike(() => cf.BeginConnected, out var bc) && bc)
            {
                begin = ReadSafeString(() => cf.BeginConnectedShape.Name);
            }

            if (TryReadBoolLike(() => cf.EndConnected, out var ec) && ec)
            {
                end = ReadSafeString(() => cf.EndConnectedShape.Name);
            }

            return $"connects: {begin ?? "?"} -> {end ?? "?"}";
        }
        catch
        {
            return null;
        }
    }

    private static void CollectTextRecursive(object shapeObj, int depth, List<(string Name, string Text)> items)
    {
        if (shapeObj is null || depth > 3)
        {
            return;
        }

        if (IsGroupShape(shapeObj))
        {
            try
            {
                dynamic shape = shapeObj;
                var children = CollectShapeRange((object?)shape.GroupItems, maxCount: 24);
                foreach (var child in children)
                {
                    CollectTextRecursive(child, depth + 1, items);
                }
            }
            catch { }

            return;
        }

        var text = TryReadDirectShapeText(shapeObj);
        if (!string.IsNullOrEmpty(text))
        {
            items.Add((ReadShapeName(shapeObj), text));
        }
    }

    private static string TryReadDirectShapeText(object shapeObj)
    {
        dynamic shape = shapeObj;

        try
        {
            if (TryReadBoolLike(() => shape.TextFrame2.HasText, out var has2) && has2)
            {
                var raw = ReadSafeString(() => shape.TextFrame2.TextRange.Text);
                var clean = CleanShapeText(raw);
                if (!string.IsNullOrEmpty(clean)) return clean;
            }
        }
        catch { }

        try
        {
            bool hasFrame = !TryReadBoolLike(() => shape.HasTextFrame, out var hf) || hf;
            if (hasFrame && TryReadBoolLike(() => shape.TextFrame.HasText, out var has1) && has1)
            {
                var raw = ReadSafeString(() => shape.TextFrame.TextRange.Text);
                var clean = CleanShapeText(raw);
                if (!string.IsNullOrEmpty(clean)) return clean;
            }
        }
        catch { }

        // Handle TextFrame.TextRange without explicit HasText on simple shapes/fakes
        try
        {
            bool hasFrame = TryReadBoolLike(() => shape.HasTextFrame, out var hf) && hf;
            if (hasFrame)
            {
                var raw = ReadSafeString(() => shape.TextFrame.TextRange.Text);
                var clean = CleanShapeText(raw);
                if (!string.IsNullOrEmpty(clean)) return clean;
            }
        }
        catch { }

        return string.Empty;
    }

    private static string CleanShapeText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return string.Empty;
        }

        var normalized = raw
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Replace('\v', '\n')
            .Replace("\a", string.Empty, StringComparison.Ordinal);

        var lines = normalized
            .Split('\n')
            .Select(l => l.Trim())
            .Where(l => l.Length > 0);

        return string.Join('\n', lines).Trim();
    }

    private static bool IsGroupShape(object shapeObj)
    {
        dynamic shape = shapeObj;
        return TryReadInt(() => shape.Type, out var t) && t == 6;
    }

    private static string ReadShapeName(object shapeObj)
    {
        dynamic shape = shapeObj;
        return ReadSafeString(() => shape.Name) ?? GetShapeTypeName(shapeObj);
    }

    private static string? ReadSafeString(Func<object?> getter)
    {
        try
        {
            var val = Convert.ToString(getter(), CultureInfo.InvariantCulture);
            return string.IsNullOrWhiteSpace(val) ? null : val.Trim();
        }
        catch
        {
            return null;
        }
    }

    private static bool TryReadInt(Func<object?> getter, out int value)
    {
        value = 0;
        try
        {
            var raw = getter();
            if (raw is null) return false;
            value = Convert.ToInt32(raw, CultureInfo.InvariantCulture);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool TryReadDouble(Func<object?> getter, out double value)
    {
        value = 0;
        try
        {
            var raw = getter();
            if (raw is null) return false;
            value = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
            return !double.IsNaN(value) && !double.IsInfinity(value);
        }
        catch
        {
            return false;
        }
    }

    private static bool TryReadBoolLike(Func<object?> getter, out bool value)
    {
        value = false;
        try
        {
            var raw = getter();
            if (raw is null) return false;
            if (raw is bool b)
            {
                value = b;
                return true;
            }

            value = Convert.ToInt32(raw, CultureInfo.InvariantCulture) != 0;
            return true;
        }
        catch
        {
            return false;
        }
    }
}
