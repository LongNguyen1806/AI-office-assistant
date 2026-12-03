global using static OfficeAiChat.Adapters.ComHelpers;
using System.Globalization;
using OfficeAiChat.Adapters.Scripting;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Small COM helpers shared by the three adapters and toolkits (one copy instead of one per file).
/// Imported everywhere in this project by the global using below.
/// </summary>
internal static class ComHelpers
{
    /// <summary>Trimmed text of a COM property, or null when empty or the read throws.</summary>
    internal static string? SafeString(Func<object?> getter)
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

    /// <summary>A COM number, or 0 when null or the read throws.</summary>
    internal static double SafeDouble(Func<object?> getter)
    {
        try
        {
            var val = getter();
            return val is null ? 0 : Convert.ToDouble(val, CultureInfo.InvariantCulture);
        }
        catch
        {
            return 0;
        }
    }

    /// <summary>A COM integer, or <paramref name="fallback"/> when null or the read throws.</summary>
    internal static int SafeInt(Func<object?> getter, int fallback)
    {
        try
        {
            var val = getter();
            return val is null ? fallback : Convert.ToInt32(val, CultureInfo.InvariantCulture);
        }
        catch
        {
            return fallback;
        }
    }

    internal static int PointsToPx(double pts) => pts > 0 ? (int)Math.Round(pts * 96.0 / 72.0) : 0;

    /// <summary>Item N (1-based) of a COM collection: .Item(n), else the indexer.</summary>
    internal static dynamic GetComItem(object collectionObj, int oneBasedIndex)
    {
        dynamic col = collectionObj;
        try { return col.Item(oneBasedIndex); }
        catch { return col[oneBasedIndex]; }
    }

    internal static bool IsNoneColor(string hex) =>
        string.Equals(hex.Trim(), "none", StringComparison.OrdinalIgnoreCase);

    /// <summary>Null for an empty or "none" color, else the OLE BGR value.</summary>
    internal static int? TryParseColorOrNull(string? hex) =>
        string.IsNullOrWhiteSpace(hex) || IsNoneColor(hex) ? null : ParseHexToOleBgr(hex);

    /// <summary>"#RRGGBB" or "#RGB" → OLE BGR int (what Office .Color expects).</summary>
    internal static int ParseHexToOleBgr(string hex)
    {
        if (string.IsNullOrWhiteSpace(hex))
        {
            throw new ArgumentException("Mã màu hex không được để trống.", nameof(hex));
        }

        var clean = hex.Trim();
        if (clean.StartsWith('#'))
        {
            clean = clean[1..];
        }

        if (clean.Length == 3)
        {
            clean = $"{clean[0]}{clean[0]}{clean[1]}{clean[1]}{clean[2]}{clean[2]}";
        }

        if (clean.Length != 6 ||
            !int.TryParse(clean[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var r) ||
            !int.TryParse(clean[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var g) ||
            !int.TryParse(clean[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var b))
        {
            throw new ArgumentException($"Mã màu hex không hợp lệ: '{hex}'. Dùng định dạng #RRGGBB.", nameof(hex));
        }

        return r + (g << 8) + (b << 16);
    }

    /// <summary>
    /// Reads rows×cols of an Excel range (first area) in one COM call: values (Value, else Value2) or formulas.
    /// </summary>
    internal static object?[,] ReadRange2D(dynamic area, int rows, int cols, bool useFormula)
    {
        var result = new object?[rows, cols];
        dynamic targetArea = (int)area.Areas.Count > 1 ? area.Areas[1] : area;
        dynamic sub = rows == 1 && cols == 1 ? targetArea.Cells[1, 1] : targetArea.Resize[rows, cols];
        object? raw;
        if (useFormula)
        {
            raw = (object?)sub.Formula;
        }
        else
        {
            try { raw = (object?)sub.Value; }
            catch { raw = (object?)sub.Value2; }
        }

        if (raw is Array matrix && matrix.Rank == 2)
        {
            int rLo = matrix.GetLowerBound(0);
            int cLo = matrix.GetLowerBound(1);
            int rCount = Math.Min(rows, matrix.GetLength(0));
            int cCount = Math.Min(cols, matrix.GetLength(1));
            for (var r = 0; r < rCount; r++)
            {
                ScriptKeepAlive.Pulse();
                for (var c = 0; c < cCount; c++)
                {
                    ScriptKeepAlive.Pulse();
                    result[r, c] = matrix.GetValue(rLo + r, cLo + c);
                }
            }
        }
        else
        {
            result[0, 0] = raw;
        }

        return result;
    }
}
