using System.Globalization;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Tolerant conversions for values read from Office COM through <c>dynamic</c>. The apps disagree on types: Word
/// returns Font.Bold as an int (-1 on, 0 off, 9999999 mixed), Excel as a bool (or null when mixed), PowerPoint as an
/// MsoTriState int; Word's Range.Information(12) is a bool while Information(3) is an int; Excel's Value2 is a double
/// or a string. A plain C# cast on a dynamic value (<c>(int)font.Bold</c>, <c>(string)cell.Value2</c>,
/// <c>if (shape.HasTable)</c>) throws RuntimeBinderException whenever the guess is wrong, so
/// <see cref="ScriptRuntimeGuardRewriter"/> routes those casts through these helpers instead.
/// </summary>
public static class ComValue
{
    /// <summary>Word's wdUndefined: a property that differs across the range (mixed bold, mixed size...).</summary>
    public const int WordUndefined = 9999999;

    /// <summary>MsoTriState.msoTriStateMixed.</summary>
    public const int MsoTriStateMixed = -2;

    /// <summary>bool → -1/0 (Office's true/false), null → 0, numbers truncated like a C# cast, numeric text parsed.</summary>
    public static int ToInt(object? value) => value switch
    {
        null or DBNull => 0,
        int i => i,
        bool b => b ? -1 : 0,
        double d => checked((int)d),
        float f => checked((int)f),
        decimal m => checked((int)m),
        long l => checked((int)l),
        short s => s,
        byte by => by,
        uint u => checked((int)u),
        ulong ul => checked((int)ul),
        sbyte sb => sb,
        ushort us => us,
        char c => c,
        string s => ParseInt(s),
        Enum e => Convert.ToInt32(e, CultureInfo.InvariantCulture),
        IConvertible conv => conv.ToInt32(CultureInfo.InvariantCulture),
        _ => throw NotConvertible(value, "int")
    };

    public static long ToLong(object? value) => value switch
    {
        null or DBNull => 0,
        long l => l,
        int i => i,
        bool b => b ? -1 : 0,
        double d => checked((long)d),
        float f => checked((long)f),
        decimal m => checked((long)m),
        string s => long.TryParse(s.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var p) ? p : checked((long)ParseDouble(s)),
        IConvertible conv => conv.ToInt64(CultureInfo.InvariantCulture),
        _ => throw NotConvertible(value, "long")
    };

    /// <summary>
    /// Office "true" values: true, any non-zero number (-1 / msoTrue / 1). A mixed value (Word's 9999999,
    /// msoTriStateMixed) is not fully set, so it is false. Null is false; text "true"/"false"/numbers are parsed.
    /// </summary>
    public static bool ToBool(object? value) => value switch
    {
        null or DBNull => false,
        bool b => b,
        int i => i != 0 && i != WordUndefined && i != MsoTriStateMixed,
        string s => ParseBool(s),
        IConvertible conv when IsNumeric(conv) => ToBool(ToDoubleNumber(conv)),
        _ => throw NotConvertible(value, "bool")
    };

    public static double ToDouble(object? value) => value switch
    {
        null or DBNull => 0,
        double d => d,
        bool b => b ? -1 : 0,
        string s => ParseDouble(s),
        DateTime dt => dt.ToOADate(),
        IConvertible conv => conv.ToDouble(CultureInfo.InvariantCulture),
        _ => throw NotConvertible(value, "double")
    };

    public static float ToFloat(object? value) => (float)ToDouble(value);

    public static decimal ToDecimal(object? value) => value switch
    {
        null or DBNull => 0,
        decimal m => m,
        bool b => b ? -1 : 0,
        string s => (decimal)ParseDouble(s),
        IConvertible conv => conv.ToDecimal(CultureInfo.InvariantCulture),
        _ => throw NotConvertible(value, "decimal")
    };

    /// <summary>Text of a COM value: null stays null (like a C# cast), numbers use the invariant culture.</summary>
    public static string? ToStr(object? value) => value switch
    {
        null or DBNull => null,
        string s => s,
        bool b => b ? "True" : "False",
        double d => d.ToString("R", CultureInfo.InvariantCulture),
        IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture)
    };

    /// <summary>
    /// <c>a == b</c> where one side is a COM value: a bool compared with a number compares truthiness
    /// (<c>Excel Font.Bold == -1</c> and <c>Word Font.Bold == true</c> both work), numbers compare by value.
    /// </summary>
    public static bool AreEqual(object? left, object? right)
    {
        if (left is DBNull) left = null;
        if (right is DBNull) right = null;
        if (left is null || right is null)
        {
            return left is null && right is null;
        }

        if (left is bool lb && IsNumericValue(right))
        {
            return lb == ToBool(right);
        }

        if (right is bool rb && IsNumericValue(left))
        {
            return rb == ToBool(left);
        }

        if (IsNumericValue(left) && IsNumericValue(right))
        {
            return ToDouble(left).Equals(ToDouble(right));
        }

        if (left is string ls && right is string rs)
        {
            return string.Equals(ls, rs, StringComparison.Ordinal);
        }

        return left.Equals(right) || Equals(ToStr(left), ToStr(right));
    }

    private static bool IsNumericValue(object value) =>
        value is int or long or short or byte or sbyte or uint or ulong or ushort or double or float or decimal;

    private static bool IsNumeric(IConvertible value) => value.GetTypeCode() is
        TypeCode.Byte or TypeCode.SByte or TypeCode.Int16 or TypeCode.UInt16 or TypeCode.Int32 or TypeCode.UInt32 or
        TypeCode.Int64 or TypeCode.UInt64 or TypeCode.Single or TypeCode.Double or TypeCode.Decimal;

    private static double ToDoubleNumber(IConvertible value) => value.ToDouble(CultureInfo.InvariantCulture);

    private static bool ToBool(double value) =>
        value != 0 && !double.IsNaN(value) && value != WordUndefined && value != MsoTriStateMixed;

    private static int ParseInt(string text)
    {
        var t = text.Trim();
        if (t.Length == 0) return 0;
        if (int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i)) return i;
        return checked((int)ParseDouble(t));
    }

    private static double ParseDouble(string text)
    {
        var t = text.Trim();
        if (t.Length == 0) return 0;
        if (double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out var d)) return d;
        if (double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out d)) return d;
        if (bool.TryParse(t, out var b)) return b ? -1 : 0;
        throw new FormatException($"Không đổi được chuỗi \"{Shorten(t)}\" sang số.");
    }

    private static bool ParseBool(string text)
    {
        var t = text.Trim();
        if (t.Length == 0) return false;
        if (bool.TryParse(t, out var b)) return b;
        if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)) return ToBool(d);
        throw new FormatException($"Không đổi được chuỗi \"{Shorten(t)}\" sang bool.");
    }

    private static InvalidCastException NotConvertible(object value, string target) =>
        new($"Giá trị COM kiểu {value.GetType().Name} không đổi được sang {target}.");

    private static string Shorten(string text) => text.Length <= 40 ? text : text[..40] + "…";
}
