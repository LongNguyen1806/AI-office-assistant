using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Read-only access, for Office scripts, to the files office_run_python wrote to OUTPUT_DIR in this turn. Data goes
/// from Python straight into the document (ReadSandboxTable → xl.WriteValues) instead of the agent retyping it into
/// the script: fewer tokens, no transcription errors, and the script stays reusable because it holds no data.
/// </summary>
public static partial class SandboxFileAccess
{
    public const long MaxFileBytes = 50L * 1024 * 1024;

    [GeneratedRegex(@"^-?(0|[1-9]\d*)(\.\d+)?([eE][-+]?\d+)?$", RegexOptions.CultureInvariant)]
    private static partial Regex PlainNumber();

    public static string ReadText(string? folder, string fileName)
    {
        var bytes = File.ReadAllBytes(Resolve(folder, fileName));
        try
        {
            using var reader = new StreamReader(new MemoryStream(bytes), new UTF8Encoding(false, throwOnInvalidBytes: true), detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            return Encoding.Latin1.GetString(bytes);
        }
    }

    public static string[] List(string? folder)
    {
        var root = Root(folder);
        return Directory.Exists(root)
            ? Directory.GetFiles(root, "*", SearchOption.AllDirectories)
                .Select(f => Path.GetRelativePath(root, f).Replace('\\', '/'))
                .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                .ToArray()
            : [];
    }

    /// <summary>
    /// A table file as a 2-D array (first row = header when the file has one), ready for xl.WriteValues.
    /// CSV: plain numbers become double, everything else stays text ("001" stays "001").
    /// JSON: an array of arrays, or an array of objects (header = keys of the first object); <paramref name="key"/>
    /// picks one table out of an object such as {"sheet1": [...], "sheet2": [...]}.
    /// </summary>
    public static object?[,] ReadTable(string? folder, string fileName, string? key = null)
    {
        var text = ReadText(folder, fileName);
        var rows = fileName.EndsWith(".json", StringComparison.OrdinalIgnoreCase)
            ? JsonRows(text, key, fileName)
            : CsvRows(text, fileName.EndsWith(".tsv", StringComparison.OrdinalIgnoreCase) ? '\t' : DetectDelimiter(text));
        var width = rows.Count == 0 ? 0 : rows.Max(r => r.Count);
        var grid = new object?[rows.Count, width];
        for (var r = 0; r < rows.Count; r++)
        {
            for (var c = 0; c < rows[r].Count; c++)
            {
                grid[r, c] = rows[r][c];
            }
        }

        return grid;
    }

    /// <summary>The same table as text rows (for wd.CreateStyledTable / ppt.AddStyledTable: rows[0] = header).</summary>
    public static string[][] ReadRows(string? folder, string fileName, string? key = null)
    {
        var grid = ReadTable(folder, fileName, key);
        var result = new string[grid.GetLength(0)][];
        for (var r = 0; r < result.Length; r++)
        {
            result[r] = new string[grid.GetLength(1)];
            for (var c = 0; c < result[r].Length; c++)
            {
                result[r][c] = grid[r, c] switch
                {
                    null => string.Empty,
                    double d => d.ToString(CultureInfo.InvariantCulture),
                    bool b => b ? "true" : "false",
                    var v => v.ToString() ?? string.Empty
                };
            }
        }

        return result;
    }

    private static string Root(string? folder)
    {
        if (string.IsNullOrWhiteSpace(folder))
        {
            throw new InvalidOperationException("Sandbox Python không bật trong phiên này: chưa có file kết quả nào.");
        }

        return Path.GetFullPath(folder);
    }

    /// <summary>Full path of a file inside OUTPUT_DIR (same checks as reading it).</summary>
    public static string PathOf(string? folder, string fileName) => Resolve(folder, fileName);

    private static string Resolve(string? folder, string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName))
        {
            throw new ArgumentException("Thiếu tên file.");
        }

        var root = Root(folder);
        var full = Path.GetFullPath(Path.Combine(root, fileName));
        if (!full.StartsWith(root.TrimEnd('\\', '/') + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        {
            throw new UnauthorizedAccessException("Chỉ đọc được file trong OUTPUT_DIR của sandbox.");
        }

        var info = new FileInfo(full);
        if (!info.Exists)
        {
            var have = List(folder);
            throw new FileNotFoundException($"OUTPUT_DIR không có file '{fileName}'" +
                (have.Length == 0 ? " (chưa có file nào: chạy office_run_python ghi file trước, trong cùng lượt)." : $". Có: {string.Join(", ", have.Take(20))}."));
        }

        if (info.Length > MaxFileBytes)
        {
            throw new InvalidOperationException($"File {info.Name} lớn hơn {MaxFileBytes / (1024 * 1024)} MB.");
        }

        return full;
    }

    private static char DetectDelimiter(string text)
    {
        var firstLine = text.AsSpan(0, Math.Max(0, text.IndexOf('\n') is var n and >= 0 ? n : text.Length));
        int commas = 0, semicolons = 0, tabs = 0;
        foreach (var ch in firstLine)
        {
            if (ch == ',') commas++;
            else if (ch == ';') semicolons++;
            else if (ch == '\t') tabs++;
        }

        return tabs > commas && tabs >= semicolons ? '\t' : semicolons > commas ? ';' : ',';
    }

    private static List<List<object?>> CsvRows(string text, char delimiter)
    {
        var rows = new List<List<object?>>();
        var row = new List<object?>();
        var field = new StringBuilder();
        var quoted = false;
        var fieldWasQuoted = false;

        void EndField()
        {
            var value = field.ToString();
            row.Add(fieldWasQuoted ? value : CsvValue(value));
            field.Clear();
            fieldWasQuoted = false;
        }

        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            if (quoted)
            {
                if (ch == '"' && i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                else if (ch == '"') quoted = false;
                else field.Append(ch);
            }
            else if (ch == '"' && field.Length == 0) { quoted = true; fieldWasQuoted = true; }
            else if (ch == delimiter) EndField();
            else if (ch == '\r') { }
            else if (ch == '\n') { EndField(); rows.Add(row); row = []; }
            else field.Append(ch);
        }

        if (field.Length > 0 || row.Count > 0)
        {
            EndField();
            rows.Add(row);
        }

        return rows;
    }

    private static object? CsvValue(string value)
    {
        if (value.Length == 0) return null;
        return PlainNumber().IsMatch(value) && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : value;
    }

    private static List<List<object?>> JsonRows(string text, string? key, string fileName)
    {
        using var doc = JsonDocument.Parse(text);
        var root = doc.RootElement;
        if (!string.IsNullOrEmpty(key))
        {
            if (root.ValueKind != JsonValueKind.Object || !root.TryGetProperty(key, out root))
            {
                throw new KeyNotFoundException($"{fileName} không có khóa '{key}'.");
            }
        }
        else if (root.ValueKind == JsonValueKind.Object)
        {
            var keys = string.Join(", ", doc.RootElement.EnumerateObject().Select(p => p.Name).Take(20));
            throw new InvalidOperationException($"{fileName} là object: chọn bảng bằng ReadSandboxTable(\"{fileName}\", \"khóa\"). Các khóa: {keys}.");
        }

        if (root.ValueKind != JsonValueKind.Array)
        {
            throw new InvalidOperationException("Bảng JSON phải là mảng các mảng hoặc mảng các object.");
        }

        var items = root.EnumerateArray().ToList();
        var rows = new List<List<object?>>();
        if (items.Count > 0 && items[0].ValueKind == JsonValueKind.Object)
        {
            var header = items[0].EnumerateObject().Select(p => p.Name).ToList();
            foreach (var item in items.Skip(1).Where(i => i.ValueKind == JsonValueKind.Object))
            {
                foreach (var p in item.EnumerateObject())
                {
                    if (!header.Contains(p.Name)) header.Add(p.Name);
                }
            }

            rows.Add(header.Cast<object?>().ToList());
            foreach (var item in items)
            {
                rows.Add(header.Select(h => item.ValueKind == JsonValueKind.Object && item.TryGetProperty(h, out var v) ? JsonValue(v) : null).ToList());
            }

            return rows;
        }

        foreach (var item in items)
        {
            rows.Add(item.ValueKind == JsonValueKind.Array ? item.EnumerateArray().Select(JsonValue).ToList() : [JsonValue(item)]);
        }

        return rows;
    }

    private static object? JsonValue(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.Number => e.GetDouble(),
        JsonValueKind.String => e.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        _ => e.GetRawText()
    };
}
