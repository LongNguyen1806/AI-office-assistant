using System.Collections;
using System.Globalization;
using System.Text.Json;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Restricted globals exposed to AI-generated Office COM scripts running on the STA UI thread.
/// </summary>
public sealed class OfficeScriptGlobals
{
    private static readonly IReadOnlyDictionary<string, object?> EmptyArgs =
        new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

    public required dynamic app { get; init; }
    public required dynamic doc { get; init; }
    public required dynamic selection { get; init; }
    public required dynamic targetRange { get; init; }
    public required Action<object> Highlight { get; init; }
    public Action<object?> Print { get; init; } = _ => { };
    public ExcelScriptToolkit? xl { get; init; }
    public WordScriptToolkit? wd { get; init; }
    public PowerPointScriptToolkit? ppt { get; init; }

    /// <summary>Optional runtime parameters passed when running a reusable saved tool.</summary>
    public IReadOnlyDictionary<string, object?> args { get; init; } = EmptyArgs;

    /// <summary>Linked folder/file of the chat (not visible to scripts; used by ReadLinkedFile/ListLinkedFiles).</summary>
    public string? LinkedFolder { private get; init; }

    /// <summary>
    /// Linked folder/file plus this turn's sandbox OUTPUT_DIR for the runtime path guard (not visible to scripts):
    /// AddPicture/InsertFile can take a file office_run_python made. The linked folder comes first, so new files
    /// still go there.
    /// </summary>
    internal string? LinkedPathForGuard =>
        string.Join("|", new[] { LinkedFolder, SandboxFolder }.Where(p => !string.IsNullOrWhiteSpace(p))) is { Length: > 0 } paths
            ? paths
            : null;

    /// <summary>Full text of a file in the chat's linked folder (read-only, max 20 MB).</summary>
    public string ReadLinkedFile(string fileName) => LinkedFileAccess.ReadText(LinkedFolder, fileName);

    /// <summary>Files in the chat's linked folder (relative paths).</summary>
    public string[] ListLinkedFiles() => LinkedFileAccess.List(LinkedFolder);

    /// <summary>OUTPUT_DIR of office_run_python in this turn (read-only for scripts).</summary>
    public string? SandboxFolder { private get; init; }

    /// <summary>Text of a file office_run_python wrote to OUTPUT_DIR in this turn.</summary>
    public string ReadSandboxFile(string fileName) => SandboxFileAccess.ReadText(SandboxFolder, fileName);

    /// <summary>Full path of a file office_run_python wrote to OUTPUT_DIR (for AddPicture, InsertFile...).</summary>
    public string SandboxFilePath(string fileName) => SandboxFileAccess.PathOf(SandboxFolder, fileName);

    /// <summary>Files office_run_python wrote to OUTPUT_DIR in this turn.</summary>
    public string[] ListSandboxFiles() => SandboxFileAccess.List(SandboxFolder);

    /// <summary>A CSV/TSV/JSON table from OUTPUT_DIR as object[,] (row 0 = header), for xl.WriteValues.</summary>
    public object?[,] ReadSandboxTable(string fileName, string? key = null) => SandboxFileAccess.ReadTable(SandboxFolder, fileName, key);

    /// <summary>The same table as string rows (rows[0] = header), for wd.CreateStyledTable / ppt.AddStyledTable.</summary>
    public string[][] ReadSandboxRows(string fileName, string? key = null) => SandboxFileAccess.ReadRows(SandboxFolder, fileName, key);

    /// <summary>Reads a COM value as int whatever Office returned: bool → -1/0, null → 0, numeric text parsed.</summary>
    public int ComInt(object? value) => ComValue.ToInt(value);

    /// <summary>Reads a COM value as bool: true / any non-zero number (-1, msoTrue); mixed (9999999, -2) and null → false.</summary>
    public bool ComBool(object? value) => ComValue.ToBool(value);

    /// <summary>Reads a COM value as double: bool → -1/0, null → 0, numeric text parsed.</summary>
    public double ComDouble(object? value) => ComValue.ToDouble(value);

    /// <summary>Text of a COM value (numbers in invariant culture); null stays null.</summary>
    public string? ComStr(object? value) => ComValue.ToStr(value);

    public string ArgString(string name, string defaultValue = "")
    {
        if (!TryGetArg(name, out var raw) || raw is null) return defaultValue;
        return raw switch
        {
            string s => s,
            JsonElement je when je.ValueKind == JsonValueKind.String => je.GetString() ?? defaultValue,
            JsonElement je when je.ValueKind == JsonValueKind.Null => defaultValue,
            JsonElement je => je.ToString(),
            IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
            _ => Convert.ToString(raw, CultureInfo.InvariantCulture) ?? defaultValue
        };
    }

    public double ArgNumber(string name, double defaultValue = 0)
    {
        if (!TryGetArg(name, out var raw) || raw is null) return defaultValue;
        switch (raw)
        {
            case double d: return d;
            case float f: return f;
            case decimal dec: return (double)dec;
            case int i: return i;
            case long l: return l;
            case JsonElement je when je.ValueKind == JsonValueKind.Number && je.TryGetDouble(out var jd): return jd;
            case JsonElement je when je.ValueKind == JsonValueKind.String &&
                                     double.TryParse(je.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var jsd):
                return jsd;
            default:
                return double.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var parsed)
                    ? parsed
                    : defaultValue;
        }
    }

    public int ArgInt(string name, int defaultValue = 0)
    {
        if (!TryGetArg(name, out var raw) || raw is null) return defaultValue;
        switch (raw)
        {
            case int i: return i;
            case long l: return checked((int)l);
            case double d: return (int)Math.Round(d);
            case float f: return (int)Math.Round(f);
            case JsonElement je when je.ValueKind == JsonValueKind.Number && je.TryGetInt32(out var ji): return ji;
            case JsonElement je when je.ValueKind == JsonValueKind.Number && je.TryGetDouble(out var jd): return (int)Math.Round(jd);
            case JsonElement je when je.ValueKind == JsonValueKind.String &&
                                     int.TryParse(je.GetString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var jsi):
                return jsi;
            default:
                return int.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
                    ? parsed
                    : defaultValue;
        }
    }

    public bool ArgBool(string name, bool defaultValue = false)
    {
        if (!TryGetArg(name, out var raw) || raw is null) return defaultValue;
        switch (raw)
        {
            case bool b: return b;
            case JsonElement je when je.ValueKind is JsonValueKind.True or JsonValueKind.False: return je.GetBoolean();
            case JsonElement je when je.ValueKind == JsonValueKind.String && bool.TryParse(je.GetString(), out var jsb): return jsb;
            case JsonElement je when je.ValueKind == JsonValueKind.Number && je.TryGetDouble(out var jdn): return Math.Abs(jdn) > double.Epsilon;
            default:
                return bool.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture), out var parsed)
                    ? parsed
                    : defaultValue;
        }
    }

    public string[] ArgStringArray(string name)
    {
        if (!TryGetArg(name, out var raw) || raw is null) return [];
        if (raw is string[] arr) return arr;
        if (raw is JsonElement je && je.ValueKind == JsonValueKind.Array)
        {
            var items = new List<string>();
            foreach (var elem in je.EnumerateArray())
            {
                var s = elem.ValueKind == JsonValueKind.String ? elem.GetString() : elem.ToString();
                if (s is not null) items.Add(s);
            }

            return items.ToArray();
        }

        if (raw is string single)
        {
            return single
                .Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        }

        if (raw is IEnumerable enumerable)
        {
            var items = new List<string>();
            foreach (var item in enumerable)
            {
                var s = Convert.ToString(item, CultureInfo.InvariantCulture);
                if (s is not null) items.Add(s);
            }

            return items.ToArray();
        }

        return [];
    }

    internal static IReadOnlyDictionary<string, object?> NormalizeArgs(IReadOnlyDictionary<string, object?>? raw)
    {
        if (raw is null || raw.Count == 0)
        {
            return EmptyArgs;
        }

        var copy = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in raw)
        {
            if (!string.IsNullOrWhiteSpace(kv.Key))
            {
                copy[kv.Key] = kv.Value;
            }
        }

        return copy;
    }

    private bool TryGetArg(string name, out object? value)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            value = null;
            return false;
        }

        return args.TryGetValue(name.Trim(), out value);
    }

    /// <summary>Host-only time/recursion guard reached by code injected by <see cref="ScriptGuardRewriter"/>.</summary>
    public ScriptExecutionGuard __ai_guard { get; } = new();
}
