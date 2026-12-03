using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class ExcelScriptToolkit
{
    /// <summary>
    /// Inspects non-cell structural metadata of a worksheet or workbook: sheet visibility/protection,
    /// PivotTables, ListObjects, AutoFilter, Comments/ThreadedComments, Named Ranges, FormatConditions, Hyperlinks, Shapes/TextBoxes.
    /// </summary>
    public string InspectSheetMetadata(dynamic sheetOrWorkbook)
    {
        var sb = new StringBuilder();
        object targetObj = (object)sheetOrWorkbook;
        dynamic? wb = null;
        dynamic? targetSheet = null;

        try
        {
            dynamic probe = targetObj;
            _ = probe.Worksheets;
            wb = probe;
        }
        catch
        {
            try
            {
                dynamic probe = targetObj;
                targetSheet = probe.Worksheet;
            }
            catch
            {
                targetSheet = targetObj;
            }
        }

        if (wb is null && targetSheet is not null)
        {
            try { wb = targetSheet.Parent; } catch { }
        }

        if (wb is not null)
        {
            try
            {
                int wsCount = (int)wb.Worksheets.Count;
                sb.AppendLine($"Workbook có {wsCount} sheet:");
                for (var s = 1; s <= Math.Min(40, wsCount); s++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic ws = wb.Worksheets[s];
                        string sName = Convert.ToString((object?)ws.Name) ?? $"Sheet{s}";
                        var flags = new List<string>();
                        try
                        {
                            dynamic used = ws.UsedRange;
                            flags.Add($"{(int)used.Rows.Count}x{(int)used.Columns.Count}");
                        }
                        catch { }

                        try
                        {
                            int vis = (int)ws.Visible;
                            if (vis == 0) flags.Add("ẨN");
                            else if (vis == 2) flags.Add("ẨN SÂU");
                        }
                        catch { }

                        try { if ((bool)ws.ProtectContents) flags.Add("KHÓA"); } catch { }
                        try { int c = (int)ws.ChartObjects().Count; if (c > 0) flags.Add($"{c} chart"); } catch { }
                        try { int p = (int)ws.PivotTables().Count; if (p > 0) flags.Add($"{p} pivot"); } catch { }
                        try { int l = (int)ws.ListObjects.Count; if (l > 0) flags.Add($"{l} table"); } catch { }

                        sb.AppendLine($"- {sName}{(flags.Count > 0 ? $" ({string.Join(", ", flags)})" : string.Empty)}");
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int csCount = (int)wb.Charts.Count;
                if (csCount > 0)
                {
                    var names = new List<string>();
                    for (var i = 1; i <= Math.Min(15, csCount); i++)
                    {
                        ScriptKeepAlive.Pulse();
                        try { names.Add(Convert.ToString((object?)wb.Charts[i].Name) ?? $"Chart{i}"); } catch { }
                    }

                    if (names.Count > 0) sb.AppendLine($"Chart Sheet độc lập ({csCount}): {string.Join(", ", names)}");
                }
            }
            catch { }

            if (targetSheet is null)
            {
                try { targetSheet = wb.ActiveSheet; } catch { }
            }
        }

        if (targetSheet is not null)
        {
            string sName = Convert.ToString((object?)targetSheet.Name) ?? "Sheet1";
            sb.AppendLine($"Chi tiết sheet {sName}:");

            try
            {
                bool afMode = (bool)targetSheet.AutoFilterMode;
                bool fMode = false;
                try { fMode = (bool)targetSheet.FilterMode; } catch { }
                if (afMode || fMode)
                {
                    string afAddr = string.Empty;
                    try { afAddr = Convert.ToString((object?)targetSheet.AutoFilter.Range.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- AutoFilter: {(string.IsNullOrEmpty(afAddr) ? "Bật" : afAddr)}, FilterMode={fMode}");
                }
            }
            catch { }

            try
            {
                int ptCount = (int)targetSheet.PivotTables().Count;
                for (var p = 1; p <= Math.Min(10, ptCount); p++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic pt = targetSheet.PivotTables(p);
                    string ptName = Convert.ToString((object?)pt.Name) ?? $"Pivot{p}";
                    string ptAddr = string.Empty;
                    try { ptAddr = Convert.ToString((object?)pt.TableRange2.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- PivotTable: {ptName} ({ptAddr})");
                }
            }
            catch { }

            try
            {
                int loCount = (int)targetSheet.ListObjects.Count;
                for (var i = 1; i <= Math.Min(12, loCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic lo = targetSheet.ListObjects.Item(i);
                    string loName = Convert.ToString((object?)lo.Name) ?? $"Table{i}";
                    string loAddr = string.Empty;
                    try { loAddr = Convert.ToString((object?)lo.Range.Address[false, false]) ?? string.Empty; } catch { }
                    sb.AppendLine($"- ListObject: {loName} ({loAddr})");
                }
            }
            catch { }

            try
            {
                int cCount = (int)targetSheet.Comments.Count;
                for (var i = 1; i <= Math.Min(15, cCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic cm = targetSheet.Comments.Item(i);
                    string addr = Convert.ToString((object?)cm.Parent.Address[false, false]) ?? "?";
                    string text = (Convert.ToString((object?)cm.Text()) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                    sb.AppendLine($"- Note {addr}: {text}");
                }
            }
            catch { }

            try
            {
                int tcCount = (int)targetSheet.CommentsThreaded.Count;
                for (var i = 1; i <= Math.Min(15, tcCount); i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic tc = targetSheet.CommentsThreaded.Item(i);
                    string addr = Convert.ToString((object?)tc.Parent.Address[false, false]) ?? "?";
                    string text = (Convert.ToString((object?)tc.Text) ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
                    sb.AppendLine($"- ThreadedComment {addr}: {text}");
                }
            }
            catch { }

            try
            {
                int fcCount = (int)targetSheet.UsedRange.FormatConditions.Count;
                if (fcCount > 0) sb.AppendLine($"- Conditional Formatting: {fcCount} quy tắc");
            }
            catch { }

            try
            {
                int hlCount = (int)targetSheet.Hyperlinks.Count;
                if (hlCount > 0) sb.AppendLine($"- Hyperlinks: {hlCount} liên kết");
            }
            catch { }

            try
            {
                int shpCount = (int)targetSheet.Shapes.Count;
                if (shpCount > 0) sb.AppendLine($"- Shapes/Drawings: {shpCount} đối tượng");
            }
            catch { }
        }

        if (wb is not null)
        {
            try
            {
                int nmCount = (int)wb.Names.Count;
                var names = new List<string>();
                for (var i = 1; i <= nmCount && names.Count < 20; i++)
                {
                    ScriptKeepAlive.Pulse();
                    dynamic nm = wb.Names.Item(i);
                    string nName = Convert.ToString((object?)nm.Name) ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(nName) &&
                        !nName.StartsWith("_OfficeAiPin_", StringComparison.OrdinalIgnoreCase) &&
                        !nName.StartsWith("_OfficeAiHL_", StringComparison.OrdinalIgnoreCase))
                    {
                        names.Add($"{nName}={Convert.ToString((object?)nm.RefersTo)}");
                    }
                }

                if (names.Count > 0)
                {
                    sb.AppendLine($"Named Ranges: {string.Join("; ", names)}");
                }
            }
            catch { }
        }

        return sb.ToString().Trim();
    }

    /// <summary>A cell whose VALUE is text starting with '=' (e.g. "=F5-E5"): Excel did not parse it as a formula.</summary>
    private static bool IsFormulaStoredAsText(object? value) =>
        value is string s && s.Length > 1 && s[0] == '=' && (char.IsLetter(s[1]) || s[1] is '(' or '-' or '+' or '$' || char.IsDigit(s[1]));

    private static bool IsEmptyCell(object? val)
    {
        if (val is null || val is DBNull)
        {
            return true;
        }

        return val is string s && string.IsNullOrWhiteSpace(s);
    }

    private static bool IsNumericValue(object? val)
    {
        if (TryGetExcelErrorCode(val) is not null)
        {
            return false;
        }

        return val is double or float or int or long or decimal or short;
    }

    internal static string FormatScalar(object? val)
    {
        if (val is null || val is DBNull)
        {
            return string.Empty;
        }

        var errorCode = TryGetExcelErrorCode(val);
        if (errorCode is not null)
        {
            return errorCode;
        }

        string text;
        if (val is DateTime dt)
        {
            text = dt.TimeOfDay == TimeSpan.Zero
                ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }
        else if (val is decimal m)
        {
            text = m.ToString("G29", CultureInfo.InvariantCulture);
        }
        else if (val is double d)
        {
            text = d.ToString("G15", CultureInfo.InvariantCulture);
        }
        else
        {
            text = Convert.ToString(val, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        return text.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ").Trim();
    }
}
