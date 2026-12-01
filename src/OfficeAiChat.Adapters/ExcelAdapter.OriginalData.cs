using System.Runtime.InteropServices;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters;

/// <summary>
/// User rule: the AI adds new data freely; changing ORIGINAL data needs the user's approval BEFORE it happens.
/// Before a script runs, every sheet holding original data is protected by Excel itself: cells with content are
/// locked, empty cells and areas the AI filled earlier in this chat session stay writable. Any write, format change,
/// clear, insert/delete of rows on original cells then fails inside Excel; deleting, renaming or moving an original
/// sheet (which sheet protection does not stop) is stopped before the call. The run is rolled back and the chat asks
/// the user (<see cref="OriginalDataGate"/>). After the run the protection and the Locked flags are put back.
/// </summary>
public sealed partial class ExcelAdapter
{
    // No password: hashing one costs ~50 ms per sheet each way (measured on 35 sheets), and if Excel dies mid-run
    // the user can still unprotect (Review → Unprotect Sheet). Scripts cannot call Unprotect (validator).

    /// <summary>Sheets the AI created in this chat session (by name: COM identities of sheets change between calls).</summary>
    private readonly HashSet<string> _ownedSheets = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Areas the AI filled on original sheets in this chat session (sheet name → A1 addresses).</summary>
    private readonly Dictionary<string, List<string>> _ownedAreas = new(StringComparer.OrdinalIgnoreCase);

    public void ResetSessionOwnership()
    {
        _ownedSheets.Clear();
        _ownedAreas.Clear();
    }

    /// <param name="Relock">Areas unlocked for this run (outside the original data), locked again afterwards.</param>
    /// <param name="Protected">True when this run protected the sheet (false: the user's own protection, or approved run).</param>
    private sealed record SheetGuard(object Sheet, string Name, IReadOnlyList<string> Relock, bool Protected, UsedRect? UsedBefore);

    private static readonly HashSet<string> SheetLevelActions = new(StringComparer.OrdinalIgnoreCase) { "Delete", "Name", "Move" };

    private static List<string> SheetNames(dynamic wb)
    {
        var names = new List<string>();
        try
        {
            foreach (dynamic ws in wb.Worksheets)
            {
                names.Add(Convert.ToString((object?)ws.Name) ?? string.Empty);
            }
        }
        catch { }

        return names;
    }

    /// <summary>
    /// Protects the original sheets for one script run (nothing when the user's approval is active) and records
    /// their used areas, so the areas the AI fills can be remembered as its own.
    /// </summary>
    private List<SheetGuard> GuardOriginalSheets(dynamic wb)
    {
        var guards = new List<SheetGuard>();
        var granted = OriginalDataGate.IsGranted;
        int count;
        try { count = (int)wb.Worksheets.Count; } catch { return guards; }

        for (var i = 1; i <= count; i++)
        {
            ScriptKeepAlive.Pulse();
            object sheetObj;
            try { sheetObj = wb.Worksheets[i]; } catch { continue; }
            dynamic ws = sheetObj;
            string name = Convert.ToString((object?)ws.Name) ?? string.Empty;
            if (_ownedSheets.Contains(name))
            {
                continue;
            }

            UsedRect? used = null;
            try
            {
                // One COM call for the whole used area (every call costs on a 35-sheet workbook).
                dynamic ur = ws.UsedRange;
                used = ParseUsedAddress(name, Convert.ToString((object?)ur.Address) ?? string.Empty);
                if (used is { Row1: 1, Col1: 1, Row2: 1, Col2: 1 } && ur.Value2 is null && !(bool)ur.HasFormula)
                {
                    // An empty sheet holds no original data: whatever the AI writes there is its own.
                    _ownedSheets.Add(name);
                    continue;
                }
            }
            catch { }

            bool userProtected;
            try { userProtected = (bool)ws.ProtectContents; } catch { userProtected = true; }
            if (granted || userProtected || used is null)
            {
                guards.Add(new SheetGuard(sheetObj, name, [], false, used));
                continue;
            }

            // Cells keep their own Locked flag (locked by default): the original data area stays locked as it is,
            // and only whole rows/columns OUTSIDE it are unlocked so the AI can add new data there. Whole-row/column
            // formats are cheap; changing Locked cell by cell inside a 3-million-cell area took 5 s (measured).
            var relock = new List<string>();
            try
            {
                var outside = new List<string>();
                if (used.Row2 < 1_048_576) outside.Add($"{used.Row2 + 1}:1048576");
                if (used.Row1 > 1) outside.Add($"1:{used.Row1 - 1}");
                if (used.Col2 < 16_384) outside.Add($"{ColumnLetters(used.Col2 + 1)}:XFD");
                if (used.Col1 > 1) outside.Add($"A:{ColumnLetters(used.Col1 - 1)}");
                if (_ownedAreas.TryGetValue(name, out var areas))
                {
                    outside.AddRange(areas);
                }

                // Read every area's flag BEFORE changing any: the areas overlap (rows below × columns right), and once
                // one is unlocked the next reads as mixed (null) and would be skipped (seen: writing right of data blocked).
                var unlock = outside.Where(address => ws.Range[address].Locked is bool locked && locked).ToList();
                foreach (var address in unlock)
                {
                    ws.Range[address].Locked = false;
                    relock.Add(address);
                }

                // DrawingObjects:false keeps adding charts/shapes possible; Contents:true locks the cells.
                ws.Protect(Type.Missing, false, true, false, false);
                guards.Add(new SheetGuard(sheetObj, name, relock, true, used));
            }
            catch
            {
                // Could not guard this sheet: put back what was changed so the user's Locked flags stay as they were.
                try { ws.Unprotect(); } catch { }
                foreach (var address in relock)
                {
                    try { ws.Range[address].Locked = true; } catch { }
                }
            }
        }

        return guards;
    }

    /// <summary>
    /// Script hook (every COM call/assignment): deleting, renaming or moving a guarded original sheet is stopped
    /// before it happens. Only those members cost a COM call.
    /// </summary>
    private static Action<object, string> SheetActionGuard(IReadOnlyList<SheetGuard> guards) => (receiver, member) =>
    {
        if (!SheetLevelActions.Contains(member) || !guards.Any(g => g.Protected))
        {
            return;
        }

        string? sheetName = WorksheetName(receiver);
        if (sheetName is not null && guards.Any(g => g.Protected && string.Equals(g.Name, sheetName, StringComparison.OrdinalIgnoreCase)))
        {
            var action = member.ToLowerInvariant() switch
            {
                "delete" => "xóa sheet",
                "name" => "đổi tên sheet",
                _ => "di chuyển sheet"
            };
            throw new OriginalDataApprovalRequiredException(new OriginalDataFinding("Excel", sheetName, action, null));
        }
    };

    /// <summary>The name when <paramref name="obj"/> is a worksheet (it has ProtectContents), else null.</summary>
    private static string? WorksheetName(object obj)
    {
        try
        {
            dynamic d = obj;
            _ = (bool)d.ProtectContents;
            return Convert.ToString((object?)d.Name);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>The worksheet a range, font, interior, border... belongs to (follows Parent a few levels).</summary>
    private static string? OwningSheetName(object? target)
    {
        for (var level = 0; target is not null && level < 5; level++)
        {
            if (WorksheetName(target) is { } name)
            {
                return name;
            }

            try { target = ((dynamic)target).Parent; } catch { return null; }
        }

        return null;
    }

    /// <summary>Removes the protection added for the run and puts the Locked flags back (idempotent).</summary>
    private static void UnguardSheets(List<SheetGuard>? guards)
    {
        if (guards is null)
        {
            return;
        }

        foreach (var guard in guards.Where(g => g.Protected))
        {
            ScriptKeepAlive.Pulse();
            dynamic ws = guard.Sheet;
            try { ws.Unprotect(); } catch { }
            foreach (var address in guard.Relock)
            {
                try { ws.Range[address].Locked = true; } catch { }
            }
        }

        guards.RemoveAll(g => g.Protected);
    }

    /// <summary>After a successful run: sheets it created and areas it filled on original sheets become the AI's own.</summary>
    private void RememberOwnedData(dynamic wb, IReadOnlyCollection<string> namesBefore, IReadOnlyList<SheetGuard> guards)
    {
        // An original sheet renamed in this (approved) run keeps being original: its CURRENT name is read from the
        // sheet object held since before the run, so the new name is not mistaken for a sheet the AI created.
        var original = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var guard in guards)
        {
            try { original.Add(Convert.ToString((object?)((dynamic)guard.Sheet).Name) ?? guard.Name); } catch { }
        }

        var before = new HashSet<string>(namesBefore, StringComparer.OrdinalIgnoreCase);
        foreach (var name in SheetNames(wb))
        {
            if (!original.Contains(name) && !before.Contains(name))
            {
                _ownedSheets.Add(name);
            }
        }

        foreach (var guard in guards)
        {
            if (guard.UsedBefore is not { } pre)
            {
                continue;
            }

            try
            {
                dynamic ws = guard.Sheet;
                dynamic ur = ws.UsedRange;
                int r1 = (int)ur.Row, c1 = (int)ur.Column;
                int r2 = r1 + (int)ur.Rows.Count - 1, c2 = c1 + (int)ur.Columns.Count - 1;
                var grown = new List<string>();
                if (r2 > pre.Row2)
                {
                    grown.Add(A1(pre.Row2 + 1, Math.Min(c1, pre.Col1), r2, Math.Max(c2, pre.Col2)));
                }

                if (c2 > pre.Col2)
                {
                    grown.Add(A1(Math.Min(r1, pre.Row1), pre.Col2 + 1, pre.Row2, c2));
                }

                if (grown.Count > 0)
                {
                    if (!_ownedAreas.TryGetValue(guard.Name, out var list))
                    {
                        _ownedAreas[guard.Name] = list = [];
                    }

                    list.AddRange(grown);
                }
            }
            catch { }
        }
    }

    /// <summary>"$A$1:$O$200001" or "$B$3" → rectangle; null when it cannot be read.</summary>
    private static UsedRect? ParseUsedAddress(string sheetName, string address)
    {
        var m = System.Text.RegularExpressions.Regex.Match(address, @"^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$");
        if (!m.Success)
        {
            return null;
        }

        static int Col(string letters) => letters.Aggregate(0, (n, ch) => n * 26 + (ch - 'A' + 1));
        int r1 = int.Parse(m.Groups[2].Value), c1 = Col(m.Groups[1].Value);
        return m.Groups[3].Success
            ? new UsedRect(sheetName, r1, c1, int.Parse(m.Groups[4].Value), Col(m.Groups[3].Value))
            : new UsedRect(sheetName, r1, c1, r1, c1);
    }

    private static string A1(int row1, int col1, int row2, int col2) =>
        $"{ColumnLetters(col1)}{row1}:{ColumnLetters(col2)}{row2}";

    private static string ColumnLetters(int col)
    {
        var s = string.Empty;
        for (; col > 0; col = (col - 1) / 26)
        {
            s = (char)('A' + (col - 1) % 26) + s;
        }

        return s;
    }

    /// <summary>
    /// True when a failed run stopped on the original-data guard (a sheet action stopped beforehand, or a COM error on
    /// a cell of a sheet this run protected — not the user's own protection), and records what to ask the user.
    /// </summary>
    private static bool TryRecordOriginalDataHit(IReadOnlyList<SheetGuard> guards, Exception ex, object? lastTarget, string failure)
    {
        var line = failure.Split(" → ")[0];
        for (var e = ex; e is not null; e = e.InnerException)
        {
            if (e is OriginalDataApprovalRequiredException stop)
            {
                OriginalDataGate.SetPending(stop.Finding with { Detail = line });
                return true;
            }
        }

        if ((ex.InnerException ?? ex) is not COMException)
        {
            return false;
        }

        var sheet = OwningSheetName(lastTarget);
        var guard = guards.FirstOrDefault(g => g.Protected && string.Equals(g.Name, sheet, StringComparison.OrdinalIgnoreCase));
        if (guard is null)
        {
            return false;
        }

        OriginalDataGate.SetPending(new OriginalDataFinding("Excel", guard.Name, "sửa dữ liệu hoặc định dạng gốc", line));
        return true;
    }
}
