using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Scripting;

namespace OfficeAiChat.Adapters;

public sealed partial class ExcelAdapter
{
    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeScriptAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeScriptAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(ScriptKeepAlive.GuardUserInput(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = wbOrNull;
            var scriptUndoAreas = new List<UndoAreaSnapshot>();
            var snapshottedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var undoSkippedSheets = new List<string>();
            var totalClock = System.Diagnostics.Stopwatch.StartNew();
            var existingSheetIds = CaptureWorksheetIdentities(wb);
            var existingChartIds = CaptureChartIdentities(wb);
            var msIdentities = totalClock.ElapsedMilliseconds;
            List<FormatSnapshot>? formatSnapshots = null;
            IReadOnlyList<UsedRect>? preUsed = null;
            List<SheetGuard>? guards = null;
            OfficeScriptGlobals? globalsRef = null;
            IReadOnlyCollection<string> namesBefore = [];
            bool restoreSaved = false;
            bool savedBefore = false;
            try { savedBefore = (bool)((dynamic)wb).Saved; } catch { }

            bool origScreenUpdating = true;
            bool origEnableEvents = true;
            int origCalculation = -4105; // xlCalculationAutomatic
            try { origScreenUpdating = (bool)_excelApp.ScreenUpdating; } catch { }
            try { origEnableEvents = (bool)_excelApp.EnableEvents; } catch { }
            try { origCalculation = (int)_excelApp.Calculation; } catch { }

            try
            {
                var fixedClock = System.Diagnostics.Stopwatch.StartNew();
                var (sheetName, address, targetRange, isRangeTarget) = ResolveTargetRange(wb, pinId);
                ClearLastHighlightInternal();
                var msPrepare = fixedClock.ElapsedMilliseconds;
                TryCreateSafeBackup(wb);
                var msBackup = fixedClock.ElapsedMilliseconds;

                // Full pre-script snapshot of used cells (within budget) so Undo also restores cells the script
                // wrote directly through COM, not only the target range and xl.* writes.
                preUsed = CaptureFullWorkbookSnapshot(wb, sheetName, scriptUndoAreas, snapshottedKeys, undoSkippedSheets);
                var msSnapshot = fixedClock.ElapsedMilliseconds;

                // Excel clears its own Ctrl+Z stack after any add-in edit, so also keep a full copy (incl. formats).
                formatSnapshots = CaptureFormatSnapshots(wb, preUsed, sheetName);
                var msFormats = fixedClock.ElapsedMilliseconds;
                OfficeAiChat.Core.Performance.PerfLog.Record("ScriptPrepare", "Excel", msFormats, 500, counts: new Dictionary<string, long>
                {
                    ["msPrepare"] = msPrepare,
                    ["msBackup"] = msBackup - msPrepare,
                    ["msSnapshot"] = msSnapshot - msBackup,
                    ["msFormats"] = msFormats - msSnapshot,
                    ["snapshotCells"] = scriptUndoAreas.Sum(a => (long)a.Rows * a.Cols),
                });

                if (isRangeTarget)
                {
                    TryCollectUndoAreas(sheetName, address, targetRange, snapshottedKeys, scriptUndoAreas);
                }

                // Original data may only change with the user's approval: Excel itself stops the script there.
                var guardClock = System.Diagnostics.Stopwatch.StartNew();
                namesBefore = SheetNames(wb);
                guards = GuardOriginalSheets(wb);
                OfficeAiChat.Core.Performance.PerfLog.Record("OriginalGuard", "Excel", guardClock.ElapsedMilliseconds, 200, counts: new Dictionary<string, long>
                {
                    ["sheets"] = guards.Count(g => g.Protected),
                });

                // Our own preparation (backup, snapshots, protection) must not leave a saved workbook "unsaved".
                if (savedBefore)
                {
                    try { ((dynamic)wb).Saved = true; } catch { }
                }

                var printLog = new StringBuilder();

                void HighlightFn(object target)
                {
                    ApplySoftYellowHighlight(wb, target, sheetName, address);
                }

                void OnBeforeRangeWrite(object targetRangeObj)
                {
                    if (globalsRef is not null)
                    {
                        globalsRef.__ai_guard.LastTarget = targetRangeObj; // xl.* writes are traced like script writes
                    }

                    try
                    {
                        dynamic rng = targetRangeObj;
                        string wSheet = Convert.ToString((object?)rng.Worksheet.Name) ?? sheetName;
                        string wAddr = Convert.ToString((object?)rng.Address[false, false]) ?? string.Empty;
                        TryCollectUndoAreas(wSheet, wAddr, rng, snapshottedKeys, scriptUndoAreas);
                    }
                    catch { }
                }

                object selectionObj;
                try
                {
                    selectionObj = GetSelection();
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, OnBeforeRangeWrite, workbook: wb),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };
                globalsRef = globals;
                globals.__ai_guard.BeforeComAction = SheetActionGuard(guards);

                var msBeforeRun = totalClock.ElapsedMilliseconds;
                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
                var msAfterRun = totalClock.ElapsedMilliseconds;

                bool scriptChanged = true;
                try { scriptChanged = !(bool)((dynamic)wb).Saved; } catch { }
                var ranGuards = guards.ToList();
                UnguardSheets(guards);
                RememberOwnedData(wb, namesBefore, ranGuards);

                var postUsed = preUsed is null ? null : CaptureUsedRects(wb, preUsed.Select(p => p.SheetName));
                PushUndo(new UndoSnapshot(
                    wb,
                    scriptUndoAreas,
                    existingSheetIds,
                    existingChartIds,
                    preUsed,
                    postUsed,
                    formatSnapshots));
                RegisterFormatSnapshot(formatSnapshots);
                OfficeAiChat.Core.Performance.PerfLog.Record("ScriptRun", "Excel", totalClock.ElapsedMilliseconds, 700, counts: new Dictionary<string, long>
                {
                    ["msIdentities"] = msIdentities,
                    ["msPrepareTotal"] = msBeforeRun - msIdentities,
                    ["msScript"] = msAfterRun - msBeforeRun,
                    ["msAfter"] = totalClock.ElapsedMilliseconds - msAfterRun,
                });

                if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.Remove(pinId, out var usedPin))
                {
                    TryDeletePinName(usedPin);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                if (undoSkippedSheets.Count > 0)
                {
                    // Tell the agent (and through it the user) that Undo cannot fully restore these sheets.
                    var warning = $"⚠ Hoàn tác không khôi phục được toàn bộ các sheet quá lớn: {string.Join(", ", undoSkippedSheets)}. " +
                                  "Chỉ vùng script ghi qua xl.* và vùng ghim được lưu để hoàn tác; bản sao lưu file nằm trong %LOCALAPPDATA%\\OfficeAiChat\\backups.";
                    output = string.IsNullOrEmpty(output) ? warning : output + "\n" + warning;
                }

                restoreSaved = savedBefore && !scriptChanged;

                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                // Protection off first: the rollback below writes to the original cells.
                var ranGuards = guards?.ToList() ?? [];
                UnguardSheets(guards);

                // Roll back exactly like Undo: first clear cells the script wrote outside the old used ranges.
                if (preUsed is not null)
                {
                    try
                    {
                        var postUsedOnFailure = CaptureUsedRects(wb, preUsed.Select(p => p.SheetName));
                        ClearGrownAreas(wb, preUsed, postUsedOnFailure);
                    }
                    catch { }
                }

                if (formatSnapshots is not null)
                {
                    RestoreFormatSnapshots(wb, formatSnapshots);
                    DeleteFormatSheets(formatSnapshots);
                }

                RollbackCreatedCharts(wb, existingChartIds);
                RollbackCreatedWorksheets(wb, existingSheetIds);
                if (scriptUndoAreas.Count > 0)
                {
                    try { RestoreUndoAreas(wb, scriptUndoAreas); } catch { }
                }

                restoreSaved = savedBefore; // rolled back: the workbook is as it was

                var inner = ex.InnerException ?? ex;
                var failure = OfficeScriptRunner.DescribeFailure(ex, csharpCode);
                if (TryRecordOriginalDataHit(ranGuards, ex, globalsRef?.__ai_guard.LastTarget, failure))
                {
                    return new ScriptExecutionResult(false,
                        $"Cần người dùng duyệt: script sửa vào dữ liệu gốc ({failure}). Tài liệu chưa bị thay đổi.");
                }

                if (IsActiveSheetProtected(wb))
                {
                    return new ScriptExecutionResult(false, $"Sheet đang được khóa bảo vệ (Protect Sheet), không thể chỉnh sửa: {inner.Message}");
                }

                return new ScriptExecutionResult(false, failure);
            }
            finally
            {
                UnguardSheets(guards);
                try { _excelApp.ScreenUpdating = origScreenUpdating; } catch { }
                try { _excelApp.EnableEvents = origEnableEvents; } catch { }
                try { _excelApp.Calculation = origCalculation; } catch { }

                // Last: restoring Calculation etc. marks the workbook dirty; a run that changed nothing leaves it saved.
                if (restoreSaved)
                {
                    try { ((dynamic)wb).Saved = true; } catch { }
                }
            }
        })));
    }

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(string csharpCode, string? pinId = null) =>
        ExecuteOfficeQueryAsync(csharpCode, pinId, args: null);

    public Task<ScriptExecutionResult> ExecuteOfficeQueryAsync(
        string csharpCode,
        string? pinId,
        IReadOnlyDictionary<string, object?>? args)
    {
        var (script, compileError) = OfficeScriptRunner.ValidateAndCompile(csharpCode, readOnlyQuery: true);
        if (script is null)
        {
            return Task.FromResult(new ScriptExecutionResult(false, compileError));
        }

        return Task.FromResult(InvokeOnUi(ScriptKeepAlive.GuardUserInput(() =>
        {
            var wbOrNull = TryGetWorkbook();
            if (wbOrNull is null)
            {
                return new ScriptExecutionResult(false, "Chưa có Workbook Excel nào đang mở.");
            }

            object wb = wbOrNull;
            try
            {
                var (_, _, targetRange, _) = ResolveTargetRange(wb, pinId);
                var printLog = new StringBuilder();

                object selectionObj;
                try
                {
                    selectionObj = GetSelection();
                }
                catch
                {
                    selectionObj = targetRange;
                }

                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _excelApp,
                    doc = wb,
                    selection = selectionObj,
                    targetRange = targetRange,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    xl = new ExcelScriptToolkit((object)_excelApp, isReadOnly: true, workbook: wb),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals, OfficeScriptRunner.QueryTimeBudget);
                var output = OfficeScriptRunner.FormatOutput(printLog, retVal, OfficeScriptRunner.DefaultQueryMaxOutputLength);
                return new ScriptExecutionResult(
                    true,
                    null,
                    string.IsNullOrEmpty(output) ? "(Script truy vấn hoàn tất nhưng không trả về nội dung nào.)" : output);
            }
            catch (Exception ex)
            {
                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
        })));
    }

    private (string SheetName, string Address, dynamic TargetRange, bool IsRangeTarget) ResolveTargetRange(object workbookObj, string? pinId)
    {
        dynamic wb = workbookObj;
        if (!string.IsNullOrEmpty(pinId) && _pinnedRanges.TryGetValue(pinId, out var target)
            && ResolvePinnedRange(target) is { } live)
        {
            return (live.SheetName, live.Address, live.Range, true);
        }

        dynamic activeSheet = GetActiveSheet(wb);
        string activeSheetName = Convert.ToString((object?)activeSheet.Name) ?? "Sheet1";
        try
        {
            dynamic sel = GetSelection();
            string addr = Convert.ToString((object?)sel.Address[false, false]) ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(addr))
            {
                return (activeSheetName, addr, sel, true);
            }
        }
        catch
        {
            // Selection may be a Chart or Shape rather than a cell Range.
        }

        dynamic fallback = activeSheet.UsedRange;
        string fallbackAddr = "A1";
        try { fallbackAddr = Convert.ToString((object?)fallback.Address[false, false]) ?? "A1"; } catch { }
        return (activeSheetName, fallbackAddr, fallback, false);
    }

    private static nint GetComIdentity(object comObj)
    {
        var ptr = Marshal.GetIUnknownForObject(comObj);
        Marshal.Release(ptr);
        return ptr;
    }

    private static HashSet<nint> CaptureWorksheetIdentities(dynamic wb)
    {
        var ids = new HashSet<nint>();
        try
        {
            int count = (int)wb.Worksheets.Count;
            for (var i = 1; i <= count; i++)
            {
                ScriptKeepAlive.Pulse();
                ids.Add(GetComIdentity((object)wb.Worksheets[i]));
            }
        }
        catch { }

        return ids;
    }

    private static HashSet<nint> CaptureChartIdentities(dynamic wb)
    {
        var ids = new HashSet<nint>();
        try
        {
            int wsCount = (int)wb.Worksheets.Count;
            for (var s = 1; s <= wsCount; s++)
            {
                ScriptKeepAlive.Pulse();
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int cCount = (int)charts.Count;
                    for (var c = 1; c <= cCount; c++)
                    {
                        ScriptKeepAlive.Pulse();
                        ids.Add(GetComIdentity((object)ws.ChartObjects(c)));
                    }
                }
                catch { }
            }
        }
        catch { }

        return ids;
    }

    private static void RollbackCreatedCharts(dynamic wb, HashSet<nint> existingChartIds)
    {
        if (existingChartIds.Count == 0)
        {
            return;
        }

        try
        {
            int wsCount = (int)wb.Worksheets.Count;
            for (var s = 1; s <= wsCount; s++)
            {
                ScriptKeepAlive.Pulse();
                dynamic ws = wb.Worksheets[s];
                try
                {
                    dynamic charts = ws.ChartObjects();
                    int count = (int)charts.Count;
                    for (var c = count; c >= 1; c--)
                    {
                        ScriptKeepAlive.Pulse();
                        dynamic co = ws.ChartObjects(c);
                        if (!existingChartIds.Contains(GetComIdentity((object)co)))
                        {
                            co.Delete();
                        }
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private void RollbackCreatedWorksheets(dynamic wb, HashSet<nint> existingSheetIds)
    {
        if (existingSheetIds.Count == 0)
        {
            return;
        }

        bool origAlerts = true;
        try
        {
            origAlerts = (bool)_excelApp.DisplayAlerts;
            _excelApp.DisplayAlerts = false;
            int count = (int)wb.Worksheets.Count;
            for (var s = count; s >= 1; s--)
            {
                ScriptKeepAlive.Pulse();
                if ((int)wb.Worksheets.Count <= 1)
                {
                    break;
                }

                dynamic ws = wb.Worksheets[s];
                if (!existingSheetIds.Contains(GetComIdentity((object)ws)))
                {
                    ws.Delete();
                }
            }
        }
        catch { }
        finally
        {
            try { _excelApp.DisplayAlerts = origAlerts; } catch { }
        }
    }

    private static bool IsActiveSheetProtected(dynamic wb)
    {
        try
        {
            return (bool)wb.ActiveSheet.ProtectContents;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>Above this size a workbook with unsaved changes is backed up from its last saved file (no SaveCopyAs).</summary>
    private const long SaveCopyAsMaxBytes = 3L * 1024 * 1024;

    private static void TryCreateSafeBackup(dynamic wb)
    {
        try
        {
            string? fullName = Convert.ToString((object?)wb.FullName);
            string? path = Convert.ToString((object?)wb.Path);
            if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(fullName) || !File.Exists(fullName))
            {
                return;
            }

            var info = new FileInfo(fullName);
            if (info.Length > 50L * 1024 * 1024)
            {
                return;
            }

            // SaveCopyAs blocks the Office UI thread; one backup per workbook every few minutes is enough.
            lock (LastBackupUtc)
            {
                if (LastBackupUtc.TryGetValue(fullName, out var last) && DateTime.UtcNow - last < BackupInterval)
                {
                    return;
                }

                LastBackupUtc[fullName] = DateTime.UtcNow;
            }

            var backupDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAiChat",
                "backups");
            Directory.CreateDirectory(backupDir);

            var ext = Path.GetExtension(fullName);
            var stem = Path.GetFileNameWithoutExtension(fullName);
            // Same-named workbooks in different folders get their own rotation (hash of the full path).
            var pathTag = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                System.Text.Encoding.UTF8.GetBytes(fullName.ToLowerInvariant())))[..8];
            var backupPath = Path.Combine(backupDir, $"{stem}_{pathTag}_{DateTime.Now:yyyyMMdd_HHmmss_fff}{ext}");
            bool saved = true;
            try { saved = (bool)wb.Saved; } catch { }

            void PruneOld()
            {
                var oldBackups = new DirectoryInfo(backupDir)
                    .GetFiles($"{stem}_{pathTag}_*{ext}")
                    .OrderByDescending(f => f.CreationTimeUtc)
                    .Skip(5)
                    .ToList();
                foreach (var oldFile in oldBackups)
                {
                    try { oldFile.Delete(); } catch { }
                }
            }

            if (saved || info.Length > SaveCopyAsMaxBytes)
            {
                // No unsaved changes: the file on disk IS the workbook, so copy it on a background thread — Office is
                // not blocked at all (SaveCopyAs took ~2 s on a 24 MB workbook, rule R3). With unsaved changes in a
                // large workbook the last saved file is copied instead (the undo snapshot covers the script's edits).
                _ = Task.Run(() =>
                {
                    try
                    {
                        using (var src = new FileStream(fullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                        using (var dst = new FileStream(backupPath, FileMode.CreateNew, FileAccess.Write))
                        {
                            src.CopyTo(dst);
                        }

                        PruneOld();
                    }
                    catch
                    {
                    }
                });
                return;
            }

            wb.SaveCopyAs(backupPath); // unsaved changes in a small workbook: the copy includes them
            PruneOld();
        }
        catch
        {
            // Never block script execution if backup directory is unavailable.
        }
    }
}
