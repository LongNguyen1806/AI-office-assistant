using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters;

public sealed partial class PowerPointAdapter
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

        return Task.FromResult(InvokeOnBoundDocument(ScriptKeepAlive.GuardUserInput(() =>
        {
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            string? fingerprintBefore = null;
            int? savedBefore = null;     // the presentation's own Saved flag before the script (-1 / 0)
            var changeFlagArmed = false; // Saved was set to "clean" so an edit by the script flips it
            try
            {
                ClearLastHighlightInternal();
                try { _pptApp.StartNewUndoEntry(); } catch { }

                dynamic pres = Pres();

                // Did the script change anything (decides whether a failed script is undone)? One flag instead of a
                // fingerprint of every shape on every slide (~23,000 COM calls on 300 slides, ~9 s, rule R3): mark
                // the presentation clean, any edit marks it dirty again. The user's own flag is restored afterwards.
                try
                {
                    savedBefore = Convert.ToInt32((object)pres.Saved);
                    pres.Saved = -1;
                    changeFlagArmed = Convert.ToInt32((object)pres.Saved) != 0;
                }
                catch
                {
                    changeFlagArmed = false;
                }

                if (!changeFlagArmed)
                {
                    fingerprintBefore = ComputeFingerprint(pres);
                }
                dynamic? targetRange = null;

                if (!string.IsNullOrEmpty(pinId) && _pins.TryGetValue(pinId, out var target))
                {
                    dynamic slide = pres.Slides.FindBySlideID(target.SlideId);
                    dynamic shape = slide.Shapes[target.ShapeName];
                    targetRange = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                }

                object selObj;
                try
                {
                    selObj = Win().Selection;
                }
                catch
                {
                    if (targetRange is null)
                    {
                        return new ScriptExecutionResult(false, "Không có vùng chọn hợp lệ trong PowerPoint.");
                    }

                    selObj = targetRange;
                }

                targetRange ??= selObj;

                void HighlightFn(object target)
                {
                    try { TryHighlightTextRange(target); } catch { }
                }

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = HighlightFn,
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    ppt = new PowerPointScriptToolkit((object)_pptApp, (object)pres, _boundWindow, isReadOnly: false),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals);
                _undoStack.Push(new PptUndo(true, 0, string.Empty, 0, 0, string.Empty));

                if (!string.IsNullOrEmpty(pinId))
                {
                    _pins.Remove(pinId);
                }

                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
                return new ScriptExecutionResult(true, null, string.IsNullOrEmpty(output) ? null : output);
            }
            catch (Exception ex)
            {
                // Roll back a half-applied script, but only if it actually changed something -
                // otherwise PowerPoint's Undo would revert the user's own previous action.
                try
                {
                    var changed = changeFlagArmed
                        ? Convert.ToInt32((object)Pres().Saved) == 0
                        : fingerprintBefore is not null && ComputeFingerprint(Pres()) != fingerprintBefore;
                    if (changed)
                    {
                        RunNativeUndo();
                    }
                }
                catch { }

                return new ScriptExecutionResult(false, OfficeScriptRunner.DescribeFailure(ex, csharpCode));
            }
            finally
            {
                // Give the user's "unsaved changes" state back: it was dirty before, so it stays dirty.
                if (changeFlagArmed && savedBefore == 0)
                {
                    try { Pres().Saved = 0; } catch { }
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

        return Task.FromResult(InvokeOnBoundDocument(ScriptKeepAlive.GuardUserInput(() =>
        {
            if (TryGetWindow() is null)
            {
                return new ScriptExecutionResult(false, "Chưa có bài trình chiếu PowerPoint nào đang mở.");
            }

            try
            {
                dynamic pres = Pres();
                dynamic? targetRange = null;

                if (!string.IsNullOrEmpty(pinId) && _pins.TryGetValue(pinId, out var target))
                {
                    dynamic slide = pres.Slides.FindBySlideID(target.SlideId);
                    dynamic shape = slide.Shapes[target.ShapeName];
                    targetRange = shape.TextFrame.TextRange.Characters(target.Start, target.Length);
                }

                object selObj;
                try
                {
                    selObj = Win().Selection;
                }
                catch
                {
                    if (targetRange is null)
                    {
                        return new ScriptExecutionResult(false, "Không có vùng chọn hợp lệ trong PowerPoint.");
                    }

                    selObj = targetRange;
                }

                targetRange ??= selObj;

                var printLog = new StringBuilder();
                var globals = new OfficeScriptGlobals
                {
                    LinkedFolder = LinkedFolder,
                    SandboxFolder = SandboxOutputFolder,
                    app = _pptApp,
                    doc = pres,
                    selection = selObj,
                    targetRange = targetRange!,
                    Highlight = _ => { },
                    Print = obj => printLog.AppendLine(Convert.ToString(obj)),
                    ppt = new PowerPointScriptToolkit((object)_pptApp, (object)pres, _boundWindow, isReadOnly: true),
                    args = OfficeScriptGlobals.NormalizeArgs(args)
                };

                var retVal = OfficeScriptRunner.ExecuteCompiled(script, globals, OfficeScriptRunner.QueryTimeBudget);
                var output = OfficeScriptRunner.FormatOutput(printLog, retVal);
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
}
