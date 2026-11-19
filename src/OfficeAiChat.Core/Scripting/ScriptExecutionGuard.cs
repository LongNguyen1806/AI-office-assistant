using System.Diagnostics;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Time and recursion budget for AI-generated scripts that run synchronously on the Office STA UI thread.
/// <see cref="ScriptGuardRewriter"/> injects calls to <see cref="Tick"/> into every loop and
/// <see cref="Enter"/>/<see cref="Exit"/> around local functions and block lambdas,
/// so a runaway script throws instead of freezing Word/Excel/PowerPoint.
/// </summary>
public sealed class ScriptExecutionGuard
{
    /// <summary>Name of the global the rewritten script uses to reach this guard.</summary>
    public const string GlobalName = "__ai_guard";

    public const int DefaultMaxDepth = 200;

    private long _deadlineTimestamp;
    private int _depth;
    private TimeSpan _budget;

    public int MaxDepth { get; init; } = DefaultMaxDepth;

    public void Start(TimeSpan budget)
    {
        _budget = budget;
        _depth = 0;
        _deadlineTimestamp = budget > TimeSpan.Zero
            ? Stopwatch.GetTimestamp() + (long)(budget.TotalSeconds * Stopwatch.Frequency)
            : 0;
    }

    public void Tick()
    {
        if (_deadlineTimestamp != 0 && Stopwatch.GetTimestamp() > _deadlineTimestamp)
        {
            throw new TimeoutException(
                $"Script chạy quá {(int)_budget.TotalSeconds}s nên đã bị dừng để tránh treo Office. " +
                "Hãy dùng thao tác theo khối (đọc/ghi mảng 2D, xl.ReadValues/WriteValues) thay vì lặp từng ô.");
        }
    }

    public void Enter()
    {
        Tick();
        if (++_depth > MaxDepth)
        {
            _depth = 0;
            throw new InsufficientExecutionStackException(
                $"Script đệ quy quá sâu (> {MaxDepth} cấp) nên đã bị dừng để tránh làm sập Office.");
        }
    }

    public void Exit()
    {
        if (_depth > 0)
        {
            _depth--;
        }
    }

    /// <summary>
    /// Runtime check injected around every value written to / passed into an Office COM object, so a formula
    /// assembled at run time (e.g. "=WEB" + "SERVICE(...)") is caught before Office ever sees it.
    /// </summary>
    public T Check<T>(T value)
    {
        CheckValue(value, 0);
        return value;
    }

    private static void CheckValue(object? value, int depth)
    {
        switch (value)
        {
            case string text when OfficeScriptSecurityValidator.ContainsDangerousFormula(text):
                throw new InvalidOperationException(
                    "Giá trị chứa công thức/field truy cập bên ngoài tài liệu (WEBSERVICE, IMAGE, RTD, CALL, DDE, INCLUDETEXT...) bị chặn vì lý do an toàn.");
            case Array array when depth == 0:
                foreach (var item in array)
                {
                    CheckValue(item, depth + 1);
                }

                break;
        }
    }
}
