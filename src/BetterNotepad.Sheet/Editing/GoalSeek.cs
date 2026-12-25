using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Why goal seeking cannot begin with two cells.</summary>
public enum GoalSeekProblem : byte
{
    None,
    /// <summary>The cell to set holds no formula: nothing else can change it.</summary>
    NoFormula,
    /// <summary>The cell to change holds a formula, or shows the result of one that spills.</summary>
    ChangesFormula,
    /// <summary>The cell to change holds a text or another value that is no number.</summary>
    ChangesText,
    /// <summary>The cell to change is locked on a protected sheet.</summary>
    Protected,
    /// <summary>The cell to change belongs to a pivot table.</summary>
    Pivot,
}

/// <summary>Where a search is: how many numbers were tried, the last one and what the formula gave (NaN = an error or no number).</summary>
public readonly record struct GoalSeekProgress(int Tries, double Input, double Result);

/// <summary>What came out: the number that brings the formula nearest to the goal.</summary>
/// <param name="Reached">Near enough by the workbook's limits.</param>
/// <param name="Depends">false = the formula gave the same value whatever stood in the cell.</param>
public sealed record GoalSeekResult(double Input, double Value, bool Reached, bool Depends, int Tries);

/// <summary>
/// "What must stand here so that the formula there gives 1000?" The search computes on another thread with a layer of its own over the
/// workbook (<see cref="WhatIfSource"/>): the window stays alive and nothing in the workbook changes. An edit of the workbook ends it.
/// </summary>
public sealed class GoalSeek
{
    private readonly CancellationTokenSource _cancel = new();
    private readonly Lock _gate = new();
    private TaskCompletionSource _open = Opened();
    private int _steps;
    private bool _paused;

    private GoalSeek() { }

    /// <summary>The result; null = it was stopped.</summary>
    public Task<GoalSeekResult?> Task { get; private set; } = null!;

    /// <summary>The nearest so far, also after stopping; null before the first try.</summary>
    public GoalSeekProgress? Best { get; private set; }

    public bool IsPaused
    {
        get
        {
            lock (_gate) return _paused;
        }
    }

    internal static GoalSeek Start(Workbook book, (int Sheet, CellRef Cell) set, double goal, (int Sheet, CellRef Cell) by, Action<GoalSeekProgress>? progress)
    {
        var seek = new GoalSeek();
        book.Seeking = seek;
        // a thread of its own: it may wait for a long time while it is paused, and a busy pool would let it begin late
        seek.Task = System.Threading.Tasks.Task.Factory.StartNew(() =>
        {
            try
            {
                return seek.Search(book, set, goal, by, progress);
            }
            catch (OperationCanceledException)
            {
                return null;
            }
            finally
            {
                if (book.Seeking == seek) book.Seeking = null;
            }
        }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        return seek;
    }

    private GoalSeekResult Search(Workbook book, (int Sheet, CellRef Cell) set, double goal, (int Sheet, CellRef Cell) by, Action<GoalSeekProgress>? progress)
    {
        var cancel = _cancel.Token;
        var source = new WhatIfSource(book);
        var engine = EngineRecalculator.EngineFor(source, book);
        var start = source.Value(by.Sheet, by.Cell.Row, by.Cell.Column) is { Kind: ValueKind.Number } v ? v.Number : 0;
        var tries = 0;
        var off = double.PositiveInfinity;
        var limits = book.SeekLimits;
        // one round of Excel's takes several computations as well
        var search = new RootSearch(Try, goal, limits.MaxChange, 4 * Math.Clamp(limits.MaxCount, 1, 32767));
        search.Run(start);
        return new GoalSeekResult(search.Best, search.BestValue, search.IsReached, !search.IsConstant, tries);

        double Try(double x)
        {
            Wait(cancel);
            source.Set(by.Sheet, by.Cell.Row, by.Cell.Column, CellValue.Of(x));
            engine.CellChanged(by.Sheet, by.Cell.Row, by.Cell.Column);
            var y = engine.Compute(set.Sheet, set.Cell.Row, set.Cell.Column, cancel) is { Kind: ValueKind.Number } r ? r.Number : double.NaN;
            var now = new GoalSeekProgress(++tries, x, y);
            if (Best is null || Math.Abs(y - goal) < off)
            {
                Best = now;
                if (!double.IsNaN(y)) off = Math.Abs(y - goal);
            }
            progress?.Invoke(now);
            return y;
        }
    }

    private static TaskCompletionSource Opened()
    {
        var t = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        t.SetResult();
        return t;
    }

    private void Wait(CancellationToken cancel)
    {
        cancel.ThrowIfCancellationRequested();
        while (true)
        {
            TaskCompletionSource open;
            lock (_gate)
            {
                if (!_paused) return;
                if (_steps > 0)
                {
                    _steps--;
                    return;
                }
                open = _open;
            }
            open.Task.Wait(cancel);
        }
    }

    public void Pause()
    {
        lock (_gate)
        {
            if (_paused) return;
            _paused = true;
            _open = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        }
    }

    public void Resume()
    {
        lock (_gate)
        {
            if (!_paused) return;
            _paused = false;
            _steps = 0;
            _open.SetResult();
        }
    }

    /// <summary>One more number while it is paused.</summary>
    public void Step()
    {
        lock (_gate)
        {
            if (!_paused) return;
            _steps++;
            var waiting = _open;
            _open = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            waiting.SetResult();
        }
    }

    /// <summary>Gives up; <see cref="Task"/> ends with null.</summary>
    public void Stop() => _cancel.Cancel();

    /// <summary>The workbook is about to change: stops and waits until nothing reads it any more.</summary>
    internal void Abandon()
    {
        Stop();
        System.Threading.Tasks.Task.WaitAny(Task);
    }
}

/// <summary>A change on approval: it is in the workbook as the last step, and is either kept or taken back as if it had never been.</summary>
public sealed class TrialEdit
{
    private readonly WorkbookEditor _editor;
    private readonly object _state;
    private readonly UndoStep[] _undone;

    internal TrialEdit(WorkbookEditor editor, UndoStep[] undone) => (_editor, _state, _undone) = (editor, editor.SavePoint, undone);

    /// <summary>False when something else was edited since: then there is nothing left to take back.</summary>
    public bool IsLast => _editor.SavePoint == _state;

    public void TakeBack()
    {
        if (IsLast) _editor.TakeBack(_undone);
    }
}

/// <summary>Goal seeking.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>Whether a goal can be sought with these two cells.</summary>
    public GoalSeekProblem CheckGoal(Worksheet set, CellRef setCell, Worksheet by, CellRef byCell)
    {
        set.WaitLoaded();
        by.WaitLoaded();
        (setCell, byCell) = (Whole(set, setCell), Whole(by, byCell));
        if (!set.HasFormula(setCell.Row, setCell.Column)) return GoalSeekProblem.NoFormula;
        if (by.HasFormula(byCell.Row, byCell.Column) || by.ArrayAt(byCell.Row, byCell.Column) is not null) return GoalSeekProblem.ChangesFormula;
        if (by.Pivots.IndexOf(p => p.Range.Contains(byCell.Row, byCell.Column)) >= 0) return GoalSeekProblem.Pivot;
        if (by.Protection is { Enabled: true } && by.Style(byCell.Row, byCell.Column).Locked) return GoalSeekProblem.Protected;
        return by.Value(byCell.Row, byCell.Column).Kind is ValueKind.Empty or ValueKind.Number ? GoalSeekProblem.None : GoalSeekProblem.ChangesText;
    }

    /// <summary>
    /// Starts to look for the number in one cell that makes the formula of another give <paramref name="goal"/>. The workbook stays as it
    /// is; <see cref="TryValue"/> puts the result in. <paramref name="progress"/> is called on the thread that computes.
    /// </summary>
    public GoalSeek SeekGoal(Worksheet set, CellRef setCell, double goal, Worksheet by, CellRef byCell, Action<GoalSeekProgress>? progress = null)
    {
        if (CheckGoal(set, setCell, by, byCell) != GoalSeekProblem.None) throw new SheetEditException(EditError.NothingToDo);
        _book.HoldStill();
        foreach (var s in _book.Sheets) s.WaitLoaded();
        return GoalSeek.Start(_book, (set.Index, Whole(set, setCell)), goal, (by.Index, Whole(by, byCell)), progress);
    }

    private static CellRef Whole(Worksheet s, CellRef c) => s.MergeAt(c.Row, c.Column)?.TopLeft ?? c;

    /// <summary>Puts a number into a cell to look at what follows; the result can take it back.</summary>
    public TrialEdit TryValue(Worksheet s, CellRef cell, double value, string action)
    {
        var undone = _undone.ToArray();
        cell = Whole(s, cell);
        Edit(action, s, () =>
        {
            LeaveArray(s, new CellRange(cell));
            Put(s, cell.Row, CellOf(s, cell.Column, CellAt(s, cell.Row, cell.Column).Style, CellValue.Of(value)));
        });
        return new TrialEdit(this, undone);
    }

    internal void TakeBack(UndoStep[] undone)
    {
        if (_done.Count == 0 || _open is not null) return;
        _book.HoldStill();
        var step = _done[^1];
        _done.RemoveAt(_done.Count - 1);
        step.Swap(true);
        _undone.Clear();
        _undone.AddRange(undone);
        Recalculate(step, true);
        Announce(step, true);
    }
}
