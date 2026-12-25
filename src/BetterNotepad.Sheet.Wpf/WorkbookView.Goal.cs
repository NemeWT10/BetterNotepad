using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Editing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Goal seeking: asks for the cells, lets the search run beside the window, shows its result in the sheet until it is kept or taken back.</summary>
public sealed partial class WorkbookView
{
    private GoalSeekPanel? _goal;
    /// <summary>The sheet the panel was opened on: addresses without a sheet mean it.</summary>
    private Worksheet? _goalSheet;
    private GoalSeek? _seek;
    private TrialEdit? _trial;
    private int _tellsProgress;

    internal GoalSeekPanel? GoalPanel => _goal;

    internal Task GoalTask { get; private set; } = Task.CompletedTask;

    public void OpenGoalSeek()
    {
        if (_state is not { } s || s.Content.IsChart) return;
        if (_goal is null)
        {
            CloseFind();
            _goal = new GoalSeekPanel(_l, () => GoalTask = AcceptGoalAsync(), () => CloseGoal(keep: false), PauseGoal, () => _seek?.Step());
            _goal.CellsChanged += UpdateMarks;
            _goal.Walk += WalkGoal;
            _area.Children.Add(_goal);
            OfficeMotion.Appear(_goal.Child, -8);
        }
        else if (_goal.Now != GoalSeekPanel.Stage.Asking) return;
        _goalSheet = Sheet!;
        var a = s.Selection.Active;
        _goal.SetCell.Text = a.ToString();
        _goal.Ask(null, _goalSheet.HasFormula(a.Row, a.Column) ? _goal.Goal : _goal.SetCell);
        UpdateMarks();
    }

    /// <summary>Takes the panel away; a result in the sheet stays or goes back to what was there.</summary>
    private void CloseGoal(bool keep)
    {
        if (_goal is null) return;
        var (panel, trial) = (_goal, _trial);
        (_goal, _trial) = (null, null);
        _seek?.Stop();
        _seek = null;
        _area.Children.Remove(panel);
        if (!keep) trial?.TakeBack();
        UpdateMarks();
        Focus();
    }

    /// <summary>The cell a text means: an address, one with a sheet, or a name; null = none, or more than one cell.</summary>
    private (Worksheet Sheet, CellRef Cell)? GoalCell(string text)
    {
        text = text.Trim().TrimStart('=');
        if (_goalSheet is not { Index: >= 0 } home || text.Length == 0) return null;
        var at = RangeOf(text) ?? (_book!.Name(text, home) is { } n ? RangeOf(n.Formula) : null);
        if (at is not { } r) return null;
        var sheet = text.Contains('!') || _book!.Name(text, home) is not null ? r.Sheet : home;
        return r.Range.IsSingle || sheet.MergeAt(r.Range.Top, r.Range.Left) == r.Range ? (sheet, r.Range.TopLeft) : null;
    }

    private void TakeGoalCell(CellRef cell)
    {
        cell = _state!.Content.MergeAt(cell.Row, cell.Column)?.TopLeft ?? cell;
        _goal!.Take(ReferenceEquals(Sheet, _goalSheet) ? cell.ToString() : FormulaAssist.Write(new CellRange(cell), Sheet!.Name));
    }

    private void WalkGoal(int down, int right)
    {
        var from = GoalCell(_goal!.Pointed) is { } at && ReferenceEquals(at.Sheet, Sheet) ? at.Cell : Selection!.Active;
        var walk = new Selecting.SelectionModel(_state!.Content, _state.Content.Rows, _state.Content.Columns);
        walk.Select(from);
        walk.Move(down, Mirrored ? -right : right, extend: false, toEdge: false);
        TakeGoalCell(walk.Active);
        Reveal(walk.Active);
    }

    /// <summary>The cells meant by the panel, in the colors references have while a formula is typed.</summary>
    private List<RangeMark> GoalMarks()
    {
        List<RangeMark> marks = [];
        foreach (var (box, i) in new[] { (_goal!.SetCell, 0), (_goal.ByCell, 1) })
            if (GoalCell(box.Text) is { } at && ReferenceEquals(at.Sheet, Sheet)) marks.Add(new RangeMark(at.Sheet.MergeAt(at.Cell.Row, at.Cell.Column) ?? new CellRange(at.Cell), FormulaBox.ColorOf(i), box.IsKeyboardFocused));
        return marks;
    }

    private void PauseGoal()
    {
        if (_seek is not { } seek) return;
        if (seek.IsPaused) seek.Resume();
        else seek.Pause();
        _goal!.Paused(seek.IsPaused);
    }

    /// <summary>OK: begins to look, takes the nearest number so far, or keeps the result.</summary>
    private async Task AcceptGoalAsync()
    {
        if (_goal is not { } panel) return;
        switch (panel.Now)
        {
            case GoalSeekPanel.Stage.Done:
                CloseGoal(keep: true);
                return;
            case GoalSeekPanel.Stage.Seeking:
                if (_seek is not { IsPaused: true, Best: { } best } || GoalCell(panel.ByCell.Text) is not { } to) return;
                CloseGoal(keep: true);
                Try(() => Editor.TryValue(to.Sheet, to.Cell, best.Input, "Edit.GoalSeek"));
                return;
        }
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        if (GoalCell(panel.SetCell.Text) is not { } set)
        {
            panel.Ask(_l["goal.bad.cell"], panel.SetCell);
            return;
        }
        if (!set.Sheet.HasFormula(set.Cell.Row, set.Cell.Column))
        {
            panel.Ask(_l.Format("goal.bad.NoFormula", panel.SetCell.Text.Trim()), panel.SetCell);
            return;
        }
        if (InputParser.Parse(panel.Goal.Text.Trim(), NumberFormats.Get("General"), _book!.Culture, _book.Date1904).Value is not { Kind: ValueKind.Number, Number: var goal })
        {
            panel.Ask(_l["goal.bad.value"], panel.Goal);
            return;
        }
        if (GoalCell(panel.ByCell.Text) is not { } by)
        {
            panel.Ask(_l["goal.bad.cell"], panel.ByCell);
            return;
        }
        if (Editor.CheckGoal(set.Sheet, set.Cell, by.Sheet, by.Cell) is not GoalSeekProblem.None and var problem)
        {
            panel.Ask(_l.Format("goal.bad." + problem, panel.ByCell.Text.Trim()), panel.ByCell);
            return;
        }
        if (!ReferenceEquals(Sheet, set.Sheet)) ShowSheet(set.Sheet);
        var name = panel.SetCell.Text.Trim();
        panel.Seek(name, AsIn(set, goal), panel.ByCell.Text.Trim());
        var seek = Editor.SeekGoal(set.Sheet, set.Cell, goal, by.Sheet, by.Cell, p =>
        {
            // one picture at a time: a fast search is not slowed down by telling about it
            if (Interlocked.Exchange(ref _tellsProgress, 1) == 0) Dispatcher.BeginInvoke(DispatcherPriority.Background, () => ShowGoalProgress(p, set, by));
        });
        _seek = seek;
        GoalSeekResult? result;
        try
        {
            result = await seek.Task;
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result = null; // a formula nobody can compute: the workbook is as it was
        }
        if (!ReferenceEquals(_goal, panel) || !ReferenceEquals(_seek, seek)) return; // closed meanwhile
        _seek = null;
        if (result is null || set.Sheet.Index < 0 || by.Sheet.Index < 0)
        {
            panel.Ask(_l["goal.stopped"], panel.SetCell);
            return;
        }
        if (!result.Depends)
        {
            panel.Ask(_l.Format("goal.bad.NoEffect", name, panel.ByCell.Text.Trim()), panel.ByCell);
            return;
        }
        if (double.IsNaN(result.Input))
        {
            panel.Ask(_l.Format("goal.bad.NoNumber", name), panel.SetCell);
            return;
        }
        if (!Try(() => _trial = Editor.TryValue(by.Sheet, by.Cell, result.Input, "Edit.GoalSeek")))
        {
            panel.Ask(null, panel.ByCell);
            return;
        }
        var reached = set.Sheet.Value(set.Cell.Row, set.Cell.Column);
        panel.Finish(_l.Format(result.Reached ? "goal.found" : "goal.notFound", name), result.Reached, reached.Kind == ValueKind.Number ? AsIn(set, reached.Number) : set.Sheet.Text(set.Cell.Row, set.Cell.Column).Text, AsIn(by, result.Input));
        if (ReferenceEquals(Sheet, set.Sheet)) Reveal(set.Cell);
    }

    private void ShowGoalProgress(GoalSeekProgress p, (Worksheet, CellRef) set, (Worksheet, CellRef) by)
    {
        Volatile.Write(ref _tellsProgress, 0);
        if (_goal is { Now: GoalSeekPanel.Stage.Seeking } panel) panel.Progress(_l.Format("goal.seeking", p.Tries.ToString("N0", _l.Culture)), double.IsNaN(p.Result) ? _l["goal.noNumber"] : AsIn(set, p.Result), AsIn(by, p.Input));
    }

    /// <summary>A number as one would type it into the cell (percent, dates), but with ten digits at most: more say nothing here.</summary>
    private string AsIn((Worksheet Sheet, CellRef Cell) at, double v)
    {
        v = double.Parse(v.ToString("E9", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture);
        return Formats.InputText.For(CellValue.Of(v), _book!.Styles.FormatOf(at.Sheet.StyleId(at.Cell.Row, at.Cell.Column)), false, _book.Culture, _book.Date1904);
    }

    /// <summary>Something else was edited: the result can no longer be taken back, so it counts as kept.</summary>
    private void GoalAfter()
    {
        if (_goal is { Now: GoalSeekPanel.Stage.Done } && _trial is { IsLast: false }) CloseGoal(keep: true);
        else if (_goal is { Now: GoalSeekPanel.Stage.Asking } && _goalSheet is not { Index: >= 0 }) CloseGoal(keep: true);
    }
}
