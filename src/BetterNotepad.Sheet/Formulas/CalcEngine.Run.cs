namespace BetterNotepad.Sheet.Formulas;

public sealed partial class CalcEngine
{
    /// <summary>Cells kept as arrays for repeated reads: while computing, and between runs.</summary>
    private const int CacheWhileRunning = 3_000_000, CacheWhenIdle = 250_000;

    /// <summary>How often one formula may be computed again because spills changed under it.</summary>
    private const int MaxTimes = 50;

    private readonly List<Formula> _stack = [];
    /// <summary>The waiting formulas, each one needed by the one before it.</summary>
    private readonly List<Formula> _path = [];
    /// <summary>Formulas computed that lead back to one still waiting (Tarjan's stack).</summary>
    private readonly List<Formula> _open = [];
    private readonly List<Formula> _needed = [];
    private Formula? _current;
    private bool _running, _iterating;
    private int _count, _steps;
    private ushort _run;
    /// <summary>The running formula read one that is not finished: itself, an ancestor or a member of an open circle.</summary>
    private bool _sawOpen;

    /// <summary>Computes what changes since the last run made out of date, plus volatile formulas. A cancelled run is finished by the next one.</summary>
    public void Recalculate(CancellationToken cancel = default) => Recalculate(null, cancel);

    /// <summary>Computes one cell and what it reads; everything else that is out of date waits. Gives the cell's value.</summary>
    internal CellValue Compute(int sheet, int row, int column, CancellationToken cancel = default)
    {
        Build();
        if (_formulas.TryGetValue(Key(sheet, row, column), out var f)) Recalculate(f, cancel);
        return _source.Value(sheet, row, column);
    }

    private void Recalculate(Formula? only, CancellationToken cancel)
    {
        Build();
        foreach (var f in _volatile)
        {
            if (f.State != State.Clean) continue;
            MarkDirty(f);
            Propagate(f.At.Sheet, f.Cells);
        }
        if (_dirty.Count == 0) return;
        Forget();
        cancel.ThrowIfCancellationRequested();
        _running = true;
        _run++;
        _count = 0;
        _evaluator.Cancel = cancel;
        try
        {
            // Spills that grew can dirty formulas that were already done, hence the rounds.
            while (only is null ? _dirty.Count > 0 : only.State != State.Clean && !only.Frozen)
            {
                var work = new List<Formula>(_dirty.Count);
                foreach (var f in only is null ? Dirty() : [only])
                {
                    // Nothing is under way between rounds, whatever a run that broke off left behind.
                    f.State = State.Dirty;
                    work.Add(f);
                    _circular.Remove(f.At);
                }
                work.Sort(static (a, b) => a.At.Sheet != b.At.Sheet ? a.At.Sheet - b.At.Sheet : a.At.Row != b.At.Row ? a.At.Row - b.At.Row : a.At.Column - b.At.Column);
                foreach (var f in work)
                    if (f.State == State.Dirty) Run(f, cancel);
            }
        }
        finally
        {
            foreach (var f in _stack) Reopen(f);
            _path.ForEach(Reopen);
            _open.ForEach(Reopen);
            _stack.Clear();
            _path.Clear();
            _open.Clear();
            _current = null;
            _running = _iterating = false;
            _evaluator.Cancel = default;
            if (_cached > CacheWhenIdle) Forget();
            _tallies.Clear();
        }

        static void Reopen(Formula f)
        {
            if (f.State is State.Waiting or State.InCircle) f.State = State.Dirty;
        }
    }

    private IEnumerable<Formula> Dirty()
    {
        var found = new List<long>(_dirty.Count);
        for (var s = 0; s < _source.SheetCount; s++)
        {
            var sheet = s;
            _dirty.ForEach(s, new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1), (r, c) =>
            {
                found.Add(Key(sheet, r, c));
                return true;
            });
        }
        foreach (var key in found) yield return _formulas[key];
    }

    /// <summary>Computes a formula after everything it reads: what turns out to be missing goes onto the stack first.</summary>
    private void Run(Formula start, CancellationToken cancel)
    {
        _stack.Add(start);
        while (_stack.Count > 0)
        {
            if ((++_steps & 255) == 0) cancel.ThrowIfCancellationRequested();
            var at = _stack.Count - 1;
            var f = _stack[at];
            // Needed by several, it can be on the stack more than once.
            if (f.State is State.Clean or State.InCircle) { _stack.RemoveAt(at); continue; }
            if (f.State == State.Dirty)
            {
                f.State = State.Waiting;
                f.Index = ++_count;
                _path.Add(f);
            }
            f.Low = f.Index;
            _needed.Clear();
            _sawOpen = false;
            _current = f;
            var result = Compute(f);
            var keeps = _evaluator.KeepsStored;
            _current = null;
            if (_needed.Count > 0)
            {
                // Precedents first; this one is computed again after them.
                for (var i = _needed.Count - 1; i >= 0; i--) _stack.Add(_needed[i]);
                continue;
            }
            _stack.RemoveAt(at);
            _path.RemoveAt(_path.Count - 1);
            if (f.Low < f.Index)
            {
                f.State = State.InCircle;
                _open.Add(f);
                if (!Iterates) _source.SetResult(f.At.Sheet, f.At.Row, f.At.Column, CellValue.Of(0.0));
                continue;
            }
            var from = _open.Count;
            while (from > 0 && _open[from - 1].Index > f.Index) from--;
            var members = _open.GetRange(from, _open.Count - from);
            _open.RemoveRange(from, members.Count);
            if (_sawOpen)
            {
                members.Add(f);
                Close(members);
                continue;
            }
            Done(f);
            if (f.Run != _run) (f.Run, f.Times) = (_run, 0);
            // What is not computed here keeps the result it came with.
            if (keeps && !_source.Value(f.At.Sheet, f.At.Row, f.At.Column).IsEmpty) { }
            else if (++f.Times < MaxTimes) Store(f, result);
            else GiveUp(f);
            // They read this one, but it turned out not to need them: no circle, they are computed now.
            foreach (var m in members)
            {
                m.State = State.Dirty;
                _stack.Add(m);
            }
        }
    }

    private bool Iterates => _source.Iteration is { MaxCount: > 0 };

    private CellValue Compute(Formula f)
    {
        if (f.Parsed.Tree is null) return CellValue.Of(CellError.Name);
        _evaluator.Set(f.At.Sheet, f.At.Row, f.At.Column, f.Spill is not null);
        return _evaluator.Result(f.Parsed.Tree);
    }

    private void Done(Formula f)
    {
        f.State = State.Clean;
        _dirty.Remove(f.At.Sheet, f.At.Row, f.At.Column);
    }

    /// <summary>A whole circle is known: its formulas show 0, or are computed round after round when the workbook says so.</summary>
    private void Close(List<Formula> members)
    {
        foreach (var f in members) _circular.Add(f.At);
        if (_source.Iteration is not { MaxCount: > 0 } iteration)
        {
            // Not done before all are stored: a spill given up must not mark the other members again.
            foreach (var f in members) f.State = State.InCircle;
            foreach (var f in members)
            {
                var area = f.Cells;
                Store(f, CellValue.Of(0.0));
                if (area.IsSingle || f.Spill!.Mode != FormulaMode.Dynamic) continue;
                // Something typed where it would spill changes what it shows.
                f.Spill.Wanted = area;
                f.Spill.ReadsItself = false;
                PlaceSpill(f);
            }
            members.ForEach(Done);
            return;
        }
        members.Sort(static (a, b) => a.At.Sheet != b.At.Sheet ? a.At.Sheet - b.At.Sheet : a.At.Row != b.At.Row ? a.At.Row - b.At.Row : a.At.Column - b.At.Column);
        _iterating = true;
        // One more round after the change got small enough, as Excel does.
        var last = false;
        for (var i = 0; i < iteration.MaxCount; i++)
        {
            double change = 0;
            foreach (var f in members)
            {
                var before = _source.Value(f.At.Sheet, f.At.Row, f.At.Column);
                Forget();
                var after = Compute(f);
                if (after.Kind == ValueKind.Array) after = Evaluator.Element(after, 0, 0);
                _source.SetResult(f.At.Sheet, f.At.Row, f.At.Column, after);
                change = Math.Max(change, before.Kind == ValueKind.Number && after.Kind == ValueKind.Number ? Math.Abs(after.Number - before.Number) : before == after ? 0 : double.MaxValue);
            }
            if (last) break;
            last = change < iteration.MaxChange;
        }
        _iterating = false;
        Forget();
        members.ForEach(Done);
    }

    /// <summary>Spills that keep moving under each other never settle; Excel gives up as well.</summary>
    private void GiveUp(Formula f)
    {
        _circular.Add(f.At);
        _source.SetResult(f.At.Sheet, f.At.Row, f.At.Column, CellValue.Of(CellError.Spill));
        if (f.Spill is { Mode: FormulaMode.Dynamic } s)
        {
            s.Area = new CellRange(f.At.Row, f.At.Column, f.At.Row, f.At.Column);
            s.Wanted = null;
            PlaceSpill(f);
        }
    }

    private void Store(Formula f, CellValue result)
    {
        var (sheet, row, column) = (f.At.Sheet, f.At.Row, f.At.Column);
        if (f.Spill is not { } spill)
        {
            _source.SetResult(sheet, row, column, result.Kind == ValueKind.Array ? result.Array[0, 0] : result);
            return;
        }
        var previous = spill.Area;
        if (spill.Mode == FormulaMode.Array)
        {
            if (previous.IsSingle) { _source.SetResult(sheet, row, column, Shown(Evaluator.Element(result, 0, 0))); return; }
            var values = new CellValue[previous.Rows, previous.Columns];
            for (var r = 0; r < previous.Rows; r++)
                for (var c = 0; c < previous.Columns; c++) values[r, c] = Shown(Evaluator.Element(result, r, c));
            _source.SetResult(sheet, row, column, CellValue.Of(values));
            Moved(f, previous);
            return;
        }
        var own = new CellRange(row, column, row, column);
        var area = own;
        CellRange? wanted = null;
        if (result.Kind == ValueKind.Array)
        {
            var array = result.Array;
            area = new CellRange(row, column, row + array.GetLength(0) - 1, column + array.GetLength(1) - 1);
            if (area.Bottom >= CellRef.MaxRows || area.Right >= CellRef.MaxColumns || Blocked(f, area, previous))
            {
                wanted = new CellRange(row, column, Math.Min(area.Bottom, CellRef.MaxRows - 1), Math.Min(area.Right, CellRef.MaxColumns - 1));
                area = own;
                result = CellValue.Of(CellError.Spill);
            }
            else
            {
                // Zero for the empty cells of a spilled range, as for a single result.
                var values = new CellValue[array.GetLength(0), array.GetLength(1)];
                for (var r = 0; r < values.GetLength(0); r++)
                    for (var c = 0; c < values.GetLength(1); c++) values[r, c] = Shown(array[r, c]);
                result = CellValue.Of(values);
            }
        }
        _source.SetResult(sheet, row, column, result);
        if (previous.IsSingle && area.IsSingle && spill.Wanted == wanted) return;
        spill.Area = area;
        spill.Wanted = wanted;
        PlaceSpill(f);
        if (previous.IsSingle && area.IsSingle) return;
        if (Moved(f, previous.Union(area)) && f.State == State.Clean)
        {
            // What it fills is what it reads: computed again with its area known, it is found as a circle with all its members.
            if (!spill.ReadsItself)
            {
                spill.ReadsItself = true;
                MarkDirty(f);
                return;
            }
            // Or it is not, because the way back is one of an IF not taken now.
            _circular.Add(f.At);
            _source.SetResult(sheet, row, column, CellValue.Of(0.0));
            spill.Area = own;
            spill.Wanted = area;
            spill.ReadsItself = false;
            PlaceSpill(f);
            Moved(f, area);
            return;
        }
        spill.ReadsItself = false;
        if (area != previous) Unblock(f, previous);

        static CellValue Shown(in CellValue v) => v.IsEmpty ? CellValue.Of(0.0) : v;
    }

    private bool Blocked(Formula f, CellRange area, CellRange previous)
    {
        var sheet = f.At.Sheet;
        var blocked = false;
        _placed.ForEach(sheet, area, (r, c) => !(blocked = r != f.At.Row || c != f.At.Column));
        if (blocked) return true;
        if (_spillCount > 0)
        {
            _found.Clear();
            _spills.Find(sheet, area, _found);
            foreach (var p in _found)
                if (p.Formula != f) return true;
        }
        if (previous.Contains(area.Bottom, area.Right)) return false;
        _source.ForEach(sheet, area, (int r, int c, in CellValue _) =>
        {
            if (!blocked && !previous.Contains(r, c) && !(r == f.At.Row && c == f.At.Column)) blocked = _source.HasOwnContent(sheet, r, c);
        });
        return blocked;
    }

    private readonly List<Place> _found = [];

    /// <summary>A spill gave cells free: formulas it had blocked get another chance.</summary>
    private void Unblock(Formula f, CellRange freed)
    {
        if (freed.IsSingle) return;
        _found.Clear();
        _blocked.Find(f.At.Sheet, freed, _found);
        foreach (var p in _found)
        {
            if (p.Formula == f || p.Formula.State != State.Clean) continue;
            MarkDirty(p.Formula);
            Propagate(f.At.Sheet, p.Formula.Cells);
        }
    }

    /// <summary>Cells filled by an array changed: what reads them is out of date. True when the formula itself does.</summary>
    private bool Moved(Formula f, CellRange cells)
    {
        Forget();
        _origin = f;
        _reachedOrigin = false;
        Propagate(f.At.Sheet, cells);
        _origin = null;
        return _reachedOrigin;
    }

    // ---- what the evaluation asks ----

    void IEvaluationHost.Require(in Area area)
    {
        if (_current is null) return;
        if (area.Range.IsSingle)
        {
            if (_dirty.Count == 0) return;
            if (_formulas.TryGetValue(Key(area.Sheet, area.Range.Top, area.Range.Left), out var one)) { Need(one); return; }
        }
        else if (_dirty.Count > 0) _dirty.ForEach(area.Sheet, area.Range, NeedAt(area.Sheet));
        if (_spillCount == 0) return;
        _found.Clear();
        _spills.Find(area.Sheet, area.Range, _found);
        foreach (var p in _found) Need(p.Formula);
    }

    private Func<int, int, bool>? _needAt;
    private int _needSheet;

    private Func<int, int, bool> NeedAt(int sheet)
    {
        _needSheet = sheet;
        return _needAt ??= (r, c) =>
        {
            Need(_formulas[Key(_needSheet, r, c)]);
            return true;
        };
    }

    private void Need(Formula f)
    {
        if (f.State == State.Clean || _iterating) return;
        if (f.State == State.Dirty) _needed.Add(f);
        else
        {
            // A formula that waits is an ancestor of the one running (or that one itself): reading it closes a circle.
            _sawOpen = true;
            if (_current is { } c && f.Low < c.Low) c.Low = f.Low;
        }
    }

    CellRange? IEvaluationHost.SpillOf(int sheet, int row, int column) =>
        _built && _formulas.TryGetValue(Key(sheet, row, column), out var f) && f.Spill is { } s ? s.Area : null;

    // ---- values kept for repeated reads ----

    private readonly Dictionary<Area, CellValue[,]> _ranges = [];
    private readonly HashSet<Area> _readOnce = [];
    private readonly Dictionary<(int Sheet, int Top, int Left, int Right), Tally> _tallies = [];
    private long _cached;

    /// <summary>Called whenever a value may have changed that was read before.</summary>
    private void Forget()
    {
        if (_ranges.Count > 0) _ranges.Clear();
        if (_readOnce.Count > 0) _readOnce.Clear();
        if (_tallies.Count > 0) _tallies.Clear();
        _cached = 0;
    }

    /// <summary>Everything a formula has read is final once it needs nothing more, so it can be kept until a spill moves.</summary>
    private bool Settled => !_running || _needed.Count == 0 && !_sawOpen && !_iterating;

    CellValue[,]? IEvaluationHost.Cached(in Area area, CellValue[,]? store)
    {
        if (!Settled) return null;
        if (store is null) return _ranges.GetValueOrDefault(area);
        // Kept from the second read on: a formula filled down with a growing range never asks twice.
        if (!_readOnce.Remove(area)) { _readOnce.Add(area); return null; }
        if (_cached + store.Length > (_running ? CacheWhileRunning : CacheWhenIdle)) return null;
        _cached += store.Length;
        _ranges[area] = store;
        return null;
    }

    /// <summary>Running totals: a range that begins where one summed before did only needs its new rows.</summary>
    Tally IEvaluationHost.Tally(in Area area)
    {
        var r = area.Range;
        var key = (area.Sheet, r.Top, r.Left, r.Right);
        if (!Settled || !_tallies.TryGetValue(key, out var known) || known.Bottom > r.Bottom) known = new Tally { Bottom = r.Top - 1 };
        if (known.Bottom < r.Bottom)
        {
            var from = new CellRange(known.Bottom + 1, r.Left, r.Bottom, r.Right);
            _source.ForEach(area.Sheet, from, (int _, int _, in CellValue v) => known.Add(v));
            known.Bottom = r.Bottom;
        }
        if (Settled) _tallies[key] = known;
        return known;
    }
}

/// <summary>What the simple aggregates need of a block of cells, extended row by row.</summary>
internal struct Tally
{
    public int Bottom;
    /// <summary>The sum before the last number, which only gets cleaned when no other follows.</summary>
    private double _before, _last;
    public double Min, Max;
    public readonly double Sum => Values.Add(_before, _last);
    public int Numbers, Filled;
    /// <summary>The first error met; it is the result of all but COUNT and COUNTA.</summary>
    public CellError? Error;

    public void Add(in CellValue v)
    {
        if (v.Kind == ValueKind.Empty) return;
        Filled++;
        if (v.Kind == ValueKind.Error) Error ??= v.Error;
        if (v.Kind != ValueKind.Number) return;
        Min = Numbers == 0 ? v.Number : Math.Min(Min, v.Number);
        Max = Numbers == 0 ? v.Number : Math.Max(Max, v.Number);
        (_before, _last) = (_before + _last, v.Number);
        Numbers++;
    }
}
