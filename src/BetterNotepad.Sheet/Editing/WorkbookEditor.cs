using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>
/// All changes of a workbook. Every public method is one undo step (several inside <see cref="Group"/> become one), recalculates what
/// depends on it, adjusts automatic row heights and raises <see cref="Workbook.Changed"/> once. What is not possible throws a
/// <see cref="SheetEditException"/> and changes nothing. Only for one thread (the UI's); the sheet must be loaded.
/// </summary>
public sealed partial class WorkbookEditor
{
    private readonly Workbook _book;
    private readonly List<UndoStep> _done = [], _undone = [];
    private UndoStep? _open;
    private int _depth;
    /// <summary>The state undo ends at, and the one that is in the file (null = none that can be reached).</summary>
    private object _first = new();
    private object? _saved;
    private readonly Dictionary<Worksheet, CellRange> _results = [];

    internal WorkbookEditor(Workbook book)
    {
        _book = book;
        _saved = _first;
    }

    /// <summary>Undo keeps steps up to about this many bytes (always at least the last one).</summary>
    public long HistoryBytes { get; set; } = 256L << 20;

    internal int UndoDepth => _done.Count;

    public bool CanUndo => _done.Count > 0;
    public bool CanRedo => _undone.Count > 0;

    /// <summary>Key of the step undo would take back ("Edit.Typing").</summary>
    public string? UndoAction => _done.Count > 0 ? _done[^1].Action : null;
    public string? RedoAction => _undone.Count > 0 ? _undone[^1].Action : null;

    /// <summary>Different from what was opened or last saved.</summary>
    public bool IsModified => SavePoint != _saved;

    /// <summary>
    /// A mark of the present state. When a file is written in the background while the user goes on typing: take it together with the
    /// parts to write, and give it to <see cref="MarkSaved(object)"/> when they are on the disk.
    /// </summary>
    public object SavePoint => _done.Count > 0 ? _done[^1].State : _first;

    /// <summary>The present state is the one in the file now.</summary>
    public void MarkSaved() => _saved = SavePoint;

    /// <summary>The state of a moment ago is the one in the file now; undo and redo to it make the workbook unmodified again.</summary>
    public void MarkSaved(object savePoint) => _saved = savePoint;

    /// <summary>Marks the workbook as changed without a step (it was restored from a backup).</summary>
    public void MarkModified() => _saved = null;

    // ───────────── steps ─────────────

    /// <summary>Everything until the result is disposed becomes one step.</summary>
    public IDisposable Group(string action) => new Scope(this, action);

    private sealed class Scope : IDisposable
    {
        private readonly WorkbookEditor _editor;
        private readonly UndoStep? _step;

        public Scope(WorkbookEditor editor, string action)
        {
            _editor = editor;
            if (editor._open is null) editor._open = _step = new UndoStep(action);
        }

        public void Dispose()
        {
            if (_step is not null && _editor._open == _step) _editor.Finish();
        }
    }

    private void Edit(string action, Worksheet? sheet, Action body)
    {
        sheet?.WaitLoaded();
        _book.HoldStill();
        GuardStructure(action);
        if (_depth == 0) Guard(action, sheet);
        var own = _open is null;
        var step = _open ??= new UndoStep(action);
        if (_depth == 0) step.Edits++;
        _depth++;
        int at = step.Changes.Count, shifts = step.Shifts.Count;
        try
        {
            body();
        }
        catch
        {
            // what this part did; the rest of a group stays
            for (var i = step.Changes.Count - 1; i >= at; i--) step.Changes[i].Swap(true);
            step.Changes.RemoveRange(at, step.Changes.Count - at);
            step.Shifts.RemoveRange(shifts, step.Shifts.Count - shifts);
            if (own) _open = null;
            throw;
        }
        finally
        {
            _depth--;
        }
        if (own) Finish();
    }

    private void Finish()
    {
        var step = _open!;
        _guarded = null; // what follows from the edit is not the user's
        if (step.Changes.Count == 0)
        {
            _open = null;
            return;
        }
        ForgetTables(step);
        SyncTables(step);
        EndCoveredFilters(step);
        ForgetLooks(step); // rows are measured below
        Recalculate(step, false);
        FitRows(step);
        WidenColumns(step);
        _open = null;
        foreach (var c in step.Changes) (c as CellsChange)?.Trim();
        _undone.Clear();
        _done.Add(step);
        LimitHistory();
        Announce(step, false);
    }

    private void LimitHistory()
    {
        var bytes = 0L;
        for (var i = _done.Count - 1; i >= 0; i--)
        {
            bytes += _done[i].Bytes;
            if (bytes <= HistoryBytes || i == _done.Count - 1) continue;
            _first = _done[i].State; // undo ends here from now on
            _done.RemoveRange(0, i + 1);
            return;
        }
    }

    public void Undo() => Swap(_done, _undone, true);

    public void Redo() => Swap(_undone, _done, false);

    private void Swap(List<UndoStep> from, List<UndoStep> to, bool undo)
    {
        if (from.Count == 0 || _open is not null) return;
        _book.HoldStill();
        var step = from[^1];
        from.RemoveAt(from.Count - 1);
        step.Swap(undo);
        foreach (var c in step.Changes)
        {
            if ((c.Kind & (ChangeKind.Drawings | ChangeKind.Sheets)) != 0) _book.ReviveParts(c.Sheet);
            _book.SlicersTouched |= (c.Kind & (ChangeKind.Pivots | ChangeKind.Slicers)) != 0;
        }
        to.Add(step);
        Recalculate(step, undo);
        Announce(step, undo);
    }

    private void ForgetLooks(UndoStep step)
    {
        foreach (var c in step.Changes)
        {
            c.Sheet?.ResetLook();
            if ((c.Kind & ChangeKind.Styles) == 0) continue;
            foreach (var s in _book.Sheets) s.ResetLook();
            return;
        }
    }

    private void Announce(UndoStep step, bool undo)
    {
        ForgetLooks(step);
        var list = new List<SheetChange>();
        foreach (var c in step.Changes)
        {
            if (c.Sheet is { } s)
            {
                s.IsDirty = true;
                s.Dirty |= c.Kind;
                list.Add(new SheetChange(s, c.Kind, c.Range));
            }
            else list.Add(new SheetChange(_book.Active, c.Kind, c.Range));
            _book.Dirty |= c.Kind & (ChangeKind.Sheets | ChangeKind.Names | ChangeKind.Calculation);
        }
        foreach (var (s, r) in _results)
        {
            s.ResetLook();
            list.Add(new SheetChange(s, ChangeKind.Values, r));
        }
        _results.Clear();
        _book.RaiseChanged(list, step.Action, undo, !undo || step.Shifts.Count == 0 ? step.Shifts : [.. Enumerable.Reverse(step.Shifts).Select(x => (x.Sheet, x.Shift.Reversed))]);
    }

    // ───────────── recalculation ─────────────

    private void Recalculate(UndoStep step, bool undo)
    {
        if (step.Structure || step.Rewritten) _book.Recalculator.Reset();
        if (_book.ManualCalculation)
        {
            if (!step.Changes.TrueForAll(c => (c.Kind & (ChangeKind.Values | ChangeKind.Structure | ChangeKind.Names | ChangeKind.Tables | ChangeKind.Sheets)) == 0)) IsWaiting = true;
            if (!undo) ComputeTyped(step);
            return;
        }
        if (IsWaiting)
        {
            // back to automatic
            ComputeWaiting();
            return;
        }
        if (step is { Structure: true, Edits: > 1 })
        {
            _book.Recalculator.RecalculateAll();
            return;
        }
        var changed = new List<(int, CellRange)>();
        foreach (var (s, r) in undo ? step.Before : step.After)
            if (s.Index is >= 0 and var i) changed.Add((i, r));
        if (!step.Structure)
            foreach (var c in step.Changes)
            {
                if ((c.Kind & ChangeKind.Values) == 0 || c.Sheet is not { Index: >= 0 and var i }) continue;
                if (c is CellsChange cells) Runs(i, cells.Places, changed);
                else if (c is RowCellsChange) changed.Add((i, c.Range));
            }
        if (changed.Count > 0) _book.Recalculator.Recalculate(changed);
    }

    /// <summary>Something changed while calculation was manual: results may be out of date until everything is computed (F9).</summary>
    public bool IsWaiting { get; private set; }

    /// <summary>Switches between computing after every edit and only on demand (<see cref="RecalculateAll"/>). Back to automatic computes what is waiting.</summary>
    public void SetManualCalculation(bool on) => Edit("Edit.CalculationMode", null, () => Set(null, ChangeKind.Calculation, () => _book.ManualCalculation, v => _book.ManualCalculation = v, on));

    private void ComputeWaiting()
    {
        IsWaiting = false;
        foreach (var s in _book.Sheets) s.WaitLoaded();
        _book.Recalculator.Reset(); // it was not told of the edits
        _book.Recalculator.RecalculateAll();
    }

    /// <summary>With manual calculation a formula just entered shows its own result all the same.</summary>
    private void ComputeTyped(UndoStep step)
    {
        if (step.Structure) return;
        var left = 1000;
        foreach (var c in step.Changes)
        {
            if (c is not CellsChange cells || (c.Kind & ChangeKind.Values) == 0 || c.Sheet is not { Index: >= 0 and var i } s) continue;
            foreach (var (row, column) in cells.Places)
            {
                if (!s.Store.TryGet(row, column, out var cell) || cell.Extra == 0 || s.Extras[cell.Extra] is not { HasFormula: true } x || s.FormulaOf(cell, row, column) is not { } f) continue;
                if (left-- <= 0) return;
                TakeResult(s, row, column, _book.Recalculator.Evaluate(f, i, new CellRef(row, column), new CellRef(row, column), x.Info is ArrayFormula));
            }
        }
    }

    /// <summary>Many single cells as few ranges: stretches of a column or a row, then blocks of them.</summary>
    private static void Runs(int sheet, IEnumerable<(int Row, int Column)> places, List<(int, CellRange)> into)
    {
        CellRange? run = null;
        foreach (var (row, column) in places)
        {
            if (run is { } r)
            {
                if (r.Contains(row, column)) continue;
                if (r.Left == column && r.Right == column && row == r.Bottom + 1)
                {
                    run = r with { Bottom = row };
                    continue;
                }
                if (r.Top == row && r.Bottom == row && column == r.Right + 1)
                {
                    run = r with { Right = column };
                    continue;
                }
                Close(r);
            }
            run = new CellRange(row, column, row, column);
        }
        if (run is { } last) Close(last);

        void Close(CellRange r)
        {
            if (into.Count > 0 && into[^1].Item1 == sheet && into[^1].Item2 is var p && p.Left == r.Left && p.Right == r.Right && r.Top == p.Bottom + 1) into[^1] = (sheet, p with { Bottom = r.Bottom });
            else into.Add((sheet, r));
        }
    }

    /// <summary>First results for a file that came without them (<see cref="Workbook.NeedsCalculation"/>); this is no change of the document.</summary>
    public void CalculateLoaded()
    {
        var saved = _saved;
        RecalculateAll();
        _saved = saved;
        _book.MissingResults = _book.FullCalculationOnLoad = false;
    }

    /// <summary>Computes everything anew (F9).</summary>
    public void RecalculateAll()
    {
        _book.HoldStill();
        if (IsWaiting) ComputeWaiting();
        else
        {
            foreach (var s in _book.Sheets) s.WaitLoaded();
            _book.Recalculator.RecalculateAll();
        }
        if (_results.Count == 0) return;
        var list = _results.Select(r => new SheetChange(r.Key, ChangeKind.Values, r.Value)).ToArray();
        foreach (var s in _results.Keys) s.ResetLook();
        _results.Clear();
        _saved = null;
        _book.RaiseChanged(list, "Edit.Recalculate", false);
    }

    /// <summary>A result of the formula engine: goes into the cell and, for arrays, into the cells next to it.</summary>
    internal void TakeResult(Worksheet s, int row, int column, CellValue value)
    {
        if (!s.Store.TryGet(row, column, out var cell) || cell.Extra == 0) return;
        // a function this program does not know: what Excel had computed is better than #NAME? (a formula typed here has nothing yet)
        if (value is { Kind: ValueKind.Error, Error: CellError.Name } && cell.Kind is not (CellKind.Blank or CellKind.Error) && s.FormulaOf(cell, row, column) is { } f
            && Formulas.Tokenizer.Tokenize(f).Exists(t => t.Kind == Formulas.TokenKind.Function && Formulas.FunctionLibrary.Find(t.In(f)) is null)) return;
        if (s.Extras[cell.Extra].Info is not ArrayFormula a)
        {
            Result(s, row, column, value.Kind == ValueKind.Array ? value.Array[0, 0] : value);
            return;
        }
        var array = value.Kind == ValueKind.Array ? value.Array : null;
        if (a.Dynamic)
        {
            var now = array is null ? new CellRange(row, column, row, column) : new CellRange(row, column, row + array.GetLength(0) - 1, column + array.GetLength(1) - 1);
            var old = a.At(row, column);
            if (now != old)
            {
                EmptySpill(s, old, now);
                (a.Rows, a.Columns) = (now.Rows, now.Columns);
                s.Store.MarkDirty(row); // its first value may be the same, but the file also says how far it reaches
                s.IsDirty = true;
            }
            if (now != old || !now.IsSingle && s.Arrays.IndexOf(x => x == now) < 0) SetArrays(s, now, now);
        }
        var area = a.At(row, column);
        for (var r = area.Top; r <= area.Bottom; r++)
            for (var c = area.Left; c <= area.Right; c++)
            {
                var v = array is null ? value : r - row < array.GetLength(0) && c - column < array.GetLength(1) ? array[r - row, c - column] : CellValue.Of(CellError.NA);
                Result(s, r, c, v);
            }
    }

    /// <summary>Empties cells a formula filled, except those inside <paramref name="keep"/> and the formula's own.</summary>
    private void EmptySpill(Worksheet s, CellRange area, CellRange keep)
    {
        for (var r = area.Top; r <= area.Bottom; r++)
            for (var c = area.Left; c <= area.Right; c++)
                if ((r != area.Top || c != area.Left) && !keep.Contains(r, c) && !HasOwnFormula(s, r, c)) Result(s, r, c, default);
    }

    private static bool HasOwnFormula(Worksheet s, int row, int column) => s.Store.TryGet(row, column, out var c) && c.Extra != 0 && s.Extras[c.Extra].HasFormula;

    private static void SetArrays(Worksheet s, CellRange? old, CellRange? now)
    {
        var list = s.Arrays;
        if (old is { } o && list.IndexOf(a => a.Top == o.Top && a.Left == o.Left) is >= 0 and var i) list = list.RemoveAt(i);
        s.Arrays = now is { IsSingle: false } n ? list.Add(n) : list;
    }

    private void Result(Worksheet s, int row, int column, CellValue v)
    {
        var exists = s.Store.TryGet(row, column, out var cell);
        if (!exists)
        {
            if (v.IsEmpty) return;
            cell = new Cell(column, DefaultStyle(s, row, column), CellKind.Blank, 0);
        }
        var before = cell;
        var text = cell.Extra != 0 ? s.Extras[cell.Extra].Text : null;
        if (v.Kind == ValueKind.Text)
        {
            if (text == v.Text && cell.Kind == CellKind.Text) return;
            if (cell.Extra == 0) cell.Extra = s.Extras.Add(new CellExtra { Text = v.Text });
            else s.Extras[cell.Extra].Text = v.Text;
            cell.Kind = CellKind.Text;
            cell.Number = 0;
        }
        else
        {
            cell.Kind = v.Kind switch { ValueKind.Number => CellKind.Number, ValueKind.Bool => CellKind.Bool, ValueKind.Error => CellKind.Error, _ => CellKind.Blank };
            cell.Number = v.Kind == ValueKind.Error ? (double)v.Error : v.IsEmpty ? 0 : v.Number;
            if (text is not null) s.Extras[cell.Extra].Text = null;
            if (cell.Extra != 0 && s.Extras[cell.Extra] is { HasFormula: false, Info: null }) cell.Extra = 0;
            if (before.Same(cell)) return;
            if (cell.IsPlainBlank && cell.Style == DefaultStyle(s, row, column))
            {
                s.Store.Remove(row, column); // an emptied spill leaves nothing behind
                Noted();
                return;
            }
        }
        s.Store.Set(row, cell);
        Noted();

        void Noted()
        {
            s.IsDirty = true;
            var at = new CellRange(row, column, row, column);
            _results[s] = _results.TryGetValue(s, out var r) ? r.Union(at) : at;
        }
    }

    // ───────────── cells ─────────────

    private static int DefaultStyle(Worksheet s, int row, int column) => s.Store.Properties(row).StyleId is > 0 and var r ? r - 1 : s.ColumnStyle(column);

    /// <summary>The cell, or an empty one with the format the place has.</summary>
    private static Cell CellAt(Worksheet s, int row, int column) => s.Store.TryGet(row, column, out var c) ? c : new Cell(column, DefaultStyle(s, row, column), CellKind.Blank, 0);

    private CellsChange CellsOf(Worksheet s)
    {
        if (_open!.Changes is [.., CellsChange last] && last.Sheet == s) return last;
        var c = new CellsChange(s);
        _open.Changes.Add(c);
        return c;
    }

    /// <summary>Stores a cell and remembers what was there.</summary>
    private void Put(Worksheet s, int row, in Cell cell)
    {
        var exists = s.Store.TryGet(row, cell.Column, out var old);
        if (exists && old.Same(cell)) return;
        var values = old.Kind != cell.Kind || old.Extra != cell.Extra || !old.Number.Equals(cell.Number);
        if (values) Watch(s, exists ? old.Style : DefaultStyle(s, row, cell.Column));
        var log = CellsOf(s);
        log.Add(row, cell.Column, exists, old);
        if (values) log.TouchesValues();
        PutQuietly(s, row, cell);
    }

    private void Remove(Worksheet s, int row, int column)
    {
        if (!s.Store.TryGet(row, column, out var old)) return;
        if (!old.IsPlainBlank) Watch(s, old.Style);
        var log = CellsOf(s);
        log.Add(row, column, true, old);
        if (!old.IsPlainBlank) log.TouchesValues();
        RemoveQuietly(s, row, column);
    }

    /// <summary>Without remembering. A formula that filled other cells takes its results with it.</summary>
    internal void PutQuietly(Worksheet s, int row, in Cell cell)
    {
        if (s.Arrays.Count > 0 && s.Store.TryGet(row, cell.Column, out var old) && old.Extra != cell.Extra) DropArray(s, row, old);
        s.Store.Set(row, cell);
        if (cell.Extra == 0 || s.Extras[cell.Extra].Info is not ArrayFormula a) return;
        var column = cell.Column;
        s.HadArrays = true;
        if (a.Rows * a.Columns > 1 && s.Arrays.IndexOf(x => x.Top == row && x.Left == column) < 0) SetArrays(s, null, a.At(row, column));
    }

    internal void RemoveQuietly(Worksheet s, int row, int column)
    {
        if (s.Arrays.Count > 0 && s.Store.TryGet(row, column, out var old)) DropArray(s, row, old);
        s.Store.Remove(row, column);
    }

    private void DropArray(Worksheet s, int row, in Cell old)
    {
        if (old.Extra == 0 || s.Extras[old.Extra].Info is not ArrayFormula a) return;
        var column = old.Column;
        if (s.Arrays.IndexOf(x => x.Top == row && x.Left == column) < 0) return;
        var area = a.At(row, column);
        SetArrays(s, area, null);
        EmptySpill(s, area, new CellRange(area.TopLeft));
        if (a.Dynamic) a.Rows = a.Columns = 1;
    }

    /// <summary>
    /// Before rows or columns are put in or cut out: a spill that would be torn gives up its results. They are no contents of their
    /// own — moved or kept with the cut cells they would stay as if somebody had typed them.
    /// </summary>
    internal static void FreeTornSpills(Worksheet s, StructureShift shift)
    {
        foreach (var a in s.Arrays)
        {
            if (!Cuts(shift, a) || !s.Store.TryGet(a.Top, a.Left, out var c) || c.Extra == 0 || s.Extras[c.Extra].Info is not ArrayFormula { Dynamic: true } info) continue;
            s.Workbook.Editor.EmptySpill(s, a, new CellRange(a.TopLeft));
            info.Rows = info.Columns = 1;
            SetArrays(s, a, new CellRange(a.TopLeft));
        }
    }

    /// <summary>Before contents come back to a cell a formula has spilled into since: its results go, or they would be taken for contents and the contents for a result.</summary>
    internal void FreeSpillOver(Worksheet s, int row, int column)
    {
        if (s.ArrayAt(row, column) is not { IsSingle: false } a || a.Top == row && a.Left == column || !s.Store.TryGet(a.Top, a.Left, out var c) || c.Extra == 0 || s.Extras[c.Extra].Info is not ArrayFormula { Dynamic: true } info) return;
        EmptySpill(s, a, new CellRange(a.TopLeft));
        info.Rows = info.Columns = 1;
        SetArrays(s, a, new CellRange(a.TopLeft));
    }

    /// <summary>Reads the list of array formulas from the cells again (after cells went to other places).</summary>
    internal static void FindArrays(Worksheet s)
    {
        if (!s.HadArrays && s.Arrays.Count == 0) return;
        s.HadArrays = true;
        var list = new List<CellRange>();
        foreach (var chunk in s.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
                foreach (var c in chunk.CellsOf(i))
                    if (c.Extra != 0 && s.Extras[c.Extra].Info is ArrayFormula a && a.Rows * a.Columns > 1) list.Add(a.At(chunk.Start + i, c.Column));
        s.Arrays = Seq<CellRange>.Of(list);
    }

    // ───────────── rows and properties ─────────────

    internal static RowData SwapRow(Worksheet s, int row, in RowData data)
    {
        ref var r = ref s.Store.RowRef(row, out _);
        var old = r.Properties;
        r.Height = data.Height;
        r.StyleId = data.StyleId;
        r.Outline = data.Outline;
        r.Flags = data.Flags | (r.Flags & RowFlags.Exists) | RowFlags.Dirty;
        return old;
    }

    private delegate void RowEdit(ref RowData row);

    private void SetRow(Worksheet s, int row, RowEdit edit)
    {
        var old = s.Store.Properties(row).Properties;
        var next = old;
        edit(ref next);
        if (next.SameProperties(old)) return;
        next.Flags |= RowFlags.Exists;
        if (_open!.Changes is not [.., RowsChange log] || log.Sheet != s) _open.Changes.Add(log = new RowsChange(s));
        log.Add(row, old);
        SwapRow(s, row, next);
        s.ResetGeometry();
    }

    private void Set<T>(Worksheet? s, ChangeKind kind, Func<T> get, Action<T> set, T value)
    {
        var old = get();
        if (EqualityComparer<T>.Default.Equals(old, value)) return;
        _open!.Changes.Add(new PropertyChange<T>(s, kind, old, get, set));
        set(value);
    }

    private void SetColumns(Worksheet s, Seq<ColumnInfo> v) => Set(s, ChangeKind.Columns, () => s.Columns, x => { s.Columns = x; s.ResetGeometry(); }, v);
    private void SetMerges(Worksheet s, Seq<CellRange> v) => Set(s, ChangeKind.Merges, () => s.Merges, x => s.Merges = x, v);
    private void SetRules(Worksheet s, Seq<ConditionalFormat> v) => Set(s, ChangeKind.Rules, () => s.Rules, x => s.Rules = x, v);
    private void SetValidations(Worksheet s, Seq<DataValidation> v) => Set(s, ChangeKind.Validations, () => s.Validations, x => s.Validations = x, v);
    private void SetHyperlinks(Worksheet s, Seq<Hyperlink> v) => Set(s, ChangeKind.Hyperlinks, () => s.Hyperlinks, x => s.Hyperlinks = x, v);
    private void SetNotes(Worksheet s, Seq<CellNote> v) => Set(s, ChangeKind.Notes, () => s.Notes, x => s.Notes = x, v);
    private void SetComments(Worksheet s, Seq<ThreadedComment> v) => Set(s, ChangeKind.Notes, () => s.Comments, x => s.Comments = x, v);
    private void SetTables(Worksheet s, Seq<SheetTable> v)
    {
        foreach (var t in s.Tables)
            if (v.IndexOf(x => x.Id == t.Id) < 0) _open!.TablesGone.Add(t.Name);
        Set(s, ChangeKind.Tables, () => s.Tables, x => s.Tables = x, v);
    }
    private void SetPivots(Worksheet s, Seq<PivotArea> v) => Set(s, ChangeKind.Tables, () => s.Pivots, x => s.Pivots = x, v);
    private void SetFilter(Worksheet s, AutoFilter? v) => Set(s, ChangeKind.Filter, () => s.Filter, x => s.Filter = x, v);
    private void SetDrawings(Worksheet s, Seq<SheetDrawing> v) => Set(s, ChangeKind.Drawings, () => s.Drawings, x => s.Drawings = x, v);
    private void SetSparklines(Worksheet s, Seq<SparklineGroup> v) => Set(s, ChangeKind.Sparklines, () => s.Sparklines, x => s.Sparklines = x, v);
    private void SetNames(Seq<DefinedName> v) => Set(null, ChangeKind.Names, () => _book.Names, x => _book.Names = x, v);

    // ───────────── automatic row heights and column widths ─────────────

    /// <summary>A number or date that was put into a too narrow column makes it wider, so nobody has to look at ####. A width set by hand stays.</summary>
    private void WidenColumns(UndoStep step)
    {
        if (_book.Measurer is not { } measurer || step.Structure) return;
        var need = new Dictionary<(Worksheet Sheet, int Column), double>();
        var left = 2000;
        foreach (var c in step.Changes)
        {
            if (c is not CellsChange cells || (c.Kind & ChangeKind.Values) == 0 || c.Sheet!.Index < 0) continue;
            foreach (var (row, column) in cells.Places)
            {
                if (left-- <= 0) break;
                var s = c.Sheet;
                if (!s.Store.TryGet(row, column, out var cell) || cell.Kind != CellKind.Number || s.Column(column) is { Hidden: true } or { CustomWidth: true, BestFit: false } || s.MergeAt(row, column) is not null) continue;
                if (_book.Styles[cell.Style].Alignment is { ShrinkToFit: true } or { Rotation: not 0 } || _book.Styles.FormatOf(cell.Style).HasGeneral) continue; // General numbers lose decimals instead, as in Excel
                var width = measurer.ColumnWidth(s, column, row, row);
                if (width + ColumnWidths.Padding(_book.DigitWidth) > s.ColumnPixels(column)) need[(s, column)] = Math.Max(width, need.GetValueOrDefault((s, column)));
            }
        }
        foreach (var ((s, column), width) in need) SetColumns(s, EachColumn(s.Columns, column, column, i => i with { Width = WidthFor(width), CustomWidth = true, BestFit = true }));
    }

    /// <summary>A column's width in the file for content of some pixels.</summary>
    private double WidthFor(double pixels) => Math.Min(ColumnWidths.ToWidth((int)Math.Ceiling(pixels) + ColumnWidths.Padding(_book.DigitWidth), _book.DigitWidth), 255.7);

    /// <summary>Rows nobody sized follow their content after an edit, like in Excel.</summary>
    private void FitRows(UndoStep step)
    {
        if (_book.Measurer is null) return;
        var rows = new Dictionary<Worksheet, SortedSet<int>>();
        foreach (var c in step.Changes)
        {
            if (c is not CellsChange cells) continue;
            if (!rows.TryGetValue(c.Sheet!, out var set)) rows[c.Sheet!] = set = [];
            foreach (var (row, _) in cells.Places)
                if (set.Count < 2000) set.Add(row);
        }
        foreach (var (s, set) in rows) FitRows(s, set);
    }

    private void FitRows(Worksheet s, IEnumerable<int> rows)
    {
        if (_book.Measurer is not { } measurer) return;
        foreach (var row in rows)
        {
            if (s.HasCustomHeight(row) || s.IsRowHidden(row)) continue;
            var h = measurer.RowHeight(s, row);
            if (Math.Abs(h - s.RowHeight(row)) > 0.01) SetRow(s, row, (ref RowData r) => r.Height = (float)h);
        }
    }
}
