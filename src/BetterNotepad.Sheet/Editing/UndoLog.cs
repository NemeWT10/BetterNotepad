using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Editing;

/// <summary>
/// One reversible change. It keeps only what is different on the other side; swapping exchanges that with the workbook, so the same
/// object serves undo and redo.
/// </summary>
internal abstract class Change(Worksheet? sheet, ChangeKind kind)
{
    public Worksheet? Sheet { get; } = sheet;
    public ChangeKind Kind { get; protected set; } = kind;

    /// <summary>Exchanges the kept state with the present one. Undo goes through a step backwards, redo forwards.</summary>
    public abstract void Swap(bool undo);

    public virtual CellRange Range => new(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1);

    /// <summary>Rough size, to keep the history small.</summary>
    public virtual long Bytes => 64;
}

/// <summary>Cells that were set or removed.</summary>
internal sealed class CellsChange(Worksheet sheet) : Change(sheet, ChangeKind.Formats)
{
    private struct Entry
    {
        public Cell Cell;
        /// <summary>The row; complemented when there was no cell.</summary>
        public int Row;
        /// <summary>It showed a result spilled from another cell: only its look belongs to the history.</summary>
        public bool Result;
    }

    private Entry[] _entries = new Entry[4];
    private int _count;
    private int _top = int.MaxValue, _left = int.MaxValue, _bottom = -1, _right = -1;

    public void Add(int row, int column, bool existed, in Cell old)
    {
        if (_count == _entries.Length) Array.Resize(ref _entries, _count * 2);
        ref var e = ref _entries[_count++];
        e.Cell = old;
        if (!existed) e.Cell.Column = column;
        e.Row = existed ? row : ~row;
        e.Result = existed && sheet.Arrays.Count > 0 && WorkbookEditor.IsResult(sheet, row, column);
        _top = Math.Min(_top, row);
        _bottom = Math.Max(_bottom, row);
        _left = Math.Min(_left, column);
        _right = Math.Max(_right, column);
    }

    /// <summary>Values or formulas are different, not only formats.</summary>
    public void TouchesValues() => Kind |= ChangeKind.Values;

    public void Trim()
    {
        if (_entries.Length > _count + 8) Array.Resize(ref _entries, _count);
    }

    public override CellRange Range => new(_top, _left, _bottom, _right);

    public override long Bytes => _entries.Length * 32L;

    public IEnumerable<(int Row, int Column)> Places
    {
        get
        {
            for (var i = 0; i < _count; i++) yield return (_entries[i].Row < 0 ? ~_entries[i].Row : _entries[i].Row, _entries[i].Cell.Column);
        }
    }

    public override void Swap(bool undo)
    {
        var editor = Sheet!.Workbook.Editor;
        for (var k = 0; k < _count; k++)
        {
            ref var e = ref _entries[undo ? _count - 1 - k : k];
            var row = e.Row < 0 ? ~e.Row : e.Row;
            var column = e.Cell.Column;
            if (!e.Result && e.Row >= 0 && Sheet.Arrays.Count > 0 && !e.Cell.IsPlainBlank) editor.FreeSpillOver(Sheet, row, column);
            var exists = Sheet.Store.TryGet(row, column, out var now);
            var result = exists && Sheet.Arrays.Count > 0 && WorkbookEditor.IsResult(Sheet, row, column);
            if (e.Result) e.Cell = result ? now with { Style = e.Cell.Style } : new Cell(column, e.Cell.Style, CellKind.Blank, 0);
            if (e.Row < 0) editor.RemoveQuietly(Sheet, row, column);
            else editor.PutQuietly(Sheet, row, e.Cell);
            e.Cell = now;
            if (!exists) e.Cell.Column = column;
            e.Row = exists ? row : ~row;
            e.Result = result;
        }
    }
}

/// <summary>All cells of many rows (sorting): whole rows change places, which is much less work than cell by cell.</summary>
internal sealed class RowCellsChange(Worksheet sheet, CellRange range, List<(int Row, Cell[] Cells)> rows) : Change(sheet, ChangeKind.Values | ChangeKind.Formats)
{
    public override CellRange Range => range;

    public override long Bytes => rows.Sum(r => 48 + r.Cells.Length * 16L);

    /// <summary>Puts the kept cells in and keeps the present ones; also does the change the first time.</summary>
    public override void Swap(bool undo)
    {
        for (var i = 0; i < rows.Count; i++)
        {
            var (row, cells) = rows[i];
            var now = Sheet!.Store.Row(row).ToArray();
            Sheet.Store.SetRow(row, cells);
            rows[i] = (row, now);
        }
        WorkbookEditor.FindArrays(Sheet!);
    }
}

/// <summary>Heights, visibility, outline and formats of rows.</summary>
internal sealed class RowsChange(Worksheet sheet) : Change(sheet, ChangeKind.Rows)
{
    private readonly List<(int Row, RowData Data)> _rows = [];

    public void Add(int row, in RowData old) => _rows.Add((row, old));

    public override CellRange Range => new(_rows.Min(r => r.Row), 0, _rows.Max(r => r.Row), CellRef.MaxColumns - 1);

    public override long Bytes => _rows.Count * 32L;

    public override void Swap(bool undo)
    {
        for (var k = 0; k < _rows.Count; k++)
        {
            var i = undo ? _rows.Count - 1 - k : k;
            var (row, data) = _rows[i];
            _rows[i] = (row, WorkbookEditor.SwapRow(Sheet!, row, data));
        }
        Sheet!.ResetGeometry();
    }
}

/// <summary>Rows put in or cut out; cut rows are kept as they were stored.</summary>
internal sealed class RowShift : Change
{
    private readonly int _at, _count;
    private List<Chunk>? _cut;
    /// <summary>Which saving the cut rows' places in the file belong to.</summary>
    private int _generation;

    /// <summary>Does the change as well.</summary>
    public RowShift(Worksheet sheet, int at, int count, bool insert) : base(sheet, ChangeKind.Structure | ChangeKind.Values)
    {
        (_at, _count) = (at, count);
        WorkbookEditor.FreeTornSpills(sheet, StructureShift.OfRows(at, insert ? count : -count));
        if (insert) sheet.Store.InsertRows(at, count);
        else _cut = sheet.Store.DeleteRows(at, count);
        _generation = sheet.Generation;
        sheet.ResetGeometry();
        WorkbookEditor.FindArrays(sheet);
    }

    public override void Swap(bool undo)
    {
        WorkbookEditor.FreeTornSpills(Sheet!, StructureShift.OfRows(_at, _cut is null ? -_count : _count));
        if (_cut is null)
        {
            _cut = Sheet!.Store.DeleteRows(_at, _count);
            _generation = Sheet.Generation;
        }
        else
        {
            // the file was written meanwhile: these rows are no longer in it
            if (_generation != Sheet!.Generation)
                foreach (var c in _cut)
                    foreach (ref var r in c.Rows.AsSpan(0, c.RowCount)) (r.Source, r.Flags) = (0, r.Flags | RowFlags.Dirty);
            Sheet.Store.InsertRows(_at, _count, _cut);
            _cut = null;
        }
        Sheet.ResetGeometry();
        WorkbookEditor.FindArrays(Sheet);
    }

    public override long Bytes => _cut is null ? 64 : _cut.Sum(c => c.Cells.Length * 16L + c.Rows.Length * 28L);
}

/// <summary>Columns put in or cut out of all rows; the cut cells are kept.</summary>
internal sealed class ColumnShift : Change
{
    private readonly int _at, _count;
    private List<(int Row, Cell[] Cells)>? _cut;

    public ColumnShift(Worksheet sheet, int at, int count, bool insert) : base(sheet, ChangeKind.Structure | ChangeKind.Values)
    {
        (_at, _count) = (at, count);
        if (insert) Insert([]);
        else Delete();
        WorkbookEditor.FindArrays(sheet);
    }

    public override void Swap(bool undo)
    {
        if (_cut is { } cut) Insert(cut);
        else Delete();
        WorkbookEditor.FindArrays(Sheet!);
    }

    private void Insert(List<(int Row, Cell[] Cells)> cut)
    {
        WorkbookEditor.FreeTornSpills(Sheet!, StructureShift.OfColumns(_at, _count));
        var store = Sheet!.Store;
        foreach (var chunk in store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
            {
                var cells = chunk.Cells.AsSpan(chunk.Rows[i].Offset, chunk.Rows[i].Count);
                var from = CellStore.LowerBound(cells, _at);
                for (var k = from; k < cells.Length; k++) cells[k].Column += _count;
                if (from < cells.Length) chunk.Rows[i].Flags |= RowFlags.Dirty;
            }
        foreach (var (row, cells) in cut)
            foreach (var c in cells) store.Set(row, c);
        _cut = null;
        Sheet.ResetGeometry();
    }

    private void Delete()
    {
        WorkbookEditor.FreeTornSpills(Sheet!, StructureShift.OfColumns(_at, -_count));
        var cut = new List<(int, Cell[])>();
        foreach (var chunk in Sheet!.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
            {
                ref var r = ref chunk.Rows[i];
                var cells = chunk.Cells.AsSpan(r.Offset, r.Count);
                int from = CellStore.LowerBound(cells, _at), to = CellStore.LowerBound(cells, _at + _count);
                if (from == cells.Length) continue;
                if (to > from) cut.Add((chunk.Start + i, cells[from..to].ToArray()));
                for (var k = to; k < cells.Length; k++) cells[k].Column -= _count;
                cells[to..].CopyTo(cells[from..]);
                r.Count -= (ushort)(to - from);
                r.Flags |= RowFlags.Dirty;
            }
        _cut = cut;
        Sheet.ResetGeometry();
    }

    public override long Bytes => _cut is null ? 64 : _cut.Sum(c => 40 + c.Cells.Length * 16L);
}

/// <summary>Named styles and the formats based on them.</summary>
internal sealed class StylesChange(StyleTable styles, CellStyle[] items, Seq<NamedStyle> named) : Change(null, ChangeKind.Styles | ChangeKind.Formats)
{
    private (CellStyle[] Items, Seq<NamedStyle> Named) _other = (items, named);

    public override long Bytes => _other.Items.Length * 16L;

    /// <summary>Also does the change the first time.</summary>
    public override void Swap(bool undo)
    {
        _other = styles.Swap(_other.Items, _other.Named);
    }
}

/// <summary>Any property that is replaced as a whole (merged cells, rules, names…): the old value is kept, not a copy.</summary>
internal sealed class PropertyChange<T>(Worksheet? sheet, ChangeKind kind, T other, Func<T> get, Action<T> set) : Change(sheet, kind)
{
    private T _other = other;

    public override void Swap(bool undo)
    {
        var now = get();
        set(_other);
        _other = now;
    }
}

/// <summary>What one command did.</summary>
internal sealed class UndoStep(string action)
{
    public string Action { get; } = action;
    public List<Change> Changes { get; } = [];
    /// <summary>Stands for the workbook as it is after this step; can be kept without keeping the step.</summary>
    public object State { get; private set; } = new();

    /// <summary>The step does more now: the workbook after it is another one than before.</summary>
    public void Grow() => State = new object();

    /// <summary>
    /// Cells went to other places or formulas were rewritten: dependencies have to be read again, and what to compute is listed by
    /// the places before (for undo) and after, because the places in the changes themselves are of a moment in between.
    /// </summary>
    public bool Structure { get; set; }
    /// <summary>Formulas or sheets changed so that dependencies have to be read again, but every place in the changes is right.</summary>
    public bool Rewritten { get; set; }
    public List<(Worksheet Sheet, CellRange Range)> Before { get; } = [];
    public List<(Worksheet Sheet, CellRange Range)> After { get; } = [];
    /// <summary>What was put in or taken out, in this order.</summary>
    public List<(Worksheet Sheet, StructureShift Shift)> Shifts { get; } = [];
    /// <summary>Names of tables that were taken off a sheet in this step; some may stand elsewhere now.</summary>
    public HashSet<string> TablesGone { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Several commands in one step.</summary>
    public int Edits { get; set; }

    public long Bytes => Changes.Sum(c => c.Bytes);

    public void Swap(bool undo)
    {
        if (undo)
            for (var i = Changes.Count - 1; i >= 0; i--) Changes[i].Swap(true);
        else
            foreach (var c in Changes) c.Swap(false);
    }
}
