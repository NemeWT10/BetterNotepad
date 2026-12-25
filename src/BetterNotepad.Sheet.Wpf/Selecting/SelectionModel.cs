using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf.Selecting;

/// <summary>What selecting has to know about the cells of a sheet.</summary>
public interface ICellProbe
{
    /// <summary>A value or a formula (not only a format).</summary>
    bool HasContent(int row, int column);

    /// <summary>The next cell with content going down / up (<paramref name="step"/> 1 / -1) in a column, -1 = none.</summary>
    int NextInColumn(int row, int column, int step);

    /// <summary>The next cell with content going right / left in a row, -1 = none.</summary>
    int NextInRow(int row, int column, int step);

    /// <summary>The merged block a cell belongs to, null = none.</summary>
    CellRange? MergeAt(int row, int column);

    /// <summary>Merged blocks that touch a range.</summary>
    IEnumerable<CellRange> MergesIn(CellRange range);

    /// <summary>The area with cells that hold something, null for an empty sheet.</summary>
    CellRange? Used { get; }

    /// <summary>The block of filled cells around a cell (Ctrl+A, sorting).</summary>
    CellRange Region(int row, int column);
}

/// <summary>
/// What is selected on a sheet: one or more ranges, the active cell inside one of them (it takes what is typed) and the corner
/// that moves while the last range is extended. No drawing and no input here, only Excel's rules.
/// </summary>
public sealed class SelectionModel
{
    private readonly List<CellRange> _ranges = [new CellRange(0, 0, 0, 0)];
    private ICellProbe _cells;
    private AxisMap _rows, _columns;

    public SelectionModel(ICellProbe cells, AxisMap rows, AxisMap columns) => (_cells, _rows, _columns) = (cells, rows, columns);

    /// <summary>Anything about the selection changed.</summary>
    public event Action? Changed;

    public IReadOnlyList<CellRange> Ranges => _ranges;

    /// <summary>The range the active cell is in; extending works on it.</summary>
    public int ActiveRange { get; private set; }

    public CellRange Current => _ranges[ActiveRange];

    /// <summary>The cell that takes the input (the top left one of a merged block).</summary>
    public CellRef Active { get; private set; }

    /// <summary>The corner that moves when the range is extended.</summary>
    public CellRef Cursor { get; private set; }

    /// <summary>One cell (or one merged block) is selected.</summary>
    public bool IsSingleCell => _ranges.Count == 1 && (_ranges[0].IsSingle || _cells.MergeAt(Active.Row, Active.Column) == _ranges[0]);

    public static bool IsWholeRows(CellRange r) => r.Left == 0 && r.Right == CellRef.MaxColumns - 1;

    public static bool IsWholeColumns(CellRange r) => r.Top == 0 && r.Bottom == CellRef.MaxRows - 1;

    /// <summary>The sizes changed, or another sheet took the place.</summary>
    public void SetSheet(ICellProbe cells, AxisMap rows, AxisMap columns) => (_cells, _rows, _columns) = (cells, rows, columns);

    public bool Contains(int row, int column)
    {
        foreach (var r in _ranges)
            if (r.Contains(row, column)) return true;
        return false;
    }

    // ───────────── setting ─────────────

    public void Select(CellRef cell) => Select(new CellRange(cell), cell);

    /// <summary>One range; the active cell is its top left corner unless said otherwise.</summary>
    public void Select(CellRange range, CellRef? active = null)
    {
        _ranges.Clear();
        _ranges.Add(Whole(range));
        ActiveRange = 0;
        SetActive(active ?? range.TopLeft, range);
        Changed?.Invoke();
    }

    public void Select(IReadOnlyList<CellRange> ranges, CellRef active)
    {
        if (ranges.Count == 0) ranges = [new CellRange(active)];
        _ranges.Clear();
        foreach (var r in ranges) _ranges.Add(Whole(r));
        ActiveRange = Math.Max(0, _ranges.FindIndex(r => r.Contains(active.Row, active.Column)));
        if (!Current.Contains(active.Row, active.Column)) active = Current.TopLeft;
        SetActive(active, Current);
        Changed?.Invoke();
    }

    /// <summary>Ctrl + click: one more range; a click on a selected cell takes it out again.</summary>
    public void Add(CellRange range, bool toggle)
    {
        range = Whole(range);
        if (toggle && Contains(range.Top, range.Left))
        {
            if (_ranges.Count > 1 || _ranges[0] != range) Remove(range);
            return;
        }
        _ranges.Add(range);
        ActiveRange = _ranges.Count - 1;
        SetActive(range.TopLeft, range);
        Changed?.Invoke();
    }

    private void Remove(CellRange hole)
    {
        List<CellRange> left = [];
        foreach (var r in _ranges)
        {
            if (!r.Intersects(hole))
            {
                left.Add(r);
                continue;
            }
            if (r.Top < hole.Top) left.Add(r with { Bottom = hole.Top - 1 });
            if (r.Bottom > hole.Bottom) left.Add(r with { Top = hole.Bottom + 1 });
            int top = Math.Max(r.Top, hole.Top), bottom = Math.Min(r.Bottom, hole.Bottom);
            if (r.Left < hole.Left) left.Add(new CellRange(top, r.Left, bottom, hole.Left - 1));
            if (r.Right > hole.Right) left.Add(new CellRange(top, hole.Right + 1, bottom, r.Right));
        }
        if (left.Count == 0) return; // something is always selected
        _ranges.Clear();
        _ranges.AddRange(left);
        ActiveRange = _ranges.Count - 1;
        SetActive(Current.TopLeft, Current);
        Changed?.Invoke();
    }

    /// <summary>Shift + click, dragging: the last range reaches from the active cell to this one.</summary>
    public void ExtendTo(CellRef cursor, bool wholeRows = false, bool wholeColumns = false)
    {
        var r = CellRange.Between(Active, cursor);
        if (wholeRows) r = r with { Left = 0, Right = CellRef.MaxColumns - 1 };
        if (wholeColumns) r = r with { Top = 0, Bottom = CellRef.MaxRows - 1 };
        r = Whole(r);
        if (r == Current && cursor == Cursor) return;
        _ranges[ActiveRange] = r;
        Cursor = cursor;
        Changed?.Invoke();
    }

    private void SetActive(CellRef cell, CellRange range)
    {
        Active = _cells.MergeAt(cell.Row, cell.Column)?.TopLeft ?? cell;
        Cursor = Active == range.TopLeft ? new CellRef(range.Bottom, range.Right) : range.TopLeft;
        if (range.IsSingle) Cursor = Active;
    }

    /// <summary>Grows a range until no merged block is cut (whole rows and columns may cut them).</summary>
    private CellRange Whole(CellRange r)
    {
        if (IsWholeRows(r) || IsWholeColumns(r)) return r;
        for (var again = true; again;)
        {
            again = false;
            foreach (var m in _cells.MergesIn(r))
            {
                var u = r.Union(m);
                if (u == r) continue;
                r = u;
                again = true;
                break;
            }
        }
        return r;
    }

    // ───────────── moving ─────────────

    /// <summary>Arrow keys: by one cell, or with <paramref name="toEdge"/> (Ctrl) to the edge of the data.</summary>
    public void Move(int dRow, int dColumn, bool extend, bool toEdge)
    {
        if (extend)
        {
            ExtendTo(Step(EdgeOfMerge(Cursor, dRow, dColumn), dRow, dColumn, toEdge), IsWholeRows(Current) && dColumn == 0, IsWholeColumns(Current) && dRow == 0);
            return;
        }
        Select(Step(EdgeOfMerge(Active, dRow, dColumn), dRow, dColumn, toEdge));
    }

    /// <summary>By a number of visible rows / columns (Page Up, Page Down).</summary>
    public void MovePage(int rows, int columns, bool extend)
    {
        var from = extend ? Cursor : Active;
        var to = new CellRef(Skip(_rows, from.Row, rows), Skip(_columns, from.Column, columns));
        if (extend) ExtendTo(to, IsWholeRows(Current), IsWholeColumns(Current));
        else Select(to);
    }

    private static int Skip(AxisMap axis, int from, int by)
    {
        if (by == 0) return from;
        // through the distance, so it does not matter how many are hidden between
        for (var i = 0; i < Math.Abs(by); i++)
        {
            var n = by > 0 ? axis.Next(from) : axis.Previous(from);
            if (n < 0) break;
            from = n;
        }
        return from;
    }

    private CellRef EdgeOfMerge(CellRef c, int dRow, int dColumn) =>
        _cells.MergeAt(c.Row, c.Column) is not { } m ? c : new CellRef(dRow > 0 ? m.Bottom : dRow < 0 ? m.Top : c.Row, dColumn > 0 ? m.Right : dColumn < 0 ? m.Left : c.Column);

    private CellRef Step(CellRef c, int dRow, int dColumn, bool toEdge)
    {
        if (toEdge) return dRow != 0 ? c with { Row = RowEdge(c, dRow) } : c with { Column = ColumnEdge(c, dColumn) };
        var row = dRow == 0 ? c.Row : dRow > 0 ? _rows.Next(c.Row) : _rows.Previous(c.Row);
        var column = dColumn == 0 ? c.Column : dColumn > 0 ? _columns.Next(c.Column) : _columns.Previous(c.Column);
        if (row < 0 || column < 0) return c;
        return new CellRef(row, column);
    }

    private int RowEdge(CellRef c, int step)
    {
        int Next(int r) => step > 0 ? _rows.Next(r) : _rows.Previous(r);
        var next = Next(c.Row);
        if (next < 0) return c.Row;
        if (_cells.HasContent(c.Row, c.Column) && _cells.HasContent(next, c.Column))
        {
            // to the last filled one in a row
            for (var after = Next(next); after >= 0 && _cells.HasContent(after, c.Column); after = Next(after)) next = after;
            return next;
        }
        var filled = _cells.NextInColumn(c.Row, c.Column, step);
        while (filled >= 0 && _rows.IsHidden(filled)) filled = _cells.NextInColumn(filled, c.Column, step);
        return filled >= 0 ? filled : step > 0 ? _rows.Last() : Math.Max(0, _rows.First());
    }

    private int ColumnEdge(CellRef c, int step)
    {
        int Next(int r) => step > 0 ? _columns.Next(r) : _columns.Previous(r);
        var next = Next(c.Column);
        if (next < 0) return c.Column;
        if (_cells.HasContent(c.Row, c.Column) && _cells.HasContent(c.Row, next))
        {
            for (var after = Next(next); after >= 0 && _cells.HasContent(c.Row, after); after = Next(after)) next = after;
            return next;
        }
        var filled = _cells.NextInRow(c.Row, c.Column, step);
        while (filled >= 0 && _columns.IsHidden(filled)) filled = _cells.NextInRow(c.Row, filled, step);
        return filled >= 0 ? filled : step > 0 ? _columns.Last() : Math.Max(0, _columns.First());
    }

    /// <summary>
    /// Enter / Tab: with one cell selected the next cell; inside a bigger selection the active cell wanders through it, range by
    /// range, and the ranges stay.
    /// </summary>
    /// <param name="byColumn">Tab goes along the row first, Enter down the column first.</param>
    public void Cycle(bool byColumn, bool backwards)
    {
        if (IsSingleCell)
        {
            Move(byColumn ? 0 : backwards ? -1 : 1, byColumn ? backwards ? -1 : 1 : 0, extend: false, toEdge: false);
            return;
        }
        var (range, cell) = (ActiveRange, Active);
        for (var guard = 0; guard < 1_000_000; guard++)
        {
            (range, cell) = NextInside(range, cell, byColumn, backwards);
            if (cell == Active) break;
            // the covered cells of a merged block take no input
            if (_cells.MergeAt(cell.Row, cell.Column) is not { } m || m.TopLeft == cell) break;
        }
        ActiveRange = range;
        Active = cell;
        Cursor = Current.TopLeft == cell ? new CellRef(Current.Bottom, Current.Right) : Current.TopLeft;
        Changed?.Invoke();
    }

    private (int, CellRef) NextInside(int range, CellRef c, bool byColumn, bool backwards)
    {
        var r = _ranges[range];
        int row = c.Row, column = c.Column;
        int Ahead(AxisMap axis, int i) => backwards ? axis.Previous(i) : axis.Next(i);
        int Start(AxisMap axis, int from, int to) => backwards ? axis.IsHidden(to) ? Math.Max(from, axis.Previous(to)) : to : axis.IsHidden(from) ? axis.Next(from) is var n && n >= 0 && n <= to
            ? n : from : from;
        if (byColumn)
        {
            column = Ahead(_columns, column);
            if (column >= r.Left && column <= r.Right) return (range, new CellRef(row, column));
            column = Start(_columns, r.Left, r.Right);
            row = Ahead(_rows, row);
            if (row >= r.Top && row <= r.Bottom) return (range, new CellRef(row, column));
        }
        else
        {
            row = Ahead(_rows, row);
            if (row >= r.Top && row <= r.Bottom) return (range, new CellRef(row, column));
            row = Start(_rows, r.Top, r.Bottom);
            column = Ahead(_columns, column);
            if (column >= r.Left && column <= r.Right) return (range, new CellRef(row, column));
        }
        range = (range + (backwards ? _ranges.Count - 1 : 1)) % _ranges.Count;
        r = _ranges[range];
        return (range, new CellRef(Start(_rows, r.Top, r.Bottom), Start(_columns, r.Left, r.Right)));
    }

    /// <summary>Ctrl + .: the active cell goes to the next corner of the range, clockwise.</summary>
    public void NextCorner()
    {
        var r = Current;
        CellRef[] corners = [new(r.Top, r.Left), new(r.Top, r.Right), new(r.Bottom, r.Right), new(r.Bottom, r.Left)];
        var at = Array.IndexOf(corners, Active);
        Active = corners[(at + 1) % 4];
        Cursor = new CellRef(Active.Row == r.Top ? r.Bottom : r.Top, Active.Column == r.Left ? r.Right : r.Left);
        Changed?.Invoke();
    }

    public void SelectAll() => SelectKeepingActive(new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1));

    /// <summary>Ctrl + A: the block of data around the active cell, and when it is already selected (or there is none) the whole sheet.</summary>
    public void SelectRegionOrAll()
    {
        var region = Whole(_cells.Region(Active.Row, Active.Column));
        if (region.IsSingle || (_ranges.Count == 1 && _ranges[0] == region)) SelectAll();
        else SelectKeepingActive(region);
    }

    public void SelectRegion() => SelectKeepingActive(Whole(_cells.Region(Active.Row, Active.Column)));

    /// <summary>Ctrl + Space / Shift + Space: every range grows to whole columns / rows.</summary>
    public void SelectWhole(bool columns)
    {
        for (var i = 0; i < _ranges.Count; i++)
            _ranges[i] = columns ? _ranges[i] with { Top = 0, Bottom = CellRef.MaxRows - 1 } : _ranges[i] with { Left = 0, Right = CellRef.MaxColumns - 1 };
        Changed?.Invoke();
    }

    private void SelectKeepingActive(CellRange r)
    {
        var active = Active;
        _ranges.Clear();
        _ranges.Add(r);
        ActiveRange = 0;
        Active = active;
        Cursor = new CellRef(active.Row - r.Top <= r.Bottom - active.Row ? r.Bottom : r.Top, active.Column - r.Left <= r.Right - active.Column ? r.Right : r.Left);
        Changed?.Invoke();
    }

    /// <summary>Ranges without overlaps, for sums and counts (a cell selected twice counts once).</summary>
    public static List<CellRange> Disjoint(IReadOnlyList<CellRange> ranges)
    {
        List<CellRange> done = [];
        foreach (var r in ranges)
        {
            List<CellRange> parts = [r];
            foreach (var d in done.ToArray())
            {
                List<CellRange> next = [];
                foreach (var p in parts)
                {
                    if (!p.Intersects(d))
                    {
                        next.Add(p);
                        continue;
                    }
                    if (p.Top < d.Top) next.Add(p with { Bottom = d.Top - 1 });
                    if (p.Bottom > d.Bottom) next.Add(p with { Top = d.Bottom + 1 });
                    int top = Math.Max(p.Top, d.Top), bottom = Math.Min(p.Bottom, d.Bottom);
                    if (p.Left < d.Left) next.Add(new CellRange(top, p.Left, bottom, d.Left - 1));
                    if (p.Right > d.Right) next.Add(new CellRange(top, d.Right + 1, bottom, p.Right));
                }
                parts = next;
            }
            done.AddRange(parts);
        }
        return done;
    }
}
