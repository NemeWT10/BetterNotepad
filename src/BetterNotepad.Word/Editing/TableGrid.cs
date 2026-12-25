using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>A cell with its place in the grid of columns; vertically merged cells know their whole height.</summary>
public readonly record struct GridCell(int Row, int Cell, int Column, int Span, int TopRow, int Rows)
{
    public int EndColumn => Column + Span;
}

/// <summary>Where every cell of a table lies: rows may have different cells, spans and gaps, so a cell index is not a column.</summary>
public sealed class TableGrid
{
    private readonly GridCell[][] _rows;

    public TableGrid(Table table)
    {
        Table = table;
        _rows = new GridCell[table.Rows.Length][];
        for (var r = 0; r < _rows.Length; r++)
        {
            var row = table.Rows[r];
            var cells = _rows[r] = new GridCell[row.Cells.Length];
            var column = row.Props.GridBefore;
            for (var c = 0; c < cells.Length; c++)
            {
                cells[c] = new GridCell(r, c, column, row.Cells[c].Props.Span, r, 1);
                column += row.Cells[c].Props.Span;
            }
            Columns = Math.Max(Columns, column + row.Props.GridAfter);
        }
        // vertical merges: from every "restart" down through the "continue" cells with the same columns
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _rows[r].Length; c++)
            {
                if (table.Rows[r].Cells[c].Props.Merge != VerticalMerge.Restart) continue;
                var top = _rows[r][c];
                var group = new List<(int Row, int Cell)> { (r, c) };
                for (var n = r + 1; n < _rows.Length; n++)
                {
                    var i = Array.FindIndex(_rows[n], x => x.Column == top.Column && x.Span == top.Span);
                    if (i < 0 || table.Rows[n].Cells[i].Props.Merge != VerticalMerge.Continue) break;
                    group.Add((n, i));
                }
                foreach (var (gr, gc) in group) _rows[gr][gc] = _rows[gr][gc] with { TopRow = r, Rows = group.Count };
            }
    }

    public Table Table { get; }

    /// <summary>Number of grid columns the rows really use (w:tblGrid may say something else).</summary>
    public int Columns { get; }

    public IReadOnlyList<GridCell> Row(int row) => _rows[row];

    public GridCell this[int row, int cell] => _rows[row][cell];

    /// <summary>The cell covering a grid column in a row, null in a gap.</summary>
    public GridCell? At(int row, int column)
    {
        foreach (var c in _rows[row])
            if (column >= c.Column && column < c.EndColumn) return c;
        return null;
    }

    /// <summary>The cells between two corners, grown until no merged cell sticks out.</summary>
    public CellBlock Between(int row1, int cell1, int row2, int cell2)
    {
        GridCell a = _rows[row1][cell1], b = _rows[row2][cell2];
        int top = Math.Min(a.TopRow, b.TopRow), bottom = Math.Max(a.TopRow + a.Rows, b.TopRow + b.Rows), left = Math.Min(a.Column, b.Column), right = Math.Max(a.EndColumn, b.EndColumn);
        for (var grown = true; grown;)
        {
            grown = false;
            for (var r = top; r < bottom; r++)
                foreach (var c in _rows[r])
                {
                    if (c.Column >= right || c.EndColumn <= left) continue;
                    if (c.Column >= left && c.EndColumn <= right && c.TopRow >= top && c.TopRow + c.Rows <= bottom) continue;
                    left = Math.Min(left, c.Column);
                    right = Math.Max(right, c.EndColumn);
                    top = Math.Min(top, c.TopRow);
                    bottom = Math.Max(bottom, c.TopRow + c.Rows);
                    grown = true;
                }
        }
        return new CellBlock(this, top, bottom, left, right);
    }

    /// <summary>Column widths in twips, as many as there are columns: from the grid, else from the cells, else equal.</summary>
    public int[] Widths(int available = 9072)
    {
        var w = new int[Columns];
        for (var i = 0; i < w.Length; i++) w[i] = i < Table.Grid.Length ? Table.Grid[i] : 0;
        if (Array.TrueForAll(w, x => x > 0)) return w;
        foreach (var row in _rows)
            foreach (var c in row)
                if (c.Span == 1 && w[c.Column] <= 0 && Table.Rows[c.Row].Cells[c.Cell].Props.Width is { Type: "dxa", Value: > 0 } cw) w[c.Column] = cw.Value;
        var missing = w.Count(x => x <= 0);
        var each = missing == 0 ? 0 : Math.Max(200, (available - w.Where(x => x > 0).Sum()) / missing);
        for (var i = 0; i < w.Length; i++)
            if (w[i] <= 0) w[i] = each;
        return w;
    }
}

/// <summary>A rectangle of cells: rows <c>Top…Bottom</c> and grid columns <c>Left…Right</c> (ends exclusive).</summary>
public readonly record struct CellBlock(TableGrid Grid, int Top, int Bottom, int Left, int Right)
{
    public bool IsWholeTable => Top == 0 && Bottom == Grid.Table.Rows.Length && Left == 0 && Right >= Grid.Columns;

    /// <summary>All cells in it, row by row, the hidden parts of merged ones too.</summary>
    public IEnumerable<GridCell> Cells
    {
        get
        {
            for (var r = Top; r < Bottom; r++)
                foreach (var c in Grid.Row(r))
                    if (c.Column < Right && c.EndColumn > Left) yield return c;
        }
    }
}
