using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// The cells of a table by the place of their edges in twips: columns can be moved, split and added without counting spans; the grid
/// is worked out again at the end.
/// </summary>
internal sealed class TableBoxes
{
    /// <summary>A cell with its left and right edge.</summary>
    public sealed class Box(int left, int right, TableCell cell)
    {
        public int Left = left, Right = right;
        public TableCell Cell = cell;
    }

    public sealed record Line(TableRow Row, List<Box> Cells);

    private readonly Table _table;

    public TableBoxes(TableGrid grid, int[] widths)
    {
        _table = grid.Table;
        var edge = new int[widths.Length + 1];
        for (var i = 0; i < widths.Length; i++) edge[i + 1] = edge[i] + widths[i];
        Rows = [.. _table.Rows.Select((r, i) => new Line(r, [.. grid.Row(i).Select(c => new Box(edge[c.Column], edge[c.EndColumn], r.Cells[c.Cell]))]))];
    }

    public List<Line> Rows { get; }

    public void Scale(double by)
    {
        foreach (var c in Rows.SelectMany(r => r.Cells))
        {
            c.Left = (int)Math.Round(c.Left * by);
            c.Right = (int)Math.Round(c.Right * by);
        }
    }

    /// <summary>The table again: its grid is every edge there is, edges closer than a point are one. Null when no cell is left.</summary>
    public Table? ToTable()
    {
        Rows.RemoveAll(r => r.Cells.Count == 0);
        if (Rows.Count == 0) return null;
        var place = new Dictionary<int, int>();
        var grid = new List<int> { 0 };
        foreach (var e in Rows.SelectMany(r => r.Cells).SelectMany(c => new[] { c.Left, c.Right }).Append(0).Distinct().Order())
        {
            if (e - grid[^1] >= 20) grid.Add(e);
            place[e] = grid.Count - 1;
        }
        var rows = Rows.Select(r =>
        {
            var cells = r.Cells.Select(c =>
            {
                int span = Math.Max(1, place[c.Right] - place[c.Left]), width = c.Right - c.Left;
                var p = c.Cell.Props;
                if (p.Span == span && (p.Width is { Type: "dxa" } w ? w.Value == width : p.Width is { Type: "pct" or "auto" })) return c.Cell;
                return c.Cell.With(p with { Span = span, Width = new WWidth(width, "dxa") });
            }).ToArray();
            int before = place[r.Cells[0].Left], after = grid.Count - 1 - place[r.Cells[^1].Right];
            var props = r.Row.Props.GridBefore == before && r.Row.Props.GridAfter == after ? r.Row.Props : r.Row.Props with
            {
                GridBefore = before, GridAfter = after, WidthBefore = before == 0 ? null : new WWidth(r.Cells[0].Left, "dxa"), WidthAfter = after == 0 ? null
                    : new WWidth(grid[^1] - r.Cells[^1].Right, "dxa"),
            };
            var same = ReferenceEquals(props, r.Row.Props) && cells.AsSpan().SequenceEqual(r.Row.Cells);
            return same ? r.Row : r.Row.With(props, cells);
        }).ToArray();
        int[] widths = [.. grid.Zip(grid.Skip(1), (a, b) => b - a)];
        var table = _table.Props.Width is { Type: "dxa" } tw && tw.Value != grid[^1] ? _table.Props with { Width = new WWidth(grid[^1], "dxa") } : _table.Props;
        return _table.With(table, widths, rows);
    }
}
