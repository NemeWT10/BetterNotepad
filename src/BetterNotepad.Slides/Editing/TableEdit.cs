using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// A table taken apart for changes of its grid: cells with the rectangle each covers. Rows, columns and merges are changed here and put
/// together again at the end; cells nobody touched stay the same objects.
/// </summary>
internal sealed class TableEdit
{
    /// <summary>A visible cell and the places it covers.</summary>
    public sealed record Piece(TableCell Cell, int Row, int Column, int Rows, int Columns)
    {
        public int Bottom => Row + Rows;
        public int Right => Column + Columns;
    }

    private readonly Table _table;
    private readonly List<List<TableCell>> _grid;
    private readonly List<TableRow> _rows;

    public TableEdit(Table table)
    {
        _table = table;
        _rows = [.. table.Rows];
        Columns = [.. table.Columns];
        _grid = [.. table.Rows.Select(static r => r.Cells.ToList())];
        Pieces = [];
        for (var r = 0; r < table.Rows.Length; r++)
            for (var c = 0; c < table.Columns.Length; c++)
                if (table[r, c] is { IsCovered: false } cell) Pieces.Add(new Piece(cell, r, c, Math.Min(cell.RowSpan, table.Rows.Length - r), Math.Min(cell.ColumnSpan, table.Columns.Length - c)));
    }

    public List<TableColumn> Columns { get; }

    public List<Piece> Pieces { get; private set; }

    public int RowCount => _rows.Count;

    /// <summary>The visible cell over a place.</summary>
    public Piece At(int row, int column) => Pieces.First(p => row >= p.Row && row < p.Bottom && column >= p.Column && column < p.Right);

    /// <summary>An empty cell that looks like another one.</summary>
    private static TableCell Like(TableCell cell) => cell.Text is { IsEmpty: true } && !cell.IsCovered && cell is { RowSpan: 1, ColumnSpan: 1 } ? cell
        : cell.With(cell.Text.With([new TextParagraph("", [], [], cell.Text.Paragraphs[0].Props, PropsEdit.WithoutLinks(cell.Text.Paragraphs[0].Spans.IsEmpty ? cell.Text.Paragraphs[0].EndProps : cell.Text.Paragraphs[0].PropsAt(0)))]));

    /// <summary>New rows in front of row <paramref name="at"/> that look like row <paramref name="like"/>. Merged cells they run through grow.</summary>
    public void InsertRows(int at, int count, int like)
    {
        var pattern = Pieces.Where(p => p.Row <= like && p.Bottom > like).ToList();
        Pieces = [.. Pieces.Select(p => p.Row >= at ? p with { Row = p.Row + count } : p.Bottom > at ? p with { Rows = p.Rows + count } : p)];
        for (var i = 0; i < count; i++)
        {
            _rows.Insert(at + i, TableRow.New(_rows[like < at ? like : like + i].Height, []));
            _grid.Insert(at + i, [.. Columns.Select(static _ => TableCell.New())]);
            foreach (var p in pattern)
                if (!Pieces.Exists(x => x.Column == p.Column && x.Row < at + i && x.Bottom > at + i)) Pieces.Add(new Piece(Like(p.Cell), at + i, p.Column, 1, p.Columns));
        }
    }

    public void InsertColumns(int at, int count, int like)
    {
        var pattern = Pieces.Where(p => p.Column <= like && p.Right > like).ToList();
        var width = Columns[like].Width;
        Pieces = [.. Pieces.Select(p => p.Column >= at ? p with { Column = p.Column + count } : p.Right > at ? p with { Columns = p.Columns + count } : p)];
        for (var i = 0; i < count; i++)
        {
            Columns.Insert(at + i, TableColumn.New(width));
            foreach (var r in _grid) r.Insert(at + i, TableCell.New());
            foreach (var p in pattern)
                if (!Pieces.Exists(x => x.Row == p.Row && x.Column < at + i && x.Right > at + i)) Pieces.Add(new Piece(Like(p.Cell), p.Row, at + i, p.Rows, 1));
        }
    }

    public void DeleteRows(int first, int last)
    {
        var count = last - first + 1;
        Pieces = [.. Pieces.Select(p => Cut(p.Row, p.Bottom) is var (from, size) ? p with { Row = from, Rows = size } : p).Where(static p => p.Rows > 0)];
        _rows.RemoveRange(first, count);
        _grid.RemoveRange(first, count);

        (int, int) Cut(int from, int to)
        {
            var lost = Math.Max(Math.Min(to, last + 1) - Math.Max(from, first), 0);
            return (from > last ? from - count : Math.Min(from, first), to - from - lost);
        }
    }

    public void DeleteColumns(int first, int last)
    {
        var count = last - first + 1;
        Pieces = [.. Pieces.Select(p => Cut(p.Column, p.Right) is var (from, size) ? p with { Column = from, Columns = size } : p).Where(static p => p.Columns > 0)];
        Columns.RemoveRange(first, count);
        foreach (var r in _grid) r.RemoveRange(first, count);

        (int, int) Cut(int from, int to)
        {
            var lost = Math.Max(Math.Min(to, last + 1) - Math.Max(from, first), 0);
            return (from > last ? from - count : Math.Min(from, first), to - from - lost);
        }
    }

    /// <summary>One cell of a rectangle that cuts no merged one; what stood in the others follows as paragraphs.</summary>
    public void Merge(CellRange range)
    {
        var inside = Pieces.Where(p => range.Contains(p.Row, p.Column)).OrderBy(static p => p.Row).ThenBy(static p => p.Column).ToList();
        if (inside.Count < 2) return;
        var first = inside[0].Cell;
        var texts = inside.Where(static p => !p.Cell.Text.IsEmpty).SelectMany(static p => p.Cell.Text.Paragraphs).ToImmutableArray();
        Pieces.RemoveAll(inside.Contains);
        Pieces.Add(new Piece(texts.IsEmpty ? first : first.With(first.Text.With(texts)), range.FirstRow, range.FirstColumn, range.LastRow - range.FirstRow + 1, range.LastColumn - range.FirstColumn + 1));
        // the others are empty from now on
        foreach (var p in inside.Skip(1)) _grid[p.Row][p.Column] = Like(p.Cell);
    }

    /// <summary>One cell becomes several; the grid gets more lines where it has too few, and its neighbors span them.</summary>
    public void Split(Piece piece, int rows, int columns)
    {
        if (columns > piece.Columns)
        {
            var more = columns - piece.Columns;
            // the last of its columns is shared out
            var at = piece.Right - 1;
            var width = Columns[at].Width;
            var part = Math.Max(width / (more + 1), 1);
            Pieces = [.. Pieces.Select(p => p.Column > at ? p with { Column = p.Column + more } : p.Right > at ? p with { Columns = p.Columns + more } : p)];
            Columns[at] = Columns[at].With(width - part * more);
            for (var i = 0; i < more; i++)
            {
                Columns.Insert(at + 1, TableColumn.New(part));
                foreach (var r in _grid) r.Insert(at + 1, TableCell.New());
            }
            piece = Pieces.First(p => ReferenceEquals(p.Cell, piece.Cell));
        }
        if (rows > piece.Rows)
        {
            var more = rows - piece.Rows;
            var at = piece.Bottom - 1;
            var height = _rows[at].Height;
            var part = Math.Max(height / (more + 1), 1);
            Pieces = [.. Pieces.Select(p => p.Row > at ? p with { Row = p.Row + more } : p.Bottom > at ? p with { Rows = p.Rows + more } : p)];
            _rows[at] = _rows[at].With(height - part * more);
            for (var i = 0; i < more; i++)
            {
                _rows.Insert(at + 1, TableRow.New(part, []));
                _grid.Insert(at + 1, [.. Columns.Select(static _ => TableCell.New())]);
            }
            piece = Pieces.First(p => ReferenceEquals(p.Cell, piece.Cell));
        }
        Pieces.Remove(piece);
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                int top = Share(piece.Rows, rows, r), left = Share(piece.Columns, columns, c);
                Pieces.Add(new Piece(r == 0 && c == 0 ? piece.Cell : Like(piece.Cell), piece.Row + top, piece.Column + left, Share(piece.Rows, rows, r + 1) - top, Share(piece.Columns, columns, c + 1) - left));
            }

        static int Share(int all, int parts, int i) => all * i / parts;
    }

    public void SetRowHeight(int row, long height) => _rows[row] = _rows[row].With(Math.Max(height, 1));

    public long RowHeight(int row) => _rows[row].Height;

    public Table Build()
    {
        var grid = _grid.Select(static r => r.ToArray()).ToArray();
        foreach (var p in Pieces)
            for (var r = p.Row; r < p.Bottom; r++)
                for (var c = p.Column; c < p.Right; c++)
                    grid[r][c] = Spanning(r == p.Row && c == p.Column ? p.Cell : grid[r][c], p, r, c);
        ImmutableArray<TableRow> rows = [.. _rows.Select((r, i) => i < _table.Rows.Length && ReferenceEquals(r, _table.Rows[i]) && grid[i].AsSpan().SequenceEqual(r.Cells.AsSpan()) ? r : r.With([.. grid[i]]))];
        return _table.With([.. Columns], rows);
    }

    /// <summary>
    /// The marks of merged cells as PowerPoint writes them: the first cell has both spans, those right of it in its first row the row span
    /// and hMerge, those below it the column span and vMerge.
    /// </summary>
    private static TableCell Spanning(TableCell cell, Piece p, int r, int c)
    {
        bool across = c > p.Column, down = r > p.Row;
        int rowSpan = down ? 1 : p.Rows, columnSpan = across ? 1 : p.Columns;
        if (cell.RowSpan == rowSpan && cell.ColumnSpan == columnSpan && cell.CoveredAcross == across && cell.CoveredDown == down) return cell;
        return cell.Change((e, x) =>
        {
            e.SetAttribute(x, "rowSpan", rowSpan > 1 ? rowSpan.ToString(CultureInfo.InvariantCulture) : null);
            e.SetAttribute(x, "gridSpan", columnSpan > 1 ? columnSpan.ToString(CultureInfo.InvariantCulture) : null);
            e.SetAttribute(x, "hMerge", across ? "1" : null);
            e.SetAttribute(x, "vMerge", down ? "1" : null);
        });
    }
}
