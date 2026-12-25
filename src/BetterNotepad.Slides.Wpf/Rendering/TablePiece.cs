using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// A table laid out: rows as high as their text needs, fills under lines under text. A line between two cells is drawn once, and as one
/// line as far as it looks the same.
/// </summary>
internal sealed class TableLayout : ITablePiece
{
    private readonly Table _table;
    private readonly TableLook _look;
    private readonly double[] _x, _y;
    private readonly double[] _columns, _rows;
    private readonly ITextFlow[,] _texts;

    public TableLayout(Table table, TableLook look, Func<TextBody, TextStyles, BodyLook, Size, ITextFlow> layout)
    {
        (_table, _look) = (table, look);
        int rows = table.Rows.Length, columns = table.Columns.Length;
        _columns = [.. table.Columns.Select(static c => Units.EmuToPt(c.Width))];
        _rows = [.. table.Rows.Select(static r => Units.EmuToPt(r.Height))];
        _texts = new ITextFlow[rows, columns];

        // cells of one row first, then those over several: what these lack goes to their last row
        List<(int Row, int Column, double Needed)> tall = [];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                var cell = table[r, c];
                if (cell.IsCovered) continue;
                var body = look[r, c].Body;
                // turned text is as long as the row is high: it never makes the row higher
                if (body.Direction != "horz") continue;
                var needed = layout(cell.Text, look[r, c].Styles, body, new Size(Across(c, cell.ColumnSpan), double.PositiveInfinity)).NeededHeight;
                if (cell.RowSpan == 1) _rows[r] = Math.Max(_rows[r], needed);
                else tall.Add((r, c, needed));
            }
        foreach (var (r, c, needed) in tall)
        {
            var last = Math.Min(r + table[r, c].RowSpan, rows) - 1;
            var have = 0.0;
            for (var i = r; i <= last; i++) have += _rows[i];
            if (needed > have) _rows[last] += needed - have;
        }

        _x = Edges(_columns);
        _y = Edges(_rows);
        if (table.RightToLeft)
            for (var i = 0; i < _x.Length; i++) _x[i] = Width - _x[i];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
                if (!table[r, c].IsCovered) _texts[r, c] = layout(table[r, c].Text, look[r, c].Styles, look[r, c].Body, CellBox(r, c).Size);

        static double[] Edges(double[] sizes)
        {
            var e = new double[sizes.Length + 1];
            for (var i = 0; i < sizes.Length; i++) e[i + 1] = e[i] + sizes[i];
            return e;
        }
    }

    private double Across(int column, int span)
    {
        double w = 0;
        for (var i = column; i < Math.Min(column + span, _columns.Length); i++) w += _columns[i];
        return w;
    }

    public double Width => _columns.Sum();
    public double Height => _rows.Sum();
    public IReadOnlyList<double> RowHeights => _rows;
    public IReadOnlyList<double> ColumnWidths => _columns;

    public Rect CellBox(int row, int column)
    {
        (row, column) = _table.Owner(row, column);
        var cell = _table[row, column];
        int bottom = Math.Min(row + cell.RowSpan, _rows.Length), right = Math.Min(column + cell.ColumnSpan, _columns.Length);
        double a = _x[column], b = _x[right];
        return new Rect(Math.Min(a, b), _y[row], Math.Abs(b - a), _y[bottom] - _y[row]);
    }

    public ITextFlow CellText(int row, int column)
    {
        (row, column) = _table.Owner(row, column);
        return _texts[row, column];
    }

    public (int Row, int Column)? HitTest(Point p)
    {
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _columns.Length; c++)
                if (p.Y >= _y[r] && p.Y <= _y[r + 1] && p.X >= Math.Min(_x[c], _x[c + 1]) && p.X <= Math.Max(_x[c], _x[c + 1])) return _table.Owner(r, c);
        return null;
    }

    // ───────────── drawing ─────────────

    /// <param name="pixels">Device pixels per point, 0 on paper.</param>
    /// <param name="sharp">Lines are fitted to whole pixels. Otherwise they stand where they are, but none is thinner than a pixel, as measured on PowerPoint.</param>
    public void Draw(DrawingContext dc, Func<Fill, Rect, Brush?> brush, bool text, double pixels, bool sharp)
    {
        var all = new Rect(0, 0, Width, Height);
        // fills meet between pixels
        if (pixels > 0) dc.PushGuidelineSet(new GuidelineSet([.. _x.Order()], _y).Frozen());
        if (brush(_look.Background, all) is { } under) dc.DrawRectangle(under, null, all);
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _columns.Length; c++)
            {
                if (_table[r, c].IsCovered) continue;
                var box = CellBox(r, c);
                if (brush(_look[r, c].Fill, box) is { } b) dc.DrawRectangle(b, null, box);
            }
        if (pixels > 0) dc.Pop();
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _columns.Length; c++)
            {
                if (_table[r, c].IsCovered) continue;
                var box = CellBox(r, c);
                if (_look[r, c].DiagonalDown is { Visible: true } down) Line(down, box.TopLeft, box.BottomRight);
                if (_look[r, c].DiagonalUp is { Visible: true } up) Line(up, box.BottomLeft, box.TopRight);
            }
        for (var e = 0; e <= _columns.Length; e++) Run(_rows.Length, r => _look.Vertical(r, e), (line, from, to) => Line(line, new Point(_x[e], _y[from]), new Point(_x[e], _y[to])));
        for (var e = 0; e <= _rows.Length; e++) Run(_columns.Length, c => _look.Horizontal(e, c), (line, from, to) => Line(line, new Point(_x[from], _y[e]), new Point(_x[to], _y[e])));
        if (!text) return;
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _columns.Length; c++)
            {
                if (_table[r, c].IsCovered) continue;
                var box = CellBox(r, c);
                dc.PushTransform(new TranslateTransform(box.X, box.Y).Frozen());
                _texts[r, c].Draw(dc);
                dc.Pop();
            }

        void Line(LineLook line, Point a, Point b)
        {
            // anything up to a pixel and a half is one pixel
            line = sharp || pixels <= 0 ? Strokes.AsShown(line, pixels) : Strokes.AsShown(line.Width * pixels <= 1.5 ? line with { Width = 1 / pixels } : line, 0);
            if (Strokes.Pen(line with { Compound = null }, new Rect(a, b), (_, _) => null) is not { } pen) return;
            var guides = sharp && (a.X == b.X || a.Y == b.Y) ? Strokes.Guides(new Rect(a, b), pen.Thickness / 2, 0, pixels) : null;
            if (guides is not null) dc.PushGuidelineSet(guides);
            if (line.Compound is null || line.Width <= 1.5) dc.DrawLine(pen, a, b);
            else Strokes.DrawCompound(dc, [[a, b]], line.Compound, pen);
            if (guides is not null) dc.Pop();
        }

        static void Run(int count, Func<int, LineLook?> at, Action<LineLook, int, int> draw)
        {
            for (var i = 0; i < count;)
            {
                var line = at(i);
                var from = i++;
                while (i < count && Same(line, at(i))) i++;
                if (line is { Visible: true }) draw(line, from, i);
            }
        }

        static bool Same(LineLook? a, LineLook? b) =>
            ReferenceEquals(a, b) || a is not null && b is not null && a.Fill == b.Fill && a.Width == b.Width && a.Compound == b.Compound && a.Cap == b.Cap && a.Dash.SequenceEqual(b.Dash);
    }

    public IEnumerable<Fill> Fills()
    {
        yield return _look.Background;
        for (var r = 0; r < _rows.Length; r++)
            for (var c = 0; c < _columns.Length; c++)
                if (!_table[r, c].IsCovered) yield return _look[r, c].Fill;
    }
}

/// <summary>A table on the page.</summary>
internal sealed class TablePiece : Piece
{
    private readonly TableLayout _layout;
    private readonly PaintSourceReader _brushes;
    private readonly string _part;

    /// <param name="size">The real one: rows may be higher than the file says.</param>
    public TablePiece(SceneHost host, Shape shape, PieceKey key, Matrix toPage, Size size, TableLayout layout, PaintSourceReader brushes, string part) : base(host, shape, key)
    {
        (_layout, _brushes, _part) = (layout, brushes, part);
        (ToPage, Width, Height) = (toPage, size.Width, size.Height);
    }

    public override ITablePiece Table => _layout;

    protected override Rect Extent() => Rect.Inflate(new Rect(0, 0, Width, Height), 2, 2);

    public override IEnumerable<(string Part, PictureEffects Effects)> Pictures => _layout.Fills().OfType<PictureFill>().Select(f => _brushes.PictureOf(new PaintSource(f, _part))).OfType<(string, PictureEffects)>();

    public override void Draw(DrawingContext dc) => _layout.Draw(dc, Brush, true, Host.PixelGrid, Host.SharpTables);

    public override void DrawWithoutText(DrawingContext dc) => _layout.Draw(dc, Brush, false, Host.PixelGrid, Host.SharpTables);

    private Brush? Brush(Fill fill, Rect box) => fill is NoFill ? null : _brushes.Brush(new PaintSource(fill, _part), box, this);
}
