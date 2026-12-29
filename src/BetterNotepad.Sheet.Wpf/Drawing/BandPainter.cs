using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>
/// Draws the cells of a band (some rows across some columns) into one drawing: fills, gridlines, borders, bars and icons, text.
/// The band's top left corner is (0, 0); device pixels. Text that begins outside the band but reaches into it is drawn too, so
/// bands fit together without seams.
/// </summary>
internal sealed class BandPainter(ICellLooks cells, AxisMap rows, AxisMap columns, SheetInk ink)
{
    /// <summary>A text placed in its cell: drawn after the lines, which have to know what it covers.</summary>
    private readonly record struct TextJob(CellPaint Look, Rect Cell, Rect Clip, bool Merged, bool Clipped, HorizontalAlign Align);

    /// <param name="Color">As it is drawn; <paramref name="Written"/> is the color of the file, which decides between two lines.</param>
    private readonly record struct Edge(LineKind Kind, Rgba Color, Rgba Written)
    {
        public static Edge Stronger(Edge a, Edge b) => CellBorder.Stronger(a.Kind, a.Written, b.Kind, b.Written) ? a : b;
    }

    public bool GridLines { get; init; } = true;

    /// <summary>A right-to-left sheet: the whole band is drawn mirrored, texts and icons are turned back.</summary>
    public bool Mirrored { get; init; }

    /// <summary>Color set by the sheet itself.</summary>
    public Rgba? GridColor { get; init; }

    /// <summary>Device pixels a one pixel line of Excel takes.</summary>
    public int Unit { get; init; } = LineUnit(rows.Scale);

    /// <summary>Lines as Excel prints them.</summary>
    public bool OnPaper { get; init; }

    /// <summary>Texts of the band painted last.</summary>
    public int CellsDrawn { get; private set; }

    public static int LineUnit(double scale) => Math.Max(1, (int)Math.Round(scale * 0.75));

    private double Scale => rows.Scale;

    // per band
    private int[] _rows = [], _cols = [];
    private double[] _x = [], _y = [];
    private CellPaint?[][] _looks = [];
    private Rgba?[] _solid = [];
    private bool[,] _filled = new bool[0, 0], _noRight = new bool[0, 0], _noBottom = new bool[0, 0];
    private readonly List<TextJob> _texts = [];

    /// <summary>Visible rows and columns between two indices, both included.</summary>
    public void Paint(DrawingContext dc, int firstRow, int lastRow, int firstColumn, int lastColumn)
    {
        _rows = Visible(rows, firstRow, lastRow);
        _cols = Visible(columns, firstColumn, lastColumn);
        if (_rows.Length == 0 || _cols.Length == 0) return;
        _y = Edges(rows, _rows, firstRow);
        _x = Edges(columns, _cols, firstColumn);
        int nr = _rows.Length, nc = _cols.Length;
        // one more on every side: their lines and fills meet the band's edge
        _looks = new CellPaint?[nr + 2][];
        var around = new int[nc + 2];
        around[0] = columns.Previous(_cols[0]);
        _cols.CopyTo(around, 1);
        around[nc + 1] = columns.Next(_cols[^1]);
        for (var r = -1; r <= nr; r++)
        {
            var row = r < 0 ? rows.Previous(_rows[0]) : r == nr ? rows.Next(_rows[^1]) : _rows[r];
            var line = new CellPaint?[nc + 2];
            if (row >= 0)
            {
                int a = around[0] < 0 ? 1 : 0, b = around[^1] < 0 ? nc + 1 : nc + 2;
                if (a == 0 && b == nc + 2) cells.Row(row, around, line);
                else
                {
                    var part = new CellPaint?[b - a];
                    cells.Row(row, around.AsSpan(a, b - a), part);
                    part.CopyTo(line, a);
                }
            }
            _looks[r + 1] = line;
        }

        _filled = new bool[nr + 2, nc + 2];
        _noRight = new bool[nr, nc + 1];
        _noBottom = new bool[nr + 1, nc];
        _texts.Clear();
        var merges = cells.MergesIn(new CellRange(_rows[0], _cols[0], _rows[^1], _cols[^1])).ToArray();
        var covered = merges.Length > 0 ? new bool[nr, nc] : null;

        Fills(dc, merges, covered);
        for (var r = 0; r < nr; r++) TextsOfRow(r, covered);
        TextsOfMerges(merges);
        if (GridLines) Grid(dc);
        Leaning(dc);
        Borders(dc, merges);
        for (var r = 0; r < nr; r++)
            for (var c = 0; c < nc; c++)
                if (At(r, c) is { } look && covered?[r, c] != true) Marked(dc, look, CellRect(r, c));
        foreach (var m in merges)
            if (cells.Look(m.Top, m.Left) is { } look) Marked(dc, look, RectOf(m));
        foreach (var t in _texts) Turned(dc, t.Clip, () => Text(dc, t));
        _looks = [];
        CellsDrawn = _texts.Count;
        _texts.Clear();
    }

    /// <summary>Draws something the right way round inside a mirrored band.</summary>
    private void Turned(DrawingContext dc, Rect place, Action draw)
    {
        if (!Mirrored)
        {
            draw();
            return;
        }
        var t = new MatrixTransform(-1, 0, 0, 1, place.Left + place.Right, 0);
        t.Freeze();
        dc.PushTransform(t);
        draw();
        dc.Pop();
    }

    private void Marked(DrawingContext dc, CellPaint look, Rect cell)
    {
        if (look.Bar is null && look.Icon is null && look.Sparkline is null && !look.HasNote && !look.HasComment && !look.Suspicious && look.FilterButton == 0 && look.FoldButton == 0) return;
        Turned(dc, cell, () => Marks(dc, look, cell));
    }

    private static int[] Visible(AxisMap axis, int first, int last)
    {
        List<int> v = [];
        for (var i = axis.IsHidden(first) ? axis.Next(first) : first; i >= 0 && i <= last; i = axis.Next(i)) v.Add(i);
        return [.. v];
    }

    private static double[] Edges(AxisMap axis, int[] items, int first)
    {
        var e = new double[items.Length + 1];
        var origin = axis.Offset(first);
        for (var i = 0; i < items.Length; i++) e[i] = axis.Offset(items[i]) - origin;
        e[^1] = e[items.Length - 1] + axis.Size(items[^1]);
        return e;
    }

    private CellPaint? At(int r, int c) => _looks[r + 1][c + 1];

    private Rect CellRect(int r, int c) => new(_x[c], _y[r], _x[c + 1] - _x[c], _y[r + 1] - _y[r]);

    /// <summary>A block of cells in the band's coordinates; may reach out of it.</summary>
    private Rect RectOf(CellRange m)
    {
        double x = columns.Offset(m.Left) - columns.Offset(_cols[0]) + _x[0], y = rows.Offset(m.Top) - rows.Offset(_rows[0]) + _y[0];
        return new Rect(x, y, columns.Span(m.Left, m.Right), rows.Span(m.Top, m.Bottom));
    }

    // ───────────── fills and gridlines ─────────────

    private void Fills(DrawingContext dc, CellRange[] merges, bool[,]? covered)
    {
        int nr = _rows.Length, nc = _cols.Length;
        foreach (var m in merges)
        {
            var look = cells.Look(m.Top, m.Left);
            var fills = look is not null && HasFill(look);
            for (var r = 0; r < nr; r++)
            {
                if (_rows[r] < m.Top || _rows[r] > m.Bottom) continue;
                for (var c = 0; c < nc; c++)
                {
                    if (_cols[c] < m.Left || _cols[c] > m.Right) continue;
                    covered![r, c] = true;
                    if (fills) _filled[r + 1, c + 1] = true;
                    if (c + 1 < nc ? _cols[c + 1] <= m.Right : _cols[c] < m.Right) _noRight[r, c + 1] = true;
                    if (r + 1 < nr ? _rows[r + 1] <= m.Bottom : _rows[r] < m.Bottom) _noBottom[r + 1, c] = true;
                    if (c == 0 && m.Left < _cols[0]) _noRight[r, 0] = true;
                    if (r == 0 && m.Top < _rows[0]) _noBottom[0, c] = true;
                }
            }
        }
        for (var r = -1; r <= nr; r++)
        {
            // neighbouring cells of one color become one rectangle
            Rgba? run = null;
            double from = 0, to = 0;
            for (var c = -1; c <= nc; c++)
            {
                var look = At(r, c);
                var fill = look is not null && !Leans(look) && (r < 0 || r >= nr || c < 0 || c >= nc || covered?[r, c] != true) && HasFill(look);
                if (fill) _filled[r + 1, c + 1] = true;
                if (r < 0 || r >= nr || c < 0 || c >= nc) continue;
                Rgba? solid = !fill ? null : look!.ScaleColor is { } s ? ink.Map(s) : look.Style.Fill is { Pattern: FillPattern.Solid, Gradient: null } f
                    ? cells.Palette.Resolve(f.Foreground) is { } p ? ink.Map(p) : ink.Text : null;
                if (solid != run)
                {
                    Flush();
                    run = solid;
                    from = _x[c];
                }
                to = _x[c + 1];
                if (fill && solid is null) FillPainter.Draw(dc, look!.Style.Fill, Grown(CellRect(r, c)), cells.Palette, ink, Unit);
            }
            Flush();

            void Flush()
            {
                if (run is { } color) dc.DrawRectangle(Ink.Brush(color), null, Grown(new Rect(from, _y[r], to - from, _y[r + 1] - _y[r])));
                run = null;
            }
        }
        foreach (var m in merges)
            if (cells.Look(m.Top, m.Left) is { } look && HasFill(look))
            {
                if (look.ScaleColor is { } s) dc.DrawRectangle(Ink.Brush(ink.Map(s)), null, Grown(RectOf(m)));
                else FillPainter.Draw(dc, look.Style.Fill, Grown(RectOf(m)), cells.Palette, ink, Unit);
            }
    }

    /// <summary>A fill also covers the gridlines above and left of the cell.</summary>
    private Rect Grown(Rect r) => new(r.X - Unit, r.Y - Unit, r.Width + Unit, r.Height + Unit);

    private bool HasFill(CellPaint look) => look.ScaleColor is not null || FillPainter.Shows(look.Style.Fill, cells.Palette);

    private void Grid(DrawingContext dc)
    {
        int nr = _rows.Length, nc = _cols.Length;
        var brush = Ink.Brush(GridColor is { } g ? ink.Map(g) : ink.Grid);
        for (var r = -1; r < nr; r++)
        {
            var y = _y[r + 1];
            var start = -1;
            for (var c = 0; c <= nc; c++)
            {
                var shown = c < nc && !_filled[r + 1, c + 1] && !_filled[r + 2, c + 1] && !_noBottom[r + 1, c];
                if (shown && start < 0) start = c;
                if (shown || start < 0) continue;
                dc.DrawRectangle(brush, null, new Rect(_x[start], y - Unit, _x[c] - _x[start], Unit));
                start = -1;
            }
        }
        for (var c = -1; c < nc; c++)
        {
            var x = _x[c + 1];
            var start = -1;
            for (var r = 0; r <= nr; r++)
            {
                var shown = r < nr && !_filled[r + 1, c + 1] && !_filled[r + 1, c + 2] && !_noRight[r, c + 1];
                if (shown && start < 0) start = r;
                if (shown || start < 0) continue;
                dc.DrawRectangle(brush, null, new Rect(x - Unit, _y[start], Unit, _y[r] - _y[start]));
                start = -1;
            }
        }
    }

    // ───────────── borders ─────────────

    private Edge Of(BorderLine l)
    {
        if (l.Kind == LineKind.None) return default;
        return cells.Palette.Resolve(l.Color) is { } c ? new Edge(l.Kind, ink.Map(c), c) : new Edge(l.Kind, ink.Text, Rgba.Black);
    }

    private void Borders(DrawingContext dc, CellRange[] merges)
    {
        int nr = _rows.Length, nc = _cols.Length;
        var any = false;
        for (var r = 0; r < nr + 2 && !any; r++)
            foreach (var l in _looks[r])
                if (l is not null && !ReferenceEquals(l.Style.Border, CellBorder.None) && !l.Style.Border.IsNone)
                {
                    any = true;
                    break;
                }
        if (!any) return;

        // under[r, c]: the line below row r - 1, beside[r, c]: the line left of column c
        var under = new Edge[nr + 1, nc];
        var beside = new Edge[nr, nc + 1];
        for (var r = 0; r <= nr; r++)
            for (var c = 0; c < nc; c++)
            {
                if (merges.Length > 0 && Inside(r, c, horizontal: true)) continue;
                if (At(r, c) is { } leaning && Leans(leaning)) continue; // its upper edge stands elsewhere, with the line of the cell above
                Edge a = At(r - 1, c) is { } up ? Of(up.Style.Border.Bottom) : default, b = At(r, c) is { } down ? Of(down.Style.Border.Top) : default;
                under[r, c] = Edge.Stronger(a, b);
            }
        for (var r = 0; r < nr; r++)
            for (var c = 0; c <= nc; c++)
            {
                if (merges.Length > 0 && Inside(r, c, horizontal: false)) continue;
                CellPaint? left = At(r, c - 1), right = At(r, c);
                if (left is not null && Leans(left) || right is not null && Leans(right)) continue;
                Edge a = left is null ? default : Of(left.Style.Border.Right), b = right is null ? default : Of(right.Style.Border.Left);
                beside[r, c] = Edge.Stronger(a, b);
            }

        long phaseX = columns.Offset(_cols[0]), phaseY = rows.Offset(_rows[0]);
        for (var r = 0; r <= nr; r++)
            for (var c = 0; c < nc;)
            {
                var e = under[r, c];
                if (e.Kind == LineKind.None)
                {
                    c++;
                    continue;
                }
                var end = c + 1;
                while (end < nc && under[r, end] == e && (e.Kind != LineKind.Double || !DoubleAt(r, end))) end++;
                if (e.Kind == LineKind.Double) DoubleLine(true, r, c, end, e);
                else
                {
                    var before = Math.Max(Unit, Math.Max(Side(r - 1, c), Side(r, c)));
                    var behind = Math.Max(Behind(r - 1, end), Behind(r, end));
                    LinePainter.Draw(dc, e.Kind, e.Color, true, _y[r], _x[c] - before, _x[end] + behind, Unit, phaseX + (long)(_x[c] - before), OnPaper);
                }
                c = end;
            }
        for (var c = 0; c <= nc; c++)
            for (var r = 0; r < nr;)
            {
                var e = beside[r, c];
                if (e.Kind == LineKind.None)
                {
                    r++;
                    continue;
                }
                var end = r + 1;
                while (end < nr && beside[end, c] == e && (e.Kind != LineKind.Double || !DoubleAt(end, c))) end++;
                if (e.Kind == LineKind.Double) DoubleLine(false, c, r, end, e);
                else LinePainter.Draw(dc, e.Kind, e.Color, false, _x[c], _y[r] - Unit, _y[end], Unit, phaseY + (long)(_y[r] - Unit), OnPaper);
                r = end;
            }

        for (var r = 0; r < nr; r++)
            for (var c = 0; c < nc; c++)
                if (At(r, c) is { Style.Border: { Diagonal.IsSet: true } b } && !merges.Any(m => m.Contains(_rows[r], _cols[c]))) Diagonals(b, CellRect(r, c));
        foreach (var m in merges)
            if (cells.Look(m.Top, m.Left) is { Style.Border: { Diagonal.IsSet: true } b }) Diagonals(b, RectOf(m));

        bool Inside(int r, int c, bool horizontal)
        {
            // an edge between two cells of one merged block is not drawn
            foreach (var m in merges)
            {
                if (horizontal)
                {
                    int above = r > 0 ? _rows[r - 1] : rows.Previous(_rows[0]), below = r < nr ? _rows[r] : rows.Next(_rows[^1]);
                    if (above >= 0 && below >= 0 && m.Contains(above, _cols[c]) && m.Contains(below, _cols[c])) return true;
                }
                else
                {
                    int left = c > 0 ? _cols[c - 1] : columns.Previous(_cols[0]), right = c < nc ? _cols[c] : columns.Next(_cols[^1]);
                    if (left >= 0 && right >= 0 && m.Contains(_rows[r], left) && m.Contains(_rows[r], right)) return true;
                }
            }
            return false;
        }

        double Side(int r, int c) => r >= 0 && r < nr ? LinePainter.Reach(beside[r, c].Kind, Unit).Before : 0;
        double Behind(int r, int c) => r >= 0 && r < nr ? LinePainter.Reach(beside[r, c].Kind, Unit).Behind : 0;

        // a double line crosses here
        bool DoubleAt(int r, int c) => (r > 0 && beside[Math.Min(r, nr) - 1, c].Kind == LineKind.Double) || (r < nr && beside[r, c].Kind == LineKind.Double)
            || (c > 0 && under[r, Math.Min(c, nc) - 1].Kind == LineKind.Double) && (c < nc && under[r, c].Kind == LineKind.Double) && false;

        void DoubleLine(bool horizontal, int at, int from, int to, Edge e)
        {
            // each of the two lines goes on to the outer or stops at the inner line of a double line it meets
            var edge = horizontal ? _y[at] : _x[at];
            var (s, t) = horizontal ? (_x[from], _x[to]) : (_y[from], _y[to]);
            foreach (var second in new[] { false, true })
            {
                var (startA, startB) = Meets(from);
                var (endA, endB) = Meets(to);
                // A: a double line leaves the corner on the first side (above / left), B: on the second one
                var mineStart = second ? startB : startA;
                var mineEnd = second ? endB : endA;
                var otherStart = second ? startA : startB;
                var otherEnd = second ? endA : endB;
                var a = s + (mineStart ? 0 : otherStart ? -2 * Unit : -Unit);
                var b = t + (mineEnd ? -Unit : otherEnd ? Unit : 0);
                var p = edge + (second ? 0 : -2 * Unit);
                dc.DrawRectangle(Ink.Brush(e.Color), null, horizontal ? new Rect(a, p, Math.Max(0, b - a), Unit) : new Rect(p, a, Unit, Math.Max(0, b - a)));
            }

            (bool A, bool B) Meets(int i) => horizontal
                ? (at > 0 && beside[at - 1, i].Kind == LineKind.Double, at < nr && beside[at, i].Kind == LineKind.Double)
                : (at > 0 && under[i, at - 1].Kind == LineKind.Double, at < nc && under[i, at].Kind == LineKind.Double);
        }

        void Diagonals(CellBorder b, Rect r)
        {
            var e = Of(b.Diagonal);
            dc.PushClip(Frozen(r));
            if (b.DiagonalDown) LinePainter.Diagonal(dc, e.Kind, e.Color, r.TopLeft, r.BottomRight, Unit);
            if (b.DiagonalUp) LinePainter.Diagonal(dc, e.Kind, e.Color, r.BottomLeft, r.TopRight, Unit);
            dc.Pop();
        }
    }

    private static RectangleGeometry Frozen(Rect r)
    {
        var g = new RectangleGeometry(r);
        g.Freeze();
        return g;
    }

    // ───────────── text ─────────────

    private void TextsOfRow(int r, bool[,]? covered)
    {
        int row = _rows[r], nc = _cols.Length;
        // text that begins left or right of the band and flows into it
        if (At(r, 0) is not { ShowsText: true } && covered?[r, 0] != true && cells.Filled(row, _cols[0], -1) is var left and >= 0) Outside(left);
        for (var c = 0; c < nc; c++)
            if (At(r, c) is { ShowsText: true } look && covered?[r, c] != true && !IsTurned(look)) Add(look, _cols[c], CellRect(r, c), c);
        if (nc > 1 && At(r, nc - 1) is not { ShowsText: true } && covered?[r, nc - 1] != true && cells.Filled(row, _cols[^1], 1) is var right and >= 0) Outside(right);

        void Outside(int column)
        {
            if (columns.IsHidden(column) || cells.Look(row, column) is not { ShowsText: true } look || !Flows(look) || cells.MergesIn(new CellRange(row, column, row, column)).Any()) return;
            var x = columns.Offset(column) - columns.Offset(_cols[0]) + _x[0];
            Add(look, column, new Rect(x, _y[r], columns.Size(column), _y[r + 1] - _y[r]), column < _cols[0] ? -1 : nc);
        }

        void Add(CellPaint look, int column, Rect cell, int c)
        {
            var align = AlignOf(look);
            if (align == HorizontalAlign.CenterContinuous)
            {
                // across the empty cells to the right with the same alignment
                double w = cell.Width;
                for (var next = columns.Next(column); next >= 0; next = columns.Next(next))
                {
                    if (cells.Look(row, next) is not { ShowsText: false, Style.Alignment.Horizontal: HorizontalAlign.CenterContinuous }) break;
                    w += columns.Size(next);
                    Cover(next);
                }
                var wide = cell with { Width = w };
                _texts.Add(new TextJob(look, wide, wide, false, true, HorizontalAlign.Center));
                return;
            }
            if (!Flows(look))
            {
                _texts.Add(new TextJob(look, cell, cell, false, true, align));
                return;
            }
            var need = Width(look) + (2 * CellMetrics.Padding * Scale) + Indent(look);
            if (need <= cell.Width)
            {
                _texts.Add(new TextJob(look, cell, cell, false, false, align));
                return;
            }
            // over empty neighbours, as far as the text needs
            double over = need - cell.Width, toRight = align == HorizontalAlign.Right ? 0 : align == HorizontalAlign.Center ? over / 2 : over, toLeft = align == HorizontalAlign.Right ? over
                : align == HorizontalAlign.Center ? over / 2 : 0;
            double x0 = cell.Left, x1 = cell.Right;
            var clipped = false;
            for (var next = column; toRight > 0;)
            {
                next = columns.Next(next);
                if (next < 0 || !Free(next))
                {
                    clipped = true;
                    break;
                }
                Cover(next);
                x1 += columns.Size(next);
                toRight -= columns.Size(next);
            }
            for (var next = column; toLeft > 0;)
            {
                var before = next;
                next = columns.Previous(next);
                if (next < 0 || !Free(next))
                {
                    clipped = true;
                    break;
                }
                Cover(before);
                x0 -= columns.Size(next);
                toLeft -= columns.Size(next);
            }
            if (x1 <= _x[0] || x0 >= _x[^1]) return;
            _texts.Add(new TextJob(look, cell, new Rect(x0, cell.Y, x1 - x0, cell.Height), false, clipped, align));
        }

        bool Free(int column)
        {
            var i = Array.BinarySearch(_cols, column);
            if (i >= 0) return At(r, i) is not { Kind: not LookKind.Empty } && covered?[r, i] != true;
            return cells.Look(row, column) is not { Kind: not LookKind.Empty } && !cells.MergesIn(new CellRange(row, column, row, column)).Any();
        }

        // no line between this column and the one before it
        void Cover(int column)
        {
            var i = Array.BinarySearch(_cols, column);
            if (i >= 0) _noRight[r, i] = true;
            else if (column == columns.Next(_cols[^1])) _noRight[r, nc] = true;
        }
    }

    /// <summary>Merged blocks: each once per band it can be seen in, whatever stands beside it.</summary>
    private void TextsOfMerges(CellRange[] merges)
    {
        foreach (var m in merges)
            if (Reaches(_rows, m.Top, m.Bottom) && Reaches(_cols, m.Left, m.Right) && cells.Look(m.Top, m.Left) is { ShowsText: true } look)
            {
                var rect = RectOf(m);
                _texts.Add(new TextJob(look, rect, rect, true, true, AlignOf(look)));
            }

        // one of the visible rows or columns of the band lies between the two
        static bool Reaches(int[] visible, int first, int last)
        {
            var i = Array.BinarySearch(visible, first);
            if (i < 0) i = ~i;
            return i < visible.Length && visible[i] <= last;
        }
    }

    /// <summary>Only plain text leaves its cell.</summary>
    private static bool Flows(CellPaint l) => l.Kind == LookKind.Text && l.Style.Alignment is { Wrap: false, ShrinkToFit: false, Rotation: 0,
        Horizontal: HorizontalAlign.General or HorizontalAlign.Left or HorizontalAlign.Center or HorizontalAlign.Right, Vertical: not (VerticalAlign.Justify or VerticalAlign.Distributed) };

    private static HorizontalAlign AlignOf(CellPaint l) => l.Style.Alignment.Horizontal != HorizontalAlign.General ? l.Style.Alignment.Horizontal
        : l.Style.Alignment.Rotation switch
        {
            CellAlignment.Stacked => HorizontalAlign.Center,
            90 or < 0 => HorizontalAlign.Right, // turned text leans on the side it ends at
            > 0 => HorizontalAlign.Left,
            _ => l.Kind switch { LookKind.Number => HorizontalAlign.Right, LookKind.Logical => HorizontalAlign.Center, _ => HorizontalAlign.Left },
        };

    private double Indent(CellPaint l)
    {
        var n = l.Style.Alignment.Indent;
        var icon = l.Icon is not null && l.Kind != LookKind.Number ? IconRoom(l) : 0;
        if (n == 0) return icon;
        if (PrintScope.IsOn) return (_indent ??= CellMetrics.PrintedIndentStep(cells.NormalFont, Scale)) * n + icon;
        return Math.Round((_indent ??= CellMetrics.IndentStep(cells.NormalFont)) * n * Scale) + icon;
    }

    private double? _indent;

    /// <summary>What the normal font needs below its baseline on paper.</summary>
    private double NormalDescent => _descent ??= CellMetrics.PrintedLineParts(CellMetrics.Face(cells.NormalFont), CellMetrics.Px(cells.NormalFont.Size) * Scale, Scale).Descent;

    private double? _descent;

    private double IconRoom(CellPaint l) => Math.Round(CellMetrics.Px(l.Style.Font.Size) * Scale) + 2 * Scale;

    private TextStyle StyleOf(CellFont f, CellPaint look)
    {
        var color = look.Color ?? cells.Palette.Resolve(f.Color);
        var em = CellMetrics.Px(f.Size) * Scale;
        if (PrintScope.IsOn) em = Math.Max(1, Math.Round(em)); // a printer has fonts in whole dots
        return new TextStyle(CellMetrics.Face(f), em, Ink.Brush(color is { } c ? ink.Map(c) : ink.Text), f.Underline, f.Strike, f.Script);
    }

    private double Width(CellPaint look)
    {
        if (look.Rich is null) return CellText.Measure(look.Text, StyleOf(look.Style.Font, look));
        double w = 0;
        foreach (var run in look.Rich.Runs) w += CellText.Measure(run.Text, StyleOf(run.Font ?? look.Style.Font, look));
        return w;
    }

    private CellText LayOut(CellPaint look, string text, double wrap, double shrink = 1)
    {
        if (look.Rich is { } rich && ReferenceEquals(text, look.Text))
        {
            var runs = new StyledText[rich.Runs.Count];
            for (var i = 0; i < runs.Length; i++)
            {
                var s = StyleOf(rich.Runs[i].Font ?? look.Style.Font, look);
                runs[i] = new StyledText(rich.Runs[i].Text, s with { Em = s.Em * shrink });
            }
            return CellText.Layout(runs, wrap, breaks: !double.IsPositiveInfinity(wrap), Scale);
        }
        var style = StyleOf(look.Style.Font, look);
        if (shrink != 1) style = style with { Em = style.Em * shrink };
        if (double.IsPositiveInfinity(wrap) && text.AsSpan().IndexOfAny('\n', '\r') < 0) return CellText.Single(text, style, Scale, ReferenceEquals(text, look.Text) ? look.Gaps : null);
        return CellText.Layout([new StyledText(text, style)], wrap, breaks: !double.IsPositiveInfinity(wrap), Scale);
    }

    private void Text(DrawingContext dc, TextJob job)
    {
        var look = job.Look;
        var a = look.Style.Alignment;
        double pad = CellMetrics.Padding * Scale;
        var cell = job.Cell;
        if (cell.Width <= Unit || cell.Height <= Unit) return;
        var inner = new Rect(cell.X, cell.Y, cell.Width - Unit, cell.Height - Unit);
        if (a.Rotation != 0)
        {
            Rotated(dc, look, cell, job.Align);
            return;
        }
        var indent = Indent(look);
        double left = inner.X + pad, room = Math.Max(1, inner.Width - 2 * pad);
        if (job.Align is HorizontalAlign.Left or HorizontalAlign.General or HorizontalAlign.Justify)
        {
            left += indent;
            room -= indent;
        }
        else if (job.Align == HorizontalAlign.Right) room -= indent;
        else if (job.Align == HorizontalAlign.Distributed)
        {
            left += indent;
            room -= 2 * indent;
        }
        room = Math.Max(1, room);

        var text = look.Text;
        var numeric = look.Kind is LookKind.Number or LookKind.Logical;
        var wraps = (a.Wrap || job.Align is HorizontalAlign.Justify or HorizontalAlign.Distributed || a.Vertical is VerticalAlign.Justify or VerticalAlign.Distributed) && !numeric;
        CellText t;
        if (numeric && !a.ShrinkToFit && job.Align != HorizontalAlign.Fill)
        {
            var fitted = Fitted(look, cell.Width / Scale, indent / Scale);
            if (fitted is null)
            {
                Hashes(dc, look, inner, left, room);
                return;
            }
            text = fitted;
            t = LayOut(look, text, double.PositiveInfinity);
        }
        else if (job.Align == HorizontalAlign.Fill)
        {
            var one = CellMetrics.CountedWidth(text, CellMetrics.Face(look.Style.Font), CellMetrics.Px(look.Style.Font.Size)) * Scale;
            var n = one > 0 ? Math.Max(1, (int)(room / one)) : 1;
            t = LayOut(look, n > 1 ? string.Concat(Enumerable.Repeat(text, Math.Min(n, 2000))) : text, double.PositiveInfinity);
        }
        else
        {
            t = LayOut(look, text, wraps ? room : double.PositiveInfinity);
            if (a.ShrinkToFit && !wraps && t.Width > room) t = LayOut(look, text, double.PositiveInfinity, Math.Max(0.05, room / t.Width));
        }

        if (look.FillAt >= 0 && numeric)
        {
            Spread(dc, look, inner, left, room);
            return;
        }
        var y = Top(a.Vertical, cell, t.Height, wraps, out var spread);
        if (spread > 0) spread = t.LineCount > 1 ? spread / (t.LineCount - 1) : 0;
        // on paper small letters at the bottom stand on the line of the normal font
        if (PrintScope.IsOn && a.Vertical == VerticalAlign.Bottom && t.Descent < NormalDescent) y = Math.Max(cell.Top, y - (NormalDescent - t.Descent));
        var align = job.Align switch { HorizontalAlign.Right => 1.0, HorizontalAlign.Center or HorizontalAlign.Distributed => 0.5, _ => 0 };
        var clip = job.Clipped && t.Width > room || t.Height > cell.Height + 0.5 ? Frozen(new Rect(job.Clip.X, job.Clip.Y, Math.Max(0, job.Clip.Width - Unit),
            Math.Max(0, job.Clip.Height - (job.Merged ? Unit : 0)))) : null;
        if (clip is not null) dc.PushClip(clip);
        t.Draw(dc, Math.Round(left), y, room, align, job.Align is HorizontalAlign.Justify or HorizontalAlign.Distributed, job.Align == HorizontalAlign.Distributed, spread);
        AccountingLine(dc, look, inner, y + t.Height, pad);
        if (clip is not null) dc.Pop();
    }

    /// <summary>The top of a text block in its cell; one that is too high shows its beginning when it wraps, else its bottom.</summary>
    /// <param name="spread">Room to share out between the lines.</param>
    private static double Top(VerticalAlign v, Rect cell, double height, bool wraps, out double spread)
    {
        spread = v is VerticalAlign.Justify or VerticalAlign.Distributed ? Math.Max(0, cell.Height - height) : 0;
        var y = v switch
        {
            VerticalAlign.Top or VerticalAlign.Justify or VerticalAlign.Distributed => cell.Top,
            VerticalAlign.Center => cell.Top + (cell.Height - height) / 2,
            _ => cell.Bottom - height,
        };
        if (wraps && y < cell.Top) y = cell.Top;
        return Math.Round(y);
    }

    /// <summary>The cell with its gridline again.</summary>
    private Rect Whole(Rect inner) => new(inner.X, inner.Y, inner.Width + Unit, inner.Height + Unit);

    /// <summary>The number as it fits the column: General drops digits, the rest fits or not (null).</summary>
    private string? Fitted(CellPaint look, double cellWidth, double indent)
    {
        if (look.Hashes) return null;
        var face = CellMetrics.Face(look.Style.Font);
        var em = CellMetrics.Px(look.Style.Font.Size);
        var room = cellWidth - indent - 2 * CellMetrics.Padding - 1;
        if (look.Icon is not null && look.Kind == LookKind.Number) room -= IconRoom(look) / Scale;
        if (Fits(look.Text)) return look.Text;
        if (look.General is not { } v) return null;
        var digit = Math.Max(1, Math.Round(face.MaxDigitWidth * em));
        for (var n = Math.Min(11, (int)(room / digit) + 2); n > 0; n--)
            if (cells.FitGeneral(v, n) is { } s && Fits(s)) return s;
        return null;

        bool Fits(string s) => CellMetrics.CountedWidth(s, face, em) <= room;
    }

    /// <summary>What a cell of this width (Excel pixels) shows: its text, a shorter form of it, or #### (for tests against Excel).</summary>
    internal string ShownText(CellPaint look, double cellWidth)
    {
        if (look.Kind is not (LookKind.Number or LookKind.Logical) || look.Style.Alignment.ShrinkToFit) return look.Text;
        var indent = Indent(look) / Scale;
        return Fitted(look, cellWidth, indent) ?? new string('#', HashCount(look, cellWidth - indent - 2 * CellMetrics.Padding - 1));
    }

    private static int HashCount(CellPaint look, double room) =>
        Math.Clamp((int)(room / Math.Max(1, CellMetrics.CountedWidth("#", CellMetrics.Face(look.Style.Font), CellMetrics.Px(look.Style.Font.Size)))), 1, 2000);

    private void Hashes(DrawingContext dc, CellPaint look, Rect inner, double left, double room)
    {
        var n = HashCount(look, room / Scale);
        var t = CellText.Single(new string('#', n), StyleOf(look.Style.Font, look), Scale);
        dc.PushClip(Frozen(inner));
        t.Draw(dc, Math.Round(left), Top(look.Style.Alignment.Vertical, Whole(inner), t.Height, false, out _), room, 0);
        dc.Pop();
    }

    /// <summary>"$      12.50": the format fills the middle of the cell with a character.</summary>
    private void Spread(DrawingContext dc, CellPaint look, Rect inner, double left, double room)
    {
        var style = StyleOf(look.Style.Font, look);
        string head = look.Text[..look.FillAt], tail = look.Text[look.FillAt..];
        CellText a = CellText.Single(head, style, Scale), b = CellText.Single(tail, style, Scale, look.Gaps?.Where(g => g.Index >= look.FillAt).Select(g =>
            g with { Index = g.Index - look.FillAt }).ToArray());
        var y = Top(look.Style.Alignment.Vertical, Whole(inner), Math.Max(a.Height, b.Height), false, out _);
        a.Draw(dc, Math.Round(left), y, room, 0);
        b.Draw(dc, Math.Round(left), y, room, 1);
        if (look.FillChar != ' ')
        {
            var one = CellText.Measure([look.FillChar], style);
            var n = one > 0 ? (int)((room - a.Width - b.Width) / one) : 0;
            if (n > 0) CellText.Single(new string(look.FillChar, Math.Min(n, 2000)), style, Scale).Draw(dc, left + a.Width, y, room - a.Width - b.Width, 0);
        }
        AccountingLine(dc, look, inner, y + a.Height, CellMetrics.Padding * Scale);
    }

    /// <summary>The accounting underlines go through the whole cell (text: only under it, drawn here as wide as the cell too).</summary>
    private void AccountingLine(DrawingContext dc, CellPaint look, Rect inner, double bottom, double pad)
    {
        var u = look.Style.Font.Underline;
        if (u is not (UnderlineKind.SingleAccounting or UnderlineKind.DoubleAccounting)) return;
        var brush = StyleOf(look.Style.Font, look).Brush;
        var y = Math.Min(inner.Bottom - (u == UnderlineKind.DoubleAccounting ? 3 * Unit : Unit), Math.Round(bottom - Unit));
        dc.DrawRectangle(brush, null, new Rect(inner.X + pad, y, Math.Max(0, inner.Width - 2 * pad), Unit));
        if (u == UnderlineKind.DoubleAccounting) dc.DrawRectangle(brush, null, new Rect(inner.X + pad, y + 2 * Unit, Math.Max(0, inner.Width - 2 * pad), Unit));
    }

    // ───────────── cells that lean ─────────────

    /// <summary>A text neither level nor upright: it leaves its cell at the sides.</summary>
    private static bool IsTurned(CellPaint l) => l.Style.Alignment.Rotation is not (0 or 90 or -90 or CellAlignment.Stacked);

    /// <summary>With borders the whole cell leans like its text: it stands on its own lower edge, the upper one is moved to the side.</summary>
    private static bool Leans(CellPaint l) =>
        IsTurned(l) && l.Style.Border is { } b && !ReferenceEquals(b, CellBorder.None) && (b.Left.IsSet || b.Right.IsSet || b.Top.IsSet || b.Bottom.IsSet);

    /// <summary>Pixels Excel leaves over a turned text, beside the distance to the edges; at the lower edge there is none.</summary>
    private const double Above = 2;

    /// <summary>How far the upper edge of a leaning cell is moved to the right.</summary>
    private static double LeanOf(CellPaint l, double height) => height / Math.Tan(l.Style.Alignment.Rotation * Math.PI / 180);

    /// <summary>Fills and sides of leaning cells, also of those beside the band that reach into it, and the turned texts of its rows.</summary>
    private void Leaning(DrawingContext dc)
    {
        if (!cells.HasTurned) return;
        for (var r = 0; r < _rows.Length; r++)
        {
            double top = _y[r], bottom = _y[r + 1], height = bottom - top;
            if (height <= Unit) continue;
            // 15 degrees and less are drawn as far as anybody looks
            var reach = Math.Min(4 * height, 3000 * Scale);
            List<(CellPaint Look, int Column, double X, double Width)> found = [];
            int first = _cols[0], last = _cols[^1];
            for (double x = _x[0]; x > _x[0] - reach && columns.Previous(first) is >= 0 and var next; first = next) x -= columns.Size(next);
            for (double x = _x[^1]; x < _x[^1] + reach && columns.Next(last) is >= 0 and var next; last = next) x += columns.Size(next);
            var place = columns.Offset(first) - columns.Offset(_cols[0]) + _x[0];
            for (var c = first; c >= 0 && c <= last; c = columns.Next(c))
            {
                var i = c < _cols[0] || c > _cols[^1] ? -1 : Array.BinarySearch(_cols, c);
                var width = columns.Size(c);
                if ((i >= 0 ? At(r, i) : cells.Look(_rows[r], c)) is { } look && IsTurned(look) && !cells.MergesIn(new CellRange(_rows[r], c, _rows[r], c)).Any()) found.Add((look, c, place, width));
                place += width;
            }
            foreach (var f in found)
            {
                if (f.Look.ShowsText)
                {
                    var cell = new Rect(f.X, top, f.Width, height);
                    _texts.Add(new TextJob(f.Look, cell, cell, false, true, AlignOf(f.Look)));
                }
                if (!Leans(f.Look) || !HasFill(f.Look)) continue;
                double lean = LeanOf(f.Look, height), other = LeanAfter(f.Column) ?? lean;
                var g = new StreamGeometry();
                using (var c = g.Open())
                {
                    c.BeginFigure(new Point(f.X - Unit, bottom), true, true);
                    c.PolyLineTo([new(f.X - Unit + lean, top - Unit), new(f.X + f.Width + other, top - Unit), new(f.X + f.Width, bottom)], false, false);
                }
                g.Freeze();
                dc.PushClip(g);
                var all = g.Bounds;
                if (f.Look.ScaleColor is { } s) dc.DrawRectangle(Ink.Brush(ink.Map(s)), null, all);
                else FillPainter.Draw(dc, f.Look.Style.Fill, all, cells.Palette, ink, Unit);
                dc.Pop();
            }
            var above = rows.Previous(_rows[r]);
            foreach (var f in found)
            {
                if (!Leans(f.Look)) continue;
                double lean = LeanOf(f.Look, height), x0 = f.X, x1 = f.X + f.Width;
                var b = f.Look.Style.Border;
                CellPaint? before = Beside(columns.Previous(f.Column)), after = Beside(columns.Next(f.Column)), over = above < 0 ? null : cells.Look(above, f.Column);
                Side(Edge.Stronger(before is null ? default : Of(before.Style.Border.Right), Of(b.Left)), x0);
                if (after is null || !Leans(after)) Side(Edge.Stronger(Of(b.Right), after is null ? default : Of(after.Style.Border.Left)), x1);
                var t = Edge.Stronger(over is null ? default : Of(over.Style.Border.Bottom), Of(b.Top));
                if (t.Kind == LineKind.None) continue;
                double from = x0 + lean, to = x1 + (LeanAfter(f.Column) ?? lean);
                LinePainter.Draw(dc, t.Kind, t.Color, true, top, Math.Min(from, to) - Unit, Math.Max(from, to), Unit, columns.Offset(_cols[0]) + (long)(from - Unit), OnPaper);

                void Side(Edge e, double x)
                {
                    if (e.Kind == LineKind.None) return;
                    // the pixel before the edge, as with upright lines; cut level at both ends
                    dc.PushClip(Frozen(new Rect(Math.Min(x, x + lean) - 6 * Unit, top - Unit, Math.Abs(lean) + 12 * Unit, height + Unit)));
                    var (d, h) = (lean / height, 2 * Unit);
                    LinePainter.Diagonal(dc, e.Kind, e.Color, new Point(x - Unit / 2.0 - d * h, bottom + h), new Point(x - Unit / 2.0 + lean + d * h, top - h), Unit);
                    dc.Pop();
                }
            }

            CellPaint? Beside(int column) => column < 0 ? null : cells.Look(_rows[r], column);

            // a side two leaning cells share leans with the right one
            double? LeanAfter(int column) => Beside(columns.Next(column)) is { } next && Leans(next) ? LeanOf(next, height) : null;
        }
    }

    /// <summary>
    /// The text of a leaning cell lies along its sides: the alignment across counts between them, the one down moves it along them.
    /// </summary>
    private void LeaningText(DrawingContext dc, CellPaint look, Rect cell, HorizontalAlign align)
    {
        var a = look.Style.Alignment;
        double pad = CellMetrics.Padding * Scale, angle = a.Rotation * Math.PI / 180, sin = Math.Abs(Math.Sin(angle)), cos = Math.Cos(angle), slope = cos / Math.Sin(angle);
        var t = LayOut(look, look.Text, double.PositiveInfinity);
        double box = t.Height + Above * Scale;
        // the height of the text's box, measured level between the sides, and what it takes of the height of the row
        double across = box / sin, tall = t.Width * sin + box * cos, room = cell.Width - Unit;
        var x = align switch
        {
            HorizontalAlign.Right => room - pad - across / 2,
            HorizontalAlign.Center or HorizontalAlign.CenterContinuous or HorizontalAlign.Distributed or HorizontalAlign.Justify => room / 2,
            _ => pad + across / 2,
        };
        var middle = a.Vertical switch
        {
            VerticalAlign.Top => cell.Y + pad + tall / 2,
            VerticalAlign.Center or VerticalAlign.Distributed or VerticalAlign.Justify => cell.Y + (cell.Height - Unit + pad) / 2,
            _ => cell.Bottom - Unit - tall / 2,
        };
        var lean = LeanOf(look, cell.Height);
        dc.PushClip(Frozen(new Rect(cell.X + Math.Min(0, lean), cell.Y, cell.Width + Math.Abs(lean), cell.Height - Unit)));
        dc.PushTransform(new TranslateTransform(Math.Round(cell.X + x + (cell.Bottom - middle) * slope), Math.Round(middle)));
        dc.PushTransform(new RotateTransform(-a.Rotation));
        t.Draw(dc, -t.Width / 2, box / 2 - t.Height, t.Width, 0.5);
        dc.Pop();
        dc.Pop();
        dc.Pop();
    }

    private void Rotated(DrawingContext dc, CellPaint look, Rect cell, HorizontalAlign align)
    {
        if (Leans(look))
        {
            LeaningText(dc, look, cell, align);
            return;
        }
        var inner = new Rect(cell.X, cell.Y, cell.Width - Unit, cell.Height - Unit);
        var a = look.Style.Alignment;
        double pad = CellMetrics.Padding * Scale;
        if (a.Rotation == CellAlignment.Stacked)
        {
            var style = StyleOf(look.Style.Font, look);
            var letters = System.Globalization.StringInfo.GetTextElementEnumerator(look.Text);
            List<CellText> stack = [];
            while (letters.MoveNext()) stack.Add(CellText.Single((string)letters.Current, style, Scale));
            double h = stack.Sum(s => s.Height), w = stack.Count == 0 ? 0 : stack.Max(s => s.Width), top = Top(a.Vertical, Whole(inner), h, true, out _);
            var x = align switch { HorizontalAlign.Right => inner.Right - pad - w, HorizontalAlign.Center => inner.X + (inner.Width - w) / 2, _ => inner.X + pad };
            dc.PushClip(Frozen(inner));
            foreach (var s in stack)
            {
                s.Draw(dc, x, top, w, 0.5);
                top += s.Height;
            }
            dc.Pop();
            return;
        }
        var angle = a.Rotation * Math.PI / 180;
        double sin = Math.Abs(Math.Sin(angle)), cos = Math.Abs(Math.Cos(angle));
        // wrapped text turned upright breaks at the height of the row
        var wrap = a.Wrap && look.Kind == LookKind.Text && sin > 0.99 ? Math.Max(1, inner.Height - 2 * pad) : double.PositiveInfinity;
        var t = LayOut(look, look.Text, wrap);
        var turned = IsTurned(look);
        var box = t.Height + (turned ? Above * Scale : 0);
        double bw = t.Width * cos + box * sin, bh = t.Width * sin + box * cos;
        var left = align switch
        {
            HorizontalAlign.Right => inner.Right - pad - bw,
            HorizontalAlign.Center or HorizontalAlign.CenterContinuous or HorizontalAlign.Distributed or HorizontalAlign.Justify => inner.X + (inner.Width - bw) / 2,
            _ => inner.X + pad,
        };
        var y = a.Vertical switch
        {
            VerticalAlign.Top => inner.Y + pad,
            VerticalAlign.Center or VerticalAlign.Distributed or VerticalAlign.Justify => inner.Y + (inner.Height - bh) / 2,
            _ => inner.Bottom - (turned ? 0 : pad) - bh,
        };
        dc.PushClip(Frozen(sin > 0.99 ? inner : new Rect(inner.X - 4 * inner.Width, inner.Y, inner.Width * 9, inner.Height)));
        dc.PushTransform(new TranslateTransform(Math.Round(left + bw / 2), Math.Round(y + bh / 2)));
        dc.PushTransform(new RotateTransform(-a.Rotation));
        t.Draw(dc, -t.Width / 2, box / 2 - t.Height, t.Width, align switch { HorizontalAlign.Center => 0.5, HorizontalAlign.Right => 1, _ => 0 });
        dc.Pop();
        dc.Pop();
        dc.Pop();
    }

    // ───────────── bars, icons, marks ─────────────

    private void Marks(DrawingContext dc, CellPaint look, Rect cell)
    {
        if (cell.Width <= Unit || cell.Height <= Unit) return;
        var inner = new Rect(cell.X, cell.Y, cell.Width - Unit, cell.Height - Unit);
        if (look.Bar is { } bar) CellMarks.Bar(dc, bar, inner, ink, Unit);
        if (look.Sparkline is { } spark && look.SparkValues is { } values) SparklinePainter.Draw(dc, spark, values, inner, cells.Palette, ink, Scale);
        if (look.Icon is { } icon)
        {
            var size = Math.Min(Math.Round(CellMetrics.Px(look.Style.Font.Size) * Scale * 1.05), inner.Height);
            var y = look.Style.Alignment.Vertical switch { VerticalAlign.Top => inner.Y, VerticalAlign.Center => inner.Y + (inner.Height - size) / 2, _ => inner.Bottom - size - Unit };
            var x = look.HideText ? look.Style.Alignment.Horizontal switch { HorizontalAlign.Center => inner.X + (inner.Width - size) / 2, HorizontalAlign.Right => inner.Right - size - 2 * Scale,
                _ => inner.X + 2 * Scale } : inner.X + 2 * Scale;
            dc.PushClip(Frozen(inner));
            RuleIcons.Draw(dc, icon, new Rect(Math.Round(x), Math.Round(y), size, size));
            dc.Pop();
        }
        if (look.HasNote || look.HasComment) CellMarks.NoteCorner(dc, inner, look.HasComment, Scale);
        if (look.Suspicious) CellMarks.DoubtCorner(dc, inner, Scale);
        if (look.FilterButton > 0) CellMarks.FilterButton(dc, CellMarks.FilterButtonRect(inner, Scale), look.FilterButton, Scale);
        if (look.FoldButton > 0) CellMarks.FoldButton(dc, CellMarks.FoldButtonRect(inner, look.Style.Alignment, CellMetrics.IndentStep(cells.NormalFont), Scale), look.FoldButton == 1, ink, Scale);
    }
}
