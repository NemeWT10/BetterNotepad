using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>Draws the pages of one range of a sheet: cells with repeated titles, grid and headings when asked for, drawings, header and footer.</summary>
internal sealed class SheetPagePainter(SheetContent content, PrintSetup setup, PrintGrid grid, IDrawingFactory? drawings)
{
    private const int Line = PrintGrid.Line;

    private static readonly SheetInk Paper = new(false, Rgba.White, Rgba.Black, Rgba.Black);

    private readonly PrintedCells _cells = new(content, setup.Page);
    private readonly PageSetup _page = setup.Page;
    private readonly Dictionary<SheetDrawing, IPiece?> _pieces = new(ReferenceEqualityComparer.Instance);
    private Dictionary<string, (Office.Xml.XElem Shape, string Part)>? _headerPictures;

    /// <summary>Where the cells begin on a page, in dots; the grid's first line lies half before it.</summary>
    private (double X, double Y) Origin(Stretch across, Stretch down)
    {
        double w = grid.HeadingWidth + Width(across) + 2 * Line, h = grid.HeadingHeight + Height(down) + 2 * Line;
        double x = PrintGrid.Dots(_page.Left) + (_page.CenterHorizontally ? Math.Max(0, Math.Floor((grid.RoomWidth - w) / 2)) : 0), y = PrintGrid.Dots(_page.Top) + (_page.CenterVertically ? Math.Max(0, Math.Floor((grid.RoomHeight - h) / 2)) : 0);
        return (x + Line, y + Line);
    }

    private long TitleWidth(Stretch across) => across.Titled ? grid.Columns.Span(grid.TitleColumns!.Value.First, grid.TitleColumns.Value.Last) : 0;

    private long TitleHeight(Stretch down) => down.Titled ? grid.Rows.Span(grid.TitleRows!.Value.First, grid.TitleRows.Value.Last) : 0;

    private long Width(Stretch across) => TitleWidth(across) + across.To - across.From;

    private long Height(Stretch down) => TitleHeight(down) + down.To - down.From;

    /// <param name="index">The page of the range.</param>
    public void Draw(DrawingContext dc, int index, HeaderFacts facts, bool first)
    {
        dc.PushTransform(Frozen(new ScaleTransform(72.0 / PrintGrid.Dpi, 72.0 / PrintGrid.Dpi)));
        Header(dc, facts, first);
        if (content.IsChart) Chart(dc);
        else Cells(dc, index);
        Footer(dc, facts, first);
        dc.Pop();
    }

    /// <summary>The place of cells on a page in points; empty when they are not on it.</summary>
    public Rect PlaceOf(int index, CellRange cells)
    {
        var (across, down) = grid[index];
        var (x, y) = Origin(across, down);
        x += grid.HeadingWidth + TitleWidth(across);
        y += grid.HeadingHeight + TitleHeight(down);
        double left = Math.Max(across.From, grid.Columns.Offset(cells.Left)), right = Math.Min(across.To, grid.Columns.Offset(cells.Right + 1)), top = Math.Max(down.From, grid.Rows.Offset(cells.Top)), bottom = Math.Min(down.To, grid.Rows.Offset(cells.Bottom + 1));
        if (right <= left || bottom <= top) return Rect.Empty;
        const double point = 72.0 / PrintGrid.Dpi;
        return new Rect((x + left - across.From) * point, (y + top - down.From) * point, (right - left) * point, (bottom - top) * point);
    }

    // ───────────── cells ─────────────

    private void Cells(DrawingContext dc, int index)
    {
        var (across, down) = grid[index];
        var (x, y) = Origin(across, down);
        if (content.RightToLeft)
        {
            // the first column stands on the right: everything is laid out from left to right and mirrored, texts are turned back
            double w = grid.HeadingWidth + Width(across), left = PrintGrid.Dots(_page.Left) + (_page.CenterHorizontally ? (grid.RoomWidth - w) / 2 : grid.RoomWidth - w);
            dc.PushTransform(Frozen(new MatrixTransform(-1, 0, 0, 1, x + left + w, 0)));
        }
        double bodyX = x + grid.HeadingWidth, bodyY = y + grid.HeadingHeight;
        long titleWidth = TitleWidth(across), titleHeight = TitleHeight(down);
        Stretch? titleColumns = across.Titled ? Of(grid.Columns, grid.TitleColumns!.Value) : null, titleRows = down.Titled ? Of(grid.Rows, grid.TitleRows!.Value) : null;
        if (grid.HeadingWidth > 0) Headings(dc, x, y, titleColumns, across, titleRows, down);
        if (titleRows is { } tr)
        {
            if (titleColumns is { } both) Band(dc, bodyX, bodyY, both, tr);
            Band(dc, bodyX + titleWidth, bodyY, across, tr);
        }
        if (titleColumns is { } tc) Band(dc, bodyX, bodyY + titleHeight, tc, down);
        Band(dc, bodyX + titleWidth, bodyY + titleHeight, across, down);
        if (content.Sheet.Drawings.Count > 0) Objects(dc, bodyX + titleWidth, bodyY + titleHeight, across, down);
        if (content.RightToLeft) dc.Pop();

        static Stretch Of(AxisMap axis, Band items) => new(axis.Offset(items.First), axis.Offset(items.Last + 1), false);
    }

    private void Band(DrawingContext dc, double x, double y, Stretch across, Stretch down)
    {
        int left = grid.Columns.IndexAt(across.From), right = grid.Columns.IndexAt(across.To - 1), top = grid.Rows.IndexAt(down.From), bottom = grid.Rows.IndexAt(down.To - 1);
        dc.PushClip(Frozen(new RectangleGeometry(new Rect(x - Line, y - Line, across.To - across.From + 2 * Line, down.To - down.From + 2 * Line))));
        dc.PushTransform(Frozen(new TranslateTransform(x - (across.From - grid.Columns.Offset(left)), y - (down.From - grid.Rows.Offset(top)))));
        new BandPainter(_cells, grid.Rows, grid.Columns, Paper) { GridLines = _page.GridLines, GridColor = Rgba.Black, Unit = Line, OnPaper = true, Mirrored = content.RightToLeft }.Paint(dc, top, bottom, left, right);
        dc.Pop();
        dc.Pop();
    }

    // ───────────── headings ─────────────

    private void Headings(DrawingContext dc, double x, double y, Stretch? titleColumns, Stretch across, Stretch? titleRows, Stretch down)
    {
        const double thick = 1.5 * Line;
        double w = grid.HeadingWidth, h = grid.HeadingHeight;
        var ink = Ink.Brush(Rgba.Black);
        var font = content.NormalFont;
        var style = new TextStyle(CellMetrics.Face(font), Math.Max(1, Math.Round(CellMetrics.Px(font.Size) * grid.Rows.Scale)), ink);
        double right = x + w, bottom = y + h;
        dc.DrawRectangle(ink, null, new Rect(x - thick, y - thick, thick, h + thick));
        dc.DrawRectangle(ink, null, new Rect(x - thick, y - thick, w + thick, thick));
        dc.DrawRectangle(ink, null, new Rect(x + w - thick, y - thick, thick, h + thick));
        dc.DrawRectangle(ink, null, new Rect(x - thick, y + h - thick, w + thick, thick));
        foreach (var s in new[] { titleColumns, across })
        {
            if (s is not { } part) continue;
            for (var c = grid.Columns.IndexAt(part.From); c >= 0 && grid.Columns.Offset(c) < part.To; c = grid.Columns.Next(c))
            {
                var size = grid.Columns.Size(c);
                Cell(ColumnName(c), new Rect(right, y, size, h));
                right += size;
                dc.DrawRectangle(ink, null, new Rect(right - thick, y - thick, thick, h + thick));
            }
        }
        dc.DrawRectangle(ink, null, new Rect(x, y - thick, right - x, thick));
        dc.DrawRectangle(ink, null, new Rect(x, y + h - thick, right - x, thick));
        foreach (var s in new[] { titleRows, down })
        {
            if (s is not { } part) continue;
            for (var r = grid.Rows.IndexAt(part.From); r >= 0 && grid.Rows.Offset(r) < part.To; r = grid.Rows.Next(r))
            {
                var size = grid.Rows.Size(r);
                Cell((r + 1).ToString(CultureInfo.InvariantCulture), new Rect(x, bottom, w, size));
                bottom += size;
                dc.DrawRectangle(ink, null, new Rect(x - thick, bottom - thick, w + thick, thick));
            }
        }
        dc.DrawRectangle(ink, null, new Rect(x - thick, y, thick, bottom - y));
        dc.DrawRectangle(ink, null, new Rect(x + w - thick, y, thick, bottom - y));

        void Cell(string text, Rect at)
        {
            var t = CellText.Single(text, style, grid.Rows.Scale);
            if (content.RightToLeft) dc.PushTransform(Frozen(new MatrixTransform(-1, 0, 0, 1, at.Left + at.Right, 0)));
            t.Draw(dc, at.X, at.Bottom - t.Height, at.Width - Line / 2.0, 0.5);
            if (content.RightToLeft) dc.Pop();
        }
    }

    private static string ColumnName(int column) => new CellRef(0, column).ToString()[..^1];

    // ───────────── drawings ─────────────

    private void Objects(DrawingContext dc, double x, double y, Stretch across, Stretch down)
    {
        var page = new Rect(across.From, down.From, across.To - across.From, down.To - down.From);
        var clipped = false;
        foreach (var d in content.Sheet.Drawings)
        {
            if (d.Hidden) continue;
            var place = ObjectPlace.Of(d.Anchor, grid.Rows, grid.Columns, grid.Rows.Scale);
            if (place.Width <= 0 || place.Height <= 0 || !place.IntersectsWith(page)) continue;
            if (Piece(d, place.Size) is not { } piece) continue;
            if (!clipped) dc.PushClip(Frozen(new RectangleGeometry(new Rect(x - Line, y - Line, page.Width + 2 * Line, page.Height + 2 * Line))));
            clipped = true;
            var m = new Matrix(place.Width / Math.Max(0.1, piece.Width), 0, 0, place.Height / Math.Max(0.1, piece.Height), x + place.X - across.From, y + place.Y - down.From);
            if (content.RightToLeft) m = new Matrix(-m.M11, 0, 0, m.M22, m.OffsetX + place.Width, m.OffsetY);
            dc.PushTransform(Frozen(new MatrixTransform(m)));
            piece.Draw(dc);
            dc.Pop();
        }
        if (clipped) dc.Pop();
    }

    /// <summary>The drawing at its size on an unscaled sheet: letters and lines in it shrink with the sheet.</summary>
    private IPiece? Piece(SheetDrawing d, Size dots)
    {
        if (_pieces.TryGetValue(d, out var known)) return known;
        if (Pivoting.SlicerArt.Is(d)) return _pieces[d] = Pivoting.SlicerArt.Make(content.Sheet, d, new Size(dots.Width / grid.Rows.Scale * 72 / 96, dots.Height / grid.Rows.Scale * 72 / 96));
        if (drawings is null || d.Element is not { } element) return null;
        var size = new Size(Math.Round(dots.Width / grid.Rows.Scale * 72 / 96, 1), Math.Round(dots.Height / grid.Rows.Scale * 72 / 96, 1));
        return _pieces[d] = Make(element, size, d.Part ?? content.Sheet.Part ?? "");
    }

    private IPiece? Make(Office.Xml.XElem element, Size size, string part)
    {
        try
        {
            return drawings?.Create(element, size, new DrawingScope(content.Book.Package, part, content.Book.Theme));
        }
        catch (Exception ex) when (ex is not OperationCanceledException and not OutOfMemoryException)
        {
            return null; // one odd drawing must not stop the whole print
        }
    }

    /// <summary>A chart sheet: its chart fills the page between the margins.</summary>
    private void Chart(DrawingContext dc)
    {
        const double point = 72.0 / PrintGrid.Dpi;
        double x = PrintGrid.Dots(_page.Left), y = PrintGrid.Dots(_page.Top);
        foreach (var d in content.Sheet.Drawings)
        {
            if (d.Hidden || d.Element is not { } element) continue;
            var size = new Size(grid.RoomWidth * point, grid.RoomHeight * point);
            if (!_pieces.TryGetValue(d, out var piece)) _pieces[d] = piece = Make(element, size, d.Part ?? content.Sheet.Part ?? "");
            if (piece is null) continue;
            dc.PushTransform(Frozen(new MatrixTransform(1 / point, 0, 0, 1 / point, x, y)));
            piece.Draw(dc);
            dc.Pop();
        }
    }

    // ───────────── header and footer ─────────────

    private void Header(DrawingContext dc, HeaderFacts facts, bool first) => Edge(dc, Choose(facts, first, _page.FirstHeader, _page.EvenHeader, _page.OddHeader), facts, first, false);

    private void Footer(DrawingContext dc, HeaderFacts facts, bool first) => Edge(dc, Choose(facts, first, _page.FirstFooter, _page.EvenFooter, _page.OddFooter), facts, first, true);

    private string? Choose(HeaderFacts facts, bool first, string? one, string? even, string? odd) =>
        _page.DifferentFirst && first ? one : _page.DifferentOddEven && facts.Page % 2 == 0 ? even : odd;

    private void Edge(DrawingContext dc, string? text, HeaderFacts facts, bool first, bool footer)
    {
        if (string.IsNullOrEmpty(text)) return;
        var scale = PrintGrid.Dpi / 96.0 * (_page.HeaderScales ? grid.Percent / 100.0 : 1);
        double left = PrintGrid.Dots(_page.HeaderAlignsWithMargins ? _page.Left : 0.7) + Line, right = grid.PaperWidth - PrintGrid.Dots(_page.HeaderAlignsWithMargins ? _page.Right : 0.7) - Line;
        var parts = HeaderText.Read(text, facts, content.NormalFont);
        for (var i = 0; i < 3; i++)
        {
            if (parts[i].Picture) Picture(i);
            if (parts[i].Runs.Count == 0) continue;
            var runs = new StyledText[parts[i].Runs.Count];
            for (var k = 0; k < runs.Length; k++)
            {
                var (words, f) = parts[i].Runs[k];
                var color = _page.BlackAndWhite ? null : content.Palette.Resolve(f.Color);
                runs[k] = new StyledText(words, new TextStyle(CellMetrics.Face(f), Math.Max(1, Math.Round(CellMetrics.Px(f.Size) * scale)), Ink.Brush(color ?? Rgba.Black), f.Underline, f.Strike, f.Script));
            }
            var t = CellText.Layout(runs, double.PositiveInfinity, true, scale);
            var y = footer ? grid.PaperHeight - PrintGrid.Dots(_page.Footer) - Line - t.Height : PrintGrid.Dots(_page.Header) + Line;
            t.Draw(dc, left, y, right - left, i / 2.0);
        }

        void Picture(int part)
        {
            _headerPictures ??= HeaderPictures.Of(content.Sheet);
            var name = "LCR"[part] + (footer ? "F" : "H");
            var suffix = _page.DifferentFirst && first ? "FIRST" : _page.DifferentOddEven && facts.Page % 2 == 0 ? "EVEN" : "";
            if (!_headerPictures.TryGetValue(name + suffix, out var found) || HeaderPictures.SizeOf(found.Shape) is not { } size || Make(found.Shape, size, found.Part) is not { } piece) return;
            double k = scale * 96 / 72, w = size.Width * k, h = size.Height * k;
            var x = left + (right - left - w) * part / 2;
            dc.PushTransform(Frozen(new MatrixTransform(k, 0, 0, k, x, footer ? grid.PaperHeight - PrintGrid.Dots(_page.Footer) - h : PrintGrid.Dots(_page.Header))));
            piece.Draw(dc);
            dc.Pop();
        }
    }

    private static T Frozen<T>(T f) where T : Freezable
    {
        f.Freeze();
        return f;
    }
}
