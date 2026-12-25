using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>A shape somebody writes in, as it is shown meanwhile. The caret and the selection are drawn over it in every pane.</summary>
/// <param name="Element">Its XML with what was typed, maybe not in the workbook yet.</param>
/// <param name="Body">The a:txBody the caret is in.</param>
internal sealed record WrittenShape(SheetDrawing Item, XElem Element, XElem Body, TextSpot From, TextSpot To, TextSpot Caret);

/// <summary>Text in shapes: where it is, and the caret in it.</summary>
internal sealed partial class SheetSurface
{
    private WrittenShape? _written;
    private (XElem Element, Size Size, IPiece? Piece) _writtenPiece;
    private DispatcherTimer? _blink;
    private int _beats;

    /// <summary>The shape somebody writes in; null = nobody does.</summary>
    public WrittenShape? Written
    {
        get => _written;
        set
        {
            var old = _written;
            _written = value;
            if (value is null)
            {
                _blink?.Stop();
                // what was drawn while writing is what the shape looks like now
                if (old is not null && _writtenPiece.Piece is not null && !HidesOverflow(old)) _pieces[old.Item] = (_writtenPiece.Size, _writtenPiece.Piece);
                else if (old is not null) MakeNow(old.Item);
                _writtenPiece = default;
            }
            if (!ReferenceEquals(old?.Element, value?.Element) || !ReferenceEquals(old?.Item, value?.Item)) InvalidateObjects();
            InvalidateOver();
            Beat(restart: true);
        }
    }

    /// <summary>The shape somebody writes in; saving makes a new object of the same drawing.</summary>
    private bool IsWritten(SheetDrawing d) => _written is { } w && IsSame(w.Item, d);

    private static bool IsSame(SheetDrawing a, SheetDrawing b) => ReferenceEquals(a, b) || a.Id == b.Id && a.Name == b.Name;

    /// <summary>Saving makes new objects of drawings nobody changed since: they look as they did, so nothing flickers.</summary>
    private IPiece? StandIn(SheetDrawing d)
    {
        foreach (var (known, made) in _pieces)
            if (made.Piece is not null && IsSame(known, d) && known.OriginXml == d.OriginXml) return made.Piece;
        return null;
    }

    private static bool HidesOverflow(WrittenShape w) => w.Body.Child("a:bodyPr")?["vertOverflow"] == "clip";

    /// <summary>At once instead of in the background: nothing flickers when writing ends.</summary>
    private void MakeNow(SheetDrawing d)
    {
        if (DrawingFactory is not { } factory || d.Element is not { } element || _content is null) return;
        var points = PointsOf(PlaceOf(d.Anchor).Size);
        _pieces[d] = (points, Make(factory, element, points, ScopeOf(d)));
    }

    private Size PointsOf(Size pixels) => new(Math.Round(pixels.Width / Scale * 72 / 96, 1), Math.Round(pixels.Height / Scale * 72 / 96, 1));

    private DrawingScope ScopeOf(SheetDrawing d) =>
        new(_content!.Book.Package, d.Part ?? _content.Sheet.Part ?? "", _content.Book.Theme) { Text = new DrawingTextLayout(_content.Book.Theme) };

    private static IPiece? Make(IDrawingFactory factory, XElem element, Size points, DrawingScope scope)
    {
        try
        {
            return factory.Create(element, points, scope);
        }
        catch (Exception)
        {
            return null; // drawn as a box: one odd drawing must not take the sheet down
        }
    }

    /// <summary>The shape being written in is laid out with every letter, before anybody asks where the caret is.</summary>
    private IPiece? WrittenPiece(WrittenShape w, Size points)
    {
        if (ReferenceEquals(_writtenPiece.Element, w.Element) && _writtenPiece.Size == points) return _writtenPiece.Piece;
        var piece = DrawingFactory is { } factory ? Make(factory, w.Element, points, ScopeOf(w.Item) with { ShowsAllText = true }) : null;
        _writtenPiece = (w.Element, points, piece);
        return piece;
    }

    /// <summary>The text somebody writes in, as it is laid out now.</summary>
    public TextPlace? WrittenText => _written is { } w && _content is not null ? TextIn(WrittenPiece(w, PointsOf(PlaceOf(w.Item.Anchor).Size)), w.Body) : null;

    private static TextPlace? TextIn(IPiece? piece, XElem body)
    {
        if (piece is ITextHolder h)
            foreach (var t in h.Texts)
                if (t.Text is IEditableText e && ReferenceEquals(e.Content, body)) return t;
        return null;
    }

    /// <summary>What a drawing looks like now, made at once when it was not drawn yet.</summary>
    public IPiece? PieceNow(SheetDrawing d)
    {
        if (IsWritten(d)) return WrittenPiece(_written!, PointsOf(PlaceOf(d.Anchor).Size));
        if (_pieces.TryGetValue(d, out var known) && known.Piece is not null) return known.Piece;
        MakeNow(d);
        return _pieces.TryGetValue(d, out known) ? known.Piece : null;
    }

    /// <summary>From the points of a drawing's piece to the pixels of the pane at (x, y) of the surface.</summary>
    private Matrix ToScreen(SheetDrawing d, IPiece piece, Track rows, Track columns)
    {
        var place = PlaceOf(d.Anchor);
        var m = new Matrix(place.Width / Math.Max(0.1, piece.Width), 0, 0, place.Height / Math.Max(0.1, piece.Height), 0, 0);
        m.Translate(MirrorX(columns.ToScreen((long)place.X), place.Width), rows.ToScreen((long)place.Y));
        return m;
    }

    /// <summary>A point of the surface (<see cref="ToPixels"/>) in the measures of a text.</summary>
    public Point InText(SheetDrawing d, IPiece piece, in TextPlace text, Point p) => Back(d, piece, text.Place, p);

    private Point Back(SheetDrawing d, IPiece piece, Matrix place, Point p)
    {
        var m = place * ToScreen(d, piece, Layout.RowTrackAt(p.Y), Layout.ColumnTrackAt(p.X));
        if (!m.HasInverse) return default;
        m.Invert();
        return m.Transform(new Point(Mirrored ? Layout.Width - p.X : p.X, p.Y));
    }

    /// <summary>
    /// The text of a drawing a click at a point (pixels) means: on its letters, in a text box anywhere but at the edge;
    /// <paramref name="anywhere"/>: in any shape that has room for text there.
    /// </summary>
    public TextPlace? TextAt(SheetDrawing d, Point p, bool anywhere = false)
    {
        if (d.Kind is not (DrawingKind.Shape or DrawingKind.Group) || PieceNow(d) is not ITextHolder holder) return null;
        var texts = holder.Texts;
        var element = IsWritten(d) ? _written!.Element : d.Element;
        for (var i = texts.Count - 1; i >= 0; i--)
        {
            var t = texts[i];
            if (t.Text is not IEditableText e) continue;
            if (!anywhere && e.IsOnText(Back(d, holder, t.Place, p)) && (t.Cut is not { } cut || cut.Contains(Back(d, holder, t.Place, p)))) return t;
            var inside = Back(d, holder, t.Shape, p);
            // some pixels along the edge belong to the box
            var edge = anywhere || !IsTextBox(element, e.Content) ? 0 : 5 * _ppd / Scale * 72 / 96;
            if ((anywhere || IsTextBox(element, e.Content)) && t.Room is var r && r.Width > 2 * edge && r.Height > 2 * edge && Rect.Inflate(r, -edge, -edge).Contains(inside)) return t;
        }
        return null;
    }

    private static bool IsTextBox(XElem? drawing, XElem body) => ShapeOf(drawing, body)?.Path("xdr:nvSpPr", "xdr:cNvSpPr")?.Bool("txBox") == true;

    private static XElem? ShapeOf(XElem? e, XElem body)
    {
        if (e is null) return null;
        foreach (var c in e.Children)
            if (ReferenceEquals(c, body)) return e;
            else if (c.Local is "sp" or "grpSp" && ShapeOf(c, body) is { } found) return found;
        return null;
    }

    // ───────────── caret ─────────────

    private void DrawWritten(DrawingContext dc, Pane p)
    {
        using var caret = p.Caret.RenderOpen();
        if (_written is not { } w || WrittenText is not { Text: IEditableText text } place || _writtenPiece.Piece is not { } piece) return;
        var m = place.Place * ToScreen(w.Item, piece, p.Rows, p.Columns);
        // the letters were made to be read on what is behind them: light letters stand on something dark
        var ink = text.LooksOf(w.Caret, w.Caret) is [var (_, _, look), ..] ? look.Color : Rgba.Black;
        var middle = place.Place.Transform(text.CaretAt(w.Caret).TopLeft);
        var onPaper = !DarkPaper.IsGround(piece, middle);
        var light = onPaper ? _paper.IsDark : ink.Luma > 0.6;
        if (w.From != w.To)
        {
            var brush = light ? Ink.Brush(Rgba.From(0x66, 0xFF, 0xFF, 0xFF)) : Selecting;
            dc.PushTransform(Frozen(new MatrixTransform(m)));
            foreach (var r in text.BoxesOf(w.From, w.To)) dc.DrawRectangle(brush, null, r);
            dc.Pop();
        }
        var c = text.CaretAt(w.Caret);
        Point top = m.Transform(c.TopLeft), bottom = m.Transform(c.BottomLeft);
        var wide = Math.Max(1, Math.Round(1.25 * _ppd));
        var pen = new Pen(light ? Brushes.White : Brushes.Black, wide);
        if (Math.Abs(top.X - bottom.X) < 0.01) top.X = bottom.X = Math.Round(top.X) + wide / 2; // on whole pixels, or it is a blurred stripe
        caret.DrawLine(Frozen(pen), top, bottom);
    }

    /// <summary>Where the caret is in the main pane, in DIPs of this element.</summary>
    public Rect? CaretRect
    {
        get
        {
            if (_written is not { } w || WrittenText is not { Text: IEditableText text } place || _writtenPiece.Piece is not { } piece) return null;
            var r = Rect.Transform(text.CaretAt(w.Caret), place.Place * ToScreen(w.Item, piece, Layout.MainRows, Layout.MainColumns));
            return new Rect(r.X / _ppd, r.Y / _ppd, r.Width / _ppd, r.Height / _ppd);
        }
    }

    /// <summary>Scrolls as far as needed to see the caret.</summary>
    public void RevealCaret()
    {
        if (_written is not { } w || WrittenText is not { Text: IEditableText text } place || _writtenPiece.Piece is not { } piece) return;
        Track rows = Layout.MainRows, columns = Layout.MainColumns;
        var r = Rect.Transform(text.CaretAt(w.Caret), place.Place * ToScreen(w.Item, piece, rows, columns));
        if (Mirrored) r.X = Layout.Width - r.Right;
        // in a frozen part it is always there
        if (Layout.RowTracks.Length > 1 && r.Top + rows.Scroll - rows.Start < rows.Axis.Offset(rows.From) || Layout.ColumnTracks.Length > 1 && r.X + columns.Scroll - columns.Start < columns.Axis.Offset(columns.From)) return;
        var edge = 6 * _ppd;
        double y = r.Bottom + edge > rows.End ? r.Bottom + edge - rows.End : r.Top - edge < rows.Start ? r.Top - edge - rows.Start : 0;
        double x = r.Right + edge > columns.End ? r.Right + edge - columns.End : r.X - edge < columns.Start ? r.X - edge - columns.Start : 0;
        if (y != 0 && rows.ScrollTo(rows.Scroll + (long)Math.Round(y)) | (x != 0 && columns.ScrollTo(columns.Scroll + (long)Math.Round(x)))) ScrollMoved();
    }

    private Brush Selecting
    {
        get
        {
            var c = Theme.Mark is SolidColorBrush s ? s.Color : Colors.SteelBlue;
            return Ink.Brush(Rgba.From(0x55, c.R, c.G, c.B));
        }
    }

    private void Beat(bool restart)
    {
        if (restart)
        {
            _beats = 0;
            foreach (var p in _panes) p.Caret.Opacity = 1;
            if (_written is null || !IsVisible) return;
            if (_blink is null)
            {
                _blink = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(530) };
                _blink.Tick += (_, _) => Beat(restart: false);
                IsVisibleChanged += (_, _) => Beat(restart: true);
                Unloaded += (_, _) => _blink.Stop();
            }
            _blink.Stop();
            _blink.Start();
            return;
        }
        // nobody writes any more: it stays on and costs nothing
        if (_written is null || !IsVisible || ++_beats >= 20)
        {
            _blink!.Stop();
            foreach (var p in _panes) p.Caret.Opacity = 1;
            return;
        }
        foreach (var p in _panes) p.Caret.Opacity = IsActive && _beats % 2 == 1 ? 0 : 1;
    }
}
