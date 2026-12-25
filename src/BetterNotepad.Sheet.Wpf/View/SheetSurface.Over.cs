using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>A range outlined over the cells: a reference of the formula being edited, a place something is dragged to.</summary>
/// <param name="Current">The reference the caret is in: filled too.</param>
internal readonly record struct RangeMark(CellRange Range, Rgba Color, bool Current = false);

/// <summary>The layer over the cells: selection with its fill handle, copied ranges, formula references, page breaks, handles of a selected drawing.</summary>
internal sealed partial class SheetSurface
{
    private IReadOnlyList<RangeMark> _marks = [];
    private IReadOnlyList<CellRange> _copied = [];
    private CellRange? _fillTo, _dropAt;
    private double _march;
    private (Rect From, long Start)? _glide;
    private Rect _lastSelection;

    /// <summary>References of the formula being edited.</summary>
    public IReadOnlyList<RangeMark> Marks
    {
        get => _marks;
        set
        {
            if (_marks.Count == 0 && value.Count == 0) return;
            _marks = value;
            InvalidateOver();
        }
    }

    /// <summary>Copied or cut ranges, with a dashed line around them.</summary>
    public IReadOnlyList<CellRange> Copied
    {
        get => _copied;
        set
        {
            if (_copied.Count == 0 && value.Count == 0) return;
            _copied = value;
            InvalidateOver();
        }
    }

    /// <summary>What the fill handle would fill.</summary>
    public CellRange? FillTo
    {
        get => _fillTo;
        set
        {
            if (_fillTo == value) return;
            _fillTo = value;
            InvalidateOver();
        }
    }

    /// <summary>Where dragged cells would land.</summary>
    public CellRange? DropAt
    {
        get => _dropAt;
        set
        {
            if (_dropAt == value) return;
            _dropAt = value;
            InvalidateOver();
        }
    }

    /// <summary>The fill handle is shown (editing is allowed and nothing is being edited).</summary>
    public bool ShowsHandle { get; set; } = true;

    /// <summary>The view has the keyboard: the selection wears the accent color, otherwise it is quiet.</summary>
    public bool IsActive { get; set; } = true;

    /// <summary>While a cell is edited its frame belongs to the editor.</summary>
    public bool HidesFrame { get; set; }

    /// <summary>Selection moves glide; the app's Animations switch.</summary>
    public Func<bool> Animated { get; set; } = static () => false;

    /// <summary>Page break lines (set after the print layout was computed): row and column a page starts at, and whether by hand.</summary>
    public IReadOnlyList<(int Index, bool ByHand)> RowBreaks { get; set; } = [];

    public IReadOnlyList<(int Index, bool ByHand)> ColumnBreaks { get; set; } = [];

    public IReadOnlyList<CellRange> PrintArea { get; set; } = [];

    /// <summary>The square at the corner of the selection, in pixels; empty when it is not shown.</summary>
    public Rect HandleRect
    {
        get
        {
            if (_overlay is not null || !ShowsHandle || HidesFrame || _content?.IsChart == true || Selection is not { Ranges.Count: 1 } s || SelectedObject is not null) return Rect.Empty;
            var r = s.Current;
            Track rows = Layout.RowTrackOf(r.Bottom), columns = Layout.ColumnTrackOf(r.Right);
            double x = SelectionModel.IsWholeRows(r) ? columns.Start : columns.ScreenOf(r.Right + 1), y = SelectionModel.IsWholeColumns(r) ? rows.Start : rows.ScreenOf(r.Bottom + 1);
            var size = Math.Round(7 * _ppd);
            if (x > columns.End + size || y > rows.End + size || x < columns.Start || y < rows.Start) return Rect.Empty;
            return new Rect(x - Math.Round(4 * _ppd), y - Math.Round(4 * _ppd), size, size);
        }
    }

    /// <summary>The frame of the selection for the mouse: near its edge cells can be dragged away.</summary>
    public bool IsOnFrame(Point pixels)
    {
        if (Selection is not { Ranges.Count: 1 } s || HidesFrame) return false;
        var r = RectIn(s.Current, Layout.RowTrackAt(pixels.Y), Layout.ColumnTrackAt(pixels.X));
        var grip = 3 * _ppd;
        var outer = Rect.Inflate(r, grip, grip);
        return outer.Contains(pixels) && !(r.Width > 2 * grip && r.Height > 2 * grip && Rect.Inflate(r, -grip, -grip).Contains(pixels));
    }

    /// <summary>A block of cells in the coordinates of a pane, cut a little outside of it (whole columns are millions of pixels long).</summary>
    private Rect RectIn(CellRange r, Track rows, Track columns)
    {
        const int far = 40;
        double x0 = Math.Clamp(columns.ScreenOf(r.Left), columns.Start - far, columns.End + far), x1 = Math.Clamp(columns.ScreenOf(r.Right + 1), columns.Start - far, columns.End + far);
        double y0 = Math.Clamp(rows.ScreenOf(r.Top), rows.Start - far, rows.End + far), y1 = Math.Clamp(rows.ScreenOf(r.Bottom + 1), rows.Start - far, rows.End + far);
        return new Rect(x0, y0, Math.Max(0, x1 - x0), Math.Max(0, y1 - y0));
    }

    private Rect Mirror(Rect r) => Mirrored ? new Rect(Layout.Width - r.Right, r.Y, r.Width, r.Height) : r;

    // ───────────── selection gliding from cell to cell ─────────────

    /// <summary>The selection moved: for a tenth of a second its frame is on the way.</summary>
    public void SelectionMoved()
    {
        InvalidateHeadings();
        InvalidateOver();
        if (Selection is not { } s || !IsLoaded || !Animated())
        {
            StopGlide();
            return;
        }
        var to = RectIn(s.Current, Layout.RowTrackOf(s.Current.Top), Layout.ColumnTrackOf(s.Current.Left));
        if (_lastSelection.IsEmpty || _lastSelection.Width <= 0 || to == _lastSelection || (to.TopLeft - _lastSelection.TopLeft).Length > 1200 * _ppd)
        {
            StopGlide();
            return;
        }
        var running = _glide is not null;
        _glide = (running ? Between(_glide!.Value.From, _lastSelection, Progress()) : _lastSelection, System.Diagnostics.Stopwatch.GetTimestamp());
        if (!running) CompositionTarget.Rendering += OnGlide;
    }

    private double Progress() => _glide is not { } g ? 1 : Math.Clamp(System.Diagnostics.Stopwatch.GetElapsedTime(g.Start).TotalMilliseconds / 90, 0, 1);

    private void OnGlide(object? sender, EventArgs e)
    {
        if (Progress() >= 1) StopGlide();
        InvalidateOver();
    }

    private void StopGlide()
    {
        if (_glide is null) return;
        _glide = null;
        CompositionTarget.Rendering -= OnGlide;
    }

    private static Rect Between(Rect a, Rect b, double t)
    {
        t = 1 - Math.Pow(1 - t, 3);
        double M(double x, double y) => x + (y - x) * t;
        return new Rect(Math.Round(M(a.X, b.X)), Math.Round(M(a.Y, b.Y)), Math.Max(0, Math.Round(M(a.Width, b.Width))), Math.Max(0, Math.Round(M(a.Height, b.Height))));
    }

    // ───────────── overlay ─────────────

    private SheetOverlay? _overlay;

    /// <summary>Takes the place of selection, marks and page breaks.</summary>
    public SheetOverlay? Overlay
    {
        get => _overlay;
        set
        {
            if (ReferenceEquals(_overlay, value)) return;
            if (_overlay is not null) _overlay.Changed -= OnOverlayChanged;
            _overlay = value;
            if (value is not null) value.Changed += OnOverlayChanged;
            OnOverlayChanged();
        }
    }

    private void OnOverlayChanged()
    {
        InvalidateOver();
        InvalidateHeadings();
    }

    private OverlayPane PaneFor(Pane p) => new(p.Rows, p.Columns, Layout, Scale, _ppd, Mirrored) { IsDark = _paper.IsDark };

    /// <summary>What lies at a point given in <see cref="ToPixels"/> coordinates.</summary>
    public OverlayPoint PointAt(Point p)
    {
        var shown = new Point(Mirrored ? Layout.Width - p.X : p.X, p.Y);
        if (p.X < 0 || p.Y < 0 || p.X >= Layout.Width || p.Y >= Layout.Height) return new OverlayPoint(shown, OverlayPlace.Outside, NearRow(), NearColumn());
        var (left, top) = (p.X < Layout.HeadingWidth, p.Y < Layout.HeadingHeight);
        if (left && top) return new OverlayPoint(shown, OverlayPlace.Corner, -1, -1);
        return left ? new OverlayPoint(shown, OverlayPlace.RowHeading, NearRow(), -1) : top ? new OverlayPoint(shown, OverlayPlace.ColumnHeading, -1, NearColumn())
            : new OverlayPoint(shown, OverlayPlace.Cells, NearRow(), NearColumn());

        // outside, while something is dragged: the nearest row or column in view
        int NearRow() => Math.Clamp(p.Y, Layout.HeadingHeight, Math.Max(Layout.HeadingHeight, Layout.Height - 1)) is var y ? Layout.RowTrackAt(y).IndexAt(y) : 0;
        int NearColumn() => Math.Clamp(p.X, Layout.HeadingWidth, Math.Max(Layout.HeadingWidth, Layout.Width - 1)) is var x ? Layout.ColumnTrackAt(x).IndexAt(x) : 0;
    }

    // ───────────── drawing ─────────────

    private void DrawOver(Pane p)
    {
        using var dc = p.Over.RenderOpen();
        if (p.Rows.Length <= 0 || p.Columns.Length <= 0 || _content!.IsChart) return;
        if (_overlay is not null)
        {
            _overlay.DrawCells(dc, PaneFor(p));
            return;
        }
        var ink = Theme;
        DrawEmptyReports(dc, p);
        Breaks(dc, p);
        DrawCircles(dc, p);
        DrawNotes(dc, p);
        if (Selection is { } s && SelectedObject is null) Selected(dc, p, s);
        foreach (var r in _copied) Dashes(dc, RectIn(r, p.Rows, p.Columns), ink.Mark);
        foreach (var m in _marks)
        {
            var r = RectIn(m.Range, p.Rows, p.Columns);
            if (r.Width <= 0 || r.Height <= 0) continue;
            var brush = Ink.Brush(m.Color);
            if (m.Current) dc.DrawRectangle(Ink.Brush(Rgba.From(0x22, m.Color.R, m.Color.G, m.Color.B)), null, Mirror(r));
            Frame(dc, r, brush, Math.Max(1, Math.Round(1.5 * _ppd)));
            var dot = Math.Round(5 * _ppd);
            foreach (var corner in new[] { r.TopLeft, r.TopRight, r.BottomLeft, r.BottomRight })
                dc.DrawRectangle(brush, null, Mirror(new Rect(corner.X - dot / 2 - _ppd / 2, corner.Y - dot / 2 - _ppd / 2, dot, dot)));
        }
        if (_fillTo is { } f) Dashes(dc, RectIn(f, p.Rows, p.Columns), ink.Mark);
        DrawInsertMark(dc, p);
        if (_dropAt is { } d) Frame(dc, RectIn(d, p.Rows, p.Columns), ink.Mark, Math.Round(2 * _ppd));
        DrawWritten(dc, p);
        DrawObjectHandles(dc, p);
    }

    private void Selected(DrawingContext dc, Pane p, SelectionModel s)
    {
        var ink = Theme;
        var brush = IsActive ? ink.Mark : ink.Faint;
        var thick = Math.Round(2 * _ppd);
        var active = _content!.MergeAt(s.Active.Row, s.Active.Column) ?? new CellRange(s.Active);
        var hole = RectIn(active, p.Rows, p.Columns);
        var several = s.Ranges.Count > 1;
        for (var i = 0; i < s.Ranges.Count; i++)
        {
            var range = s.Ranges[i];
            var r = RectIn(range, p.Rows, p.Columns);
            if (r.Width <= 0 || r.Height <= 0) continue;
            if (several || range != active) FillAround(dc, r, i == s.ActiveRange ? hole : Rect.Empty, ink.Fill);
            if (several) Frame(dc, r, brush, Math.Max(1, Math.Round(_ppd)));
        }
        if (HidesFrame) return;
        if (several)
        {
            Frame(dc, hole, brush, Math.Max(1, Math.Round(_ppd)));
            return;
        }
        var frame = RectIn(s.Current, p.Rows, p.Columns);
        if (ReferenceEquals(p.Rows, Layout.RowTrackOf(s.Current.Top)) && ReferenceEquals(p.Columns, Layout.ColumnTrackOf(s.Current.Left)))
        {
            _lastSelection = frame;
            if (_glide is { } g) frame = Between(g.From, frame, Progress());
        }
        if (frame.Width <= 0 || frame.Height <= 0) return;
        // just inside of it a thin line of paper: on white it is not seen, in a dark cell it sets the frame off
        var line = Math.Max(1, Math.Round(_ppd));
        if (frame.Width > 6 * line && frame.Height > 6 * line) dc.DrawRectangle(null, ink.Pen(_paper.PaperBrush, line), Mirror(new Rect(frame.X + line / 2, frame.Y + line / 2, frame.Width - 2 * line, frame.Height - 2 * line)));
        Frame(dc, frame, brush, thick);
        if (_glide is null && HandleRect is { IsEmpty: false } h && IsActive)
        {
            dc.DrawRectangle(_paper.PaperBrush, null, Mirror(new Rect(h.X - _ppd, h.Y - _ppd, h.Width + _ppd, h.Height + _ppd)));
            dc.DrawRectangle(brush, null, Mirror(new Rect(h.X, h.Y, h.Width - _ppd, h.Height - _ppd)));
        }
    }

    /// <summary>A frame on the gridlines around cells: one line's width of it lies on the cells' own edge.</summary>
    private void Frame(DrawingContext dc, Rect r, Brush brush, double thick)
    {
        if (r.Width <= 0 || r.Height <= 0) return;
        r = Mirror(r);
        double line = Math.Max(1, Math.Round(_ppd)), x0 = r.X - thick, y0 = r.Y - thick, x1 = r.Right - line + (thick > line ? line : 0), y1 = r.Bottom - line + (thick > line ? line : 0);
        dc.DrawRectangle(brush, null, new Rect(x0, y0, x1 - x0, thick));
        dc.DrawRectangle(brush, null, new Rect(x0, y1 - thick + line, x1 - x0, thick));
        dc.DrawRectangle(brush, null, new Rect(x0, y0, thick, y1 - y0 + line));
        dc.DrawRectangle(brush, null, new Rect(x1 - thick + line, y0, thick, y1 - y0 + line));
    }

    private void FillAround(DrawingContext dc, Rect r, Rect hole, Brush fill)
    {
        hole.Intersect(r);
        if (hole.IsEmpty || hole.Width <= 0 || hole.Height <= 0)
        {
            dc.DrawRectangle(fill, null, Mirror(r));
            return;
        }
        Part(new Rect(r.X, r.Y, r.Width, hole.Y - r.Y));
        Part(new Rect(r.X, hole.Bottom, r.Width, r.Bottom - hole.Bottom));
        Part(new Rect(r.X, hole.Y, hole.X - r.X, hole.Height));
        Part(new Rect(hole.Right, hole.Y, r.Right - hole.Right, hole.Height));

        void Part(Rect a)
        {
            if (a.Width > 0 && a.Height > 0) dc.DrawRectangle(fill, null, Mirror(a));
        }
    }

    private void Dashes(DrawingContext dc, Rect r, Brush brush)
    {
        if (r.Width <= 0 || r.Height <= 0) return;
        r = Mirror(r);
        var w = Math.Max(1, Math.Round(1.5 * _ppd));
        dc.DrawRectangle(null, new Pen(_paper.PaperBrush, w), new Rect(r.X - w / 2, r.Y - w / 2, r.Width, r.Height));
        var pen = new Pen(brush, w) { DashStyle = new DashStyle([4, 3], _march), DashCap = PenLineCap.Flat };
        dc.DrawRectangle(null, Frozen(pen), new Rect(r.X - w / 2, r.Y - w / 2, r.Width, r.Height));
    }

    /// <summary>The line around copied cells runs for a moment when they are copied, then stands still and costs nothing.</summary>
    public void March()
    {
        if (!IsLoaded || !Animated() || _marching) return;
        _marching = true;
        var start = System.Diagnostics.Stopwatch.GetTimestamp();
        CompositionTarget.Rendering += Step;

        void Step(object? sender, EventArgs e)
        {
            var t = System.Diagnostics.Stopwatch.GetElapsedTime(start).TotalSeconds;
            if (t > 1.4 || _copied.Count == 0 || !IsVisible)
            {
                CompositionTarget.Rendering -= Step;
                _marching = false;
                return;
            }
            _march = -7 * 2.2 * (1 - Math.Pow(1 - t / 1.4, 2)) % 7;
            InvalidateOver();
        }
    }

    private bool _marching;

    private void Breaks(DrawingContext dc, Pane p)
    {
        if (RowBreaks.Count == 0 && ColumnBreaks.Count == 0 && PrintArea.Count == 0) return;
        var ink = Theme;
        double w = Math.Max(1, Math.Round(_ppd));
        var solid = ink.Pen(ink.Dim, w);
        var dashed = Frozen(new Pen(ink.Dim, w) { DashStyle = new DashStyle([4, 3], 0), DashCap = PenLineCap.Flat });
        foreach (var (row, hand) in RowBreaks)
        {
            var y = p.Rows.ScreenOf(row) - w / 2;
            if (row >= p.Rows.From && y >= p.Rows.Start && y <= p.Rows.End) dc.DrawLine(hand ? solid : dashed, new Point(p.Area.Left, y), new Point(p.Area.Right, y));
        }
        foreach (var (column, hand) in ColumnBreaks)
        {
            var x = p.Columns.ScreenOf(column) - w / 2;
            if (column < p.Columns.From || x < p.Columns.Start || x > p.Columns.End) continue;
            if (Mirrored) x = Layout.Width - x;
            dc.DrawLine(hand ? solid : dashed, new Point(x, p.Area.Top), new Point(x, p.Area.Bottom));
        }
        foreach (var a in PrintArea) Frame(dc, RectIn(a, p.Rows, p.Columns), ink.Dim, w);
    }
}
