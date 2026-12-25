using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>
/// The drawn sheet: headings and up to four panes. Cells are recorded in small tiles (a few rows by some columns) that are only
/// moved while scrolling; a tile is drawn when it comes into view and kept a little longer than it is seen. Selection, marks and
/// drawings lie in layers above, so moving the selection never draws a cell. Everything inside is measured in device pixels.
/// </summary>
internal sealed partial class SheetSurface : FrameworkElement
{
    public const int TileRows = 8, TileColumns = 16;

    public static readonly DependencyProperty ThemeProbeProperty = DependencyProperty.Register("ThemeProbe", typeof(object), typeof(SheetSurface),
        new PropertyMetadata(null, (d, _) => ((SheetSurface)d).OnThemeChanged()));

    /// <summary>Recorded cells; its place is counted from the start of the sheet.</summary>
    private sealed class Tile : DrawingVisual
    {
        public Tile() => VisualClearTypeHint = ClearTypeHint.Enabled;

        public int FirstRow, LastRow, FirstColumn, LastColumn;
        public long Top, Left;
        /// <summary>Number of the last update it was in view.</summary>
        public int Seen;
    }

    /// <summary>One pane: its tiles, the drawings over them, the selection on top.</summary>
    private sealed class Pane : ContainerVisual
    {
        public readonly Track Rows, Columns;
        public readonly DrawingVisual Paper = new();
        public readonly ContainerVisual Cells = new();
        public readonly ContainerVisual Objects = new();
        public readonly DrawingVisual Over = new();
        /// <summary>The caret in a shape's text: it blinks without anything being drawn again.</summary>
        public readonly DrawingVisual Caret = new();
        public readonly Dictionary<(int Row, int Column), Tile> Tiles = [];
        public Rect Area;
        public SheetInk? PaperInk;

        public Pane(Track rows, Track columns)
        {
            (Rows, Columns) = (rows, columns);
            Children.Add(Paper);
            Children.Add(Cells);
            Children.Add(Objects);
            Children.Add(Over);
            Children.Add(Caret);
        }
    }

    private readonly ContainerVisual _root = new();
    private readonly ContainerVisual _panesHost = new();
    private readonly DrawingVisual _headings = new();
    private readonly List<Pane> _panes = [];
    private ViewInk? _ink;
    private SheetInk _paper = SheetInk.Light;
    private SheetContent? _content;
    private bool _darkSheet;
    private int _updates;
    private bool _overDirty = true, _headDirty = true;
    private double _ppd = 1;

    public SheetSurface()
    {
        AddVisualChild(_root);
        _root.Children.Add(_panesHost);
        _root.Children.Add(_headings);
        ClipToBounds = true;
        Focusable = false;
        SetResourceReference(ThemeProbeProperty, "Brush.Text");
    }

    protected override int VisualChildrenCount => 1;

    protected override Visual GetVisualChild(int index) => _root;

    /// <summary>The sheet shown; null = nothing.</summary>
    public SheetContent? Content
    {
        get => _content;
        set
        {
            if (ReferenceEquals(_content, value)) return;
            _content = value;
            if (value is not null)
            {
                if (value.Rows.Scale != Scale) value.ReadSizes(Scale);
                value.ReadOutlines();
                var (w, h) = (Layout.Width, Layout.Height);
                Layout = new PaneLayout(value.Rows, value.Columns);
                Layout.SetPanes(value.Panes);
                Layout.Arrange(w, h);
                MeasureHeadings();
            }
            RebuildPanes();
        }
    }

    public PaneLayout Layout { get; private set; } = new(new AxisMap(CellRef.MaxRows, 20, [], 1), new AxisMap(CellRef.MaxColumns, 64, [], 1));

    public SelectionModel? Selection { get; set; }

    /// <summary>Device pixels per DIP.</summary>
    public double PixelsPerDip => _ppd;

    /// <summary>1 = 100 %.</summary>
    public double Zoom { get; private set; } = 1;

    /// <summary>Device pixels per Excel pixel.</summary>
    public double Scale => Zoom * _ppd;

    public bool Mirrored => _content?.RightToLeft == true;

    /// <summary>A dark sheet instead of white paper (only seen in dark themes).</summary>
    public bool DarkSheet
    {
        get => _darkSheet;
        set
        {
            if (_darkSheet == value) return;
            _darkSheet = value;
            OnThemeChanged();
        }
    }

    internal ViewInk Theme => _ink ??= ViewInk.Load(this, !_paper.IsDark);

    internal SheetInk Paper => _paper;

    /// <summary>Tiles drawn since the surface exists (tests look whether scrolling draws too much).</summary>
    internal int TilesDrawn { get; private set; }

    /// <summary>Cells with something in them among the tiles in view (0 while the sheet is still coming).</summary>
    internal int CellsShown { get; private set; }

    internal int TilesKept => _panes.Sum(p => p.Tiles.Count);

    /// <summary>What is in view changed (scrolled, zoomed, resized).</summary>
    public event Action? ViewChanged;

    private void OnThemeChanged()
    {
        _ink = null;
        var t = Theme;
        var paper = _darkSheet && t.PaperDark.Luma < 0.5
            ? new SheetInk(true, t.PaperDark, t.PaperText, Rgba.From(0xFF, Mix(t.PaperDark.R, t.PaperText.R), Mix(t.PaperDark.G, t.PaperText.G), Mix(t.PaperDark.B, t.PaperText.B)))
            : SheetInk.Light;
        if (paper.IsDark || _paper.IsDark)
        {
            _paper = paper;
            _ink = null;
            InvalidateCells();
        }
        InvalidateOver();
        InvalidateHeadings();

        static byte Mix(byte a, byte b) => (byte)(a + (b - a) * 0.13);
    }

    // ───────────── what has to be drawn again ─────────────

    /// <summary>Everything about the cells changed (another format of the workbook, theme, zoom).</summary>
    public void InvalidateCells()
    {
        foreach (var p in _panes)
        {
            p.Tiles.Clear();
            p.Cells.Children.Clear();
        }
        CellsShown = 0;
        InvalidateArrange();
    }

    /// <summary>Cells changed: the tiles of their rows are drawn again (texts flow over neighbours, so whole rows).</summary>
    public void InvalidateRows(int first, int last)
    {
        foreach (var p in _panes)
            foreach (var (key, t) in p.Tiles.ToArray())
                if (t.FirstRow <= last + 1 && t.LastRow >= first - 1)
                {
                    p.Tiles.Remove(key);
                    p.Cells.Children.Remove(t);
                }
        InvalidateArrange();
    }

    /// <summary>The selection or something else in the layer over the cells changed.</summary>
    public void InvalidateOver()
    {
        _overDirty = true;
        InvalidateArrange();
    }

    public void InvalidateHeadings()
    {
        _headDirty = true;
        InvalidateArrange();
    }

    /// <summary>Row heights, column widths, hidden rows or the zoom changed.</summary>
    public void SizesChanged()
    {
        if (_content is null) return;
        _content.ReadSizes(Scale);
        _content.ReadOutlines();
        Layout.SetAxes(_content.Rows, _content.Columns);
        MeasureHeadings();
        Layout.Arrange(Layout.Width, Layout.Height);
        InvalidateCells();
        InvalidateObjects();
        InvalidateOver();
        InvalidateHeadings();
    }

    /// <summary>More rows of a sheet being read are there: what was drawn above <paramref name="before"/> stays.</summary>
    public void MoreRows(int before)
    {
        if (_content is null) return;
        _content.ReadSizes(Scale);
        Layout.SetAxes(_content.Rows, _content.Columns);
        MeasureHeadings();
        Layout.Arrange(Layout.Width, Layout.Height);
        InvalidateRows(before, CellRef.MaxRows);
        InvalidateOver();
        InvalidateHeadings();
    }

    /// <summary>While a heading's edge is dragged: draws the sheet as if the row or column had this size (Excel pixels). -1 = back to normal.</summary>
    public void PreviewSize(bool column, int index, double size)
    {
        if (_content is null) return;
        PreviewedSize = size;
        _content.Preview = index < 0 ? null : (column, index, size);
        SizesChanged();
    }

    public double PreviewedSize { get; private set; }

    /// <summary>Frozen or split differently.</summary>
    public void PanesChanged()
    {
        if (_content is null) return;
        Layout.SetPanes(_content.Panes);
        RebuildPanes();
    }

    private void RebuildPanes()
    {
        _panes.Clear();
        _panesHost.Children.Clear();
        if (_content is not null)
            foreach (var r in Layout.RowTracks)
                foreach (var c in Layout.ColumnTracks)
                {
                    var p = new Pane(r, c);
                    _panes.Add(p);
                    _panesHost.Children.Add(p);
                }
        InvalidateObjects();
        InvalidateOver();
        InvalidateHeadings();
    }

    /// <summary>Lets go of everything drawn (the tab is hidden); it comes back with the next layout.</summary>
    public void Release()
    {
        foreach (var p in _panes)
        {
            p.Tiles.Clear();
            p.Cells.Children.Clear();
            using (p.Over.RenderOpen()) { }
        }
        using (_headings.RenderOpen()) { }
        ReleaseObjects();
        _overDirty = _headDirty = true;
    }

    // ───────────── zoom and scroll ─────────────

    /// <summary>The zoom of the sheet that is shown next.</summary>
    public void SetZoomQuietly(double zoom)
    {
        _content = null;
        Zoom = Math.Clamp(zoom, 0.1, 4);
    }

    /// <summary>Zooms so that the point (DIPs) keeps showing the same cell.</summary>
    public void SetZoom(double zoom, Point? around = null)
    {
        zoom = Math.Clamp(zoom, 0.1, 4);
        if (zoom == Zoom || _content is null)
        {
            Zoom = zoom;
            return;
        }
        Track r = Layout.MainRows, c = Layout.MainColumns;
        double x = 0, y = 0;
        int row = r.FirstVisible, column = c.FirstVisible;
        if (around is { } p && ToPixels(p) is var d && d.X >= c.Start && d.Y >= r.Start)
        {
            (x, y) = (d.X - c.Start, d.Y - r.Start);
            (row, column) = (r.IndexAt(d.Y), c.IndexAt(d.X));
        }
        var fx = c.Axis.Size(column) is > 0 and var cw ? (c.Scroll + x - c.Axis.Offset(column)) / cw : 0;
        var fy = r.Axis.Size(row) is > 0 and var rh ? (r.Scroll + y - r.Axis.Offset(row)) / rh : 0;
        Zoom = zoom;
        SizesChanged();
        c.ScrollTo((long)Math.Round(c.Axis.Offset(column) + fx * c.Axis.Size(column) - x));
        r.ScrollTo((long)Math.Round(r.Axis.Offset(row) + fy * r.Axis.Size(row) - y));
        ScrollMoved();
    }

    /// <summary>The scroll position of a strip was changed: moves the tiles with the next frame.</summary>
    public void ScrollMoved()
    {
        InvalidateOver();
        InvalidateHeadings();
        ViewChanged?.Invoke();
    }

    /// <summary>A point of this element (DIPs) in the surface's own pixels, mirrored back for right-to-left sheets.</summary>
    public Point ToPixels(Point p)
    {
        var x = p.X * _ppd;
        return new Point(Mirrored ? Layout.Width - x : x, p.Y * _ppd);
    }

    /// <summary>A rectangle in pixels as DIPs of this element.</summary>
    public Rect ToDips(Rect r)
    {
        var x = Mirrored ? Layout.Width - r.Right : r.X;
        return new Rect(x / _ppd, r.Y / _ppd, r.Width / _ppd, r.Height / _ppd);
    }

    /// <summary>Where a block of cells is on the screen, in pixels, in the pane that shows its top left cell.</summary>
    public Rect CellRect(CellRange r)
    {
        var (x, y, w, h) = Layout.Place(r, Layout.RowTrackOf(r.Top), Layout.ColumnTrackOf(r.Left));
        return new Rect(x, y, Math.Max(0, w), Math.Max(0, h));
    }

    // ───────────── layout and drawing ─────────────

    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    {
        base.OnDpiChanged(oldDpi, newDpi);
        InvalidateArrange();
    }

    protected override Size MeasureOverride(Size available) => new(double.IsInfinity(available.Width) ? 800 : available.Width, double.IsInfinity(available.Height) ? 600 : available.Height);

    protected override Size ArrangeOverride(Size final)
    {
        var ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        int w = (int)Math.Round(final.Width * ppd), h = (int)Math.Round(final.Height * ppd);
        if (ppd != _ppd)
        {
            _ppd = ppd;
            _root.Transform = Frozen(new ScaleTransform(1 / ppd, 1 / ppd));
        }
        if (_content is not null && _content.Rows.Scale != Scale) SizesChanged();
        if (w != Layout.Width || h != Layout.Height)
        {
            Layout.Arrange(w, h);
            _overDirty = _headDirty = true;
            ViewChanged?.Invoke();
        }
        Draw();
        return final;
    }

    protected override void OnRender(DrawingContext dc) => dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize)); // takes the mouse everywhere

    private static T Frozen<T>(T f) where T : Freezable
    {
        f.Freeze();
        return f;
    }

    private void Draw()
    {
        if (_content is null || Layout.Width <= 0 || Layout.Height <= 0) return;
        _updates++;
        MeasureHeadings();
        foreach (var p in _panes) DrawTiles(p);
        DrawObjects();
        if (_overDirty) foreach (var p in _panes) DrawOver(p);
        if (_headDirty) DrawHeadings();
        _overDirty = _headDirty = false;
    }

    private double MirrorX(double left, double width) => Mirrored ? Layout.Width - left - width : left;

    private void DrawTiles(Pane p)
    {
        Track r = p.Rows, c = p.Columns;
        var area = new Rect(MirrorX(c.Start, c.Length), r.Start, c.Length, r.Length);
        if (area != p.Area || p.PaperInk != _paper)
        {
            p.Area = area;
            p.PaperInk = _paper;
            p.Clip = Frozen(new RectangleGeometry(area));
            using var dc = p.Paper.RenderOpen();
            dc.DrawRectangle(_paper.PaperBrush, null, area);
        }
        if (r.Length <= 0 || c.Length <= 0) return;
        int lastRow = r.LastVisible, lastColumn = c.LastVisible;
        BandPainter? painter = null;
        for (var row = r.FirstVisible; row >= 0 && row <= lastRow;)
        {
            int tr = row / TileRows, rowEnd = Math.Min(r.To, tr * TileRows + TileRows - 1);
            for (var column = c.FirstVisible; column >= 0 && column <= lastColumn;)
            {
                int tc = column / TileColumns, columnEnd = Math.Min(c.To, tc * TileColumns + TileColumns - 1);
                if (!p.Tiles.TryGetValue((tr, tc), out var tile))
                {
                    tile = new Tile { FirstRow = Math.Max(r.From, tr * TileRows), LastRow = rowEnd, FirstColumn = Math.Max(c.From, tc * TileColumns), LastColumn = columnEnd };
                    tile.Top = r.Axis.Offset(tile.FirstRow);
                    tile.Left = c.Axis.Offset(tile.FirstColumn);
                    painter ??= new BandPainter(_content!, r.Axis, c.Axis, _paper) { GridLines = _content!.GridLines, GridColor = _content.GridColor, Mirrored = Mirrored };
                    Record(tile, painter);
                    p.Tiles.Add((tr, tc), tile);
                    p.Cells.Children.Add(tile);
                }
                tile.Seen = _updates;
                Put(tile, r, c);
                column = c.Axis.Next(columnEnd);
            }
            row = r.Axis.Next(rowEnd);
        }
        // what left the view stays for a moment (the wheel often turns back); far away tiles go
        var shown = 0;
        foreach (var t in p.Tiles.Values)
            if (t.Seen == _updates) shown++;
        if (p.Tiles.Count == shown) return;
        var spare = shown + 12;
        foreach (var (key, t) in p.Tiles.OrderBy(t => t.Value.Seen).ToArray())
        {
            if (t.Seen == _updates) break;
            if (p.Tiles.Count > spare || _updates - t.Seen > 60)
            {
                p.Tiles.Remove(key);
                p.Cells.Children.Remove(t);
            }
            else Put(t, r, c);
        }
    }

    private void Put(Tile t, Track r, Track c) => t.Offset = new Vector(MirrorX(c.ToScreen(t.Left), c.Axis.Span(t.FirstColumn, t.LastColumn)), r.ToScreen(t.Top));

    private void Record(Tile t, BandPainter painter)
    {
        TilesDrawn++;
        double w = Layout.Columns.Span(t.FirstColumn, t.LastColumn), h = Layout.Rows.Span(t.FirstRow, t.LastRow);
        t.Clip = Frozen(new RectangleGeometry(new Rect(0, 0, w, h)));
        using var dc = t.RenderOpen();
        if (Mirrored) dc.PushTransform(Frozen(new MatrixTransform(-1, 0, 0, 1, w, 0)));
        painter.Paint(dc, t.FirstRow, t.LastRow, t.FirstColumn, t.LastColumn);
        CellsShown += painter.CellsDrawn;
        if (Mirrored) dc.Pop();
    }
}
