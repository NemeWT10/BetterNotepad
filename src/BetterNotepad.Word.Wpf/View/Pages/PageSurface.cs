using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>
/// The desk with the pages: scrolls by pixels, zooms, and holds drawings only for the pages in sight and their neighbors. It knows
/// nothing of editing — the view paints selection and marks through <see cref="PaintOver"/> and <see cref="PaintTop"/>.
/// </summary>
internal sealed class PageSurface : FrameworkElement
{
    private readonly VisualCollection _children;
    private readonly ContainerVisual _pages = new();
    private readonly DrawingVisual _top = new();
    private readonly Dictionary<int, PageVisual> _shown = [];
    private readonly Stack<PageVisual> _spare = new();
    private IReadOnlyList<PageLayout> _layout = [];
    private PaperLook? _paper;
    private double _x, _y;

    public PageSurface()
    {
        _children = new VisualCollection(this) { _pages, _top, Caret };
        ClipToBounds = true;
        Focusable = true;
        FocusVisualStyle = null;
        UseLayoutRounding = true;
        SetResourceReference(BackgroundProperty, "Brush.Bg");
    }

    public static readonly DependencyProperty BackgroundProperty = DependencyProperty.Register(nameof(Background), typeof(Brush), typeof(PageSurface), new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));

    public Brush? Background
    {
        get => (Brush?)GetValue(BackgroundProperty);
        set => SetValue(BackgroundProperty, value);
    }

    public PageStack Stack { get; } = new();
    public CaretVisual Caret { get; } = new();

    /// <summary>Selection, squiggles and marks of a page, in its points.</summary>
    public Action<DrawingContext, PageLayout>? PaintOver { get; set; }

    /// <summary>Frames, handles and guide lines over all pages, in screen units of the surface.</summary>
    public Action<DrawingContext>? PaintTop { get; set; }

    /// <summary>Scrolled, zoomed or laid out anew: what floats over the pages has to follow.</summary>
    public event Action? Moved;

    /// <summary>The surface got another size.</summary>
    public event Action? Resized;

    public PaperLook Paper
    {
        get => _paper ??= PaperLook.Of(Skin.Of(this), false, null);
        set
        {
            _paper = value;
            Arrange();
        }
    }

    public double Zoom { get; private set; } = 1;

    /// <summary>Free room to the right of the pages (comments).</summary>
    public double Side { get; private set; }

    public bool SideBySide { get; private set; }

    public double OffsetX => _x;
    public double OffsetY => _y;
    public double MaxX => Math.Max(0, Stack.Width - ActualWidth);
    public double MaxY => Math.Max(0, Stack.Height - ActualHeight);

    /// <summary>Screen units per point.</summary>
    public double Scale => Stack.Scale;

    public IReadOnlyList<PageLayout> Layout => _layout;

    protected override int VisualChildrenCount => _children.Count;
    protected override Visual GetVisualChild(int index) => _children[index];

    protected override void OnRender(DrawingContext dc) => dc.DrawRectangle(Background, null, new Rect(RenderSize));

    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);

    protected override Size MeasureOverride(Size available) => new(double.IsInfinity(available.Width) ? 0 : available.Width, double.IsInfinity(available.Height) ? 0 : available.Height);

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Resized?.Invoke();
    }

    // ───────────── what is shown ─────────────

    /// <summary>Other pages, another zoom or arrangement; the place on the desk stays unless <paramref name="to"/> says otherwise.</summary>
    public void Set(IReadOnlyList<PageLayout> pages, double zoom, double side, bool sideBySide, Point? to = null)
    {
        _layout = pages;
        Zoom = zoom;
        Side = side;
        SideBySide = sideBySide;
        Stack.Build(pages, zoom, ActualWidth, side, sideBySide, VisualTreeHelper.GetDpi(this).PixelsPerDip);
        MoveTo(to?.X ?? _x, to?.Y ?? _y, force: true);
    }

    public void MoveTo(double x, double y, bool force = false)
    {
        x = Math.Clamp(x, 0, MaxX);
        y = Math.Clamp(y, 0, MaxY);
        // whole device pixels: the text keeps its shape while it moves
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        x = Math.Round(x * dpi) / dpi;
        y = Math.Round(y * dpi) / dpi;
        if (!force && x == _x && y == _y) return;
        _x = x;
        _y = y;
        Arrange();
    }

    /// <summary>First and last page in sight; (0, -1) = none.</summary>
    public (int First, int Last) Visible => Stack.Between(_y, _y + ActualHeight);

    private void Arrange()
    {
        var (first, last) = Visible;
        foreach (var i in _shown.Keys.ToList())
            if (i < first || i > last || i >= _layout.Count) Hide(i);
        for (var i = first; i <= last && i < _layout.Count; i++)
        {
            if (!_shown.TryGetValue(i, out var v))
            {
                v = _spare.TryPop(out var spare) ? spare : NewVisual();
                _shown[i] = v;
                _pages.Children.Add(v);
            }
            var before = v.Page;
            var fresh = v.Show(_layout[i], RectOf(i), Scale, Paper);
            if (fresh || !ReferenceEquals(before, _layout[i])) DrawOver(v);
        }
        RedrawTop();
        Moved?.Invoke();
    }

    private PageVisual NewVisual()
    {
        var v = new PageVisual();
        v.Loaded += page =>
        {
            foreach (var (i, shown) in _shown)
                if (shown == page && i < _layout.Count) page.Show(_layout[i], RectOf(i), Scale, Paper);
        };
        return v;
    }

    private void Hide(int page)
    {
        var v = _shown[page];
        _shown.Remove(page);
        _pages.Children.Remove(v);
        v.Clear();
        if (_spare.Count < 3) _spare.Push(v);
    }

    private void DrawOver(PageVisual v)
    {
        if (PaintOver is { } paint) v.DrawOver(paint);
    }

    /// <summary>Selection or marks changed; the pages themselves stay.</summary>
    public void RedrawOver()
    {
        foreach (var v in _shown.Values) DrawOver(v);
    }

    public void RedrawTop()
    {
        using var dc = _top.RenderOpen();
        PaintTop?.Invoke(dc);
    }

    /// <summary>Drops all drawings (hidden tab); the next <see cref="Set"/> brings them back.</summary>
    public void Release()
    {
        foreach (var i in _shown.Keys.ToList()) Hide(i);
        _spare.Clear();
        _layout = [];
        Caret.Stop();
        using (_top.RenderOpen())
        {
        }
    }

    /// <summary>Pictures in sight are still being decoded.</summary>
    internal bool IsLoading => _shown.Values.Any(static v => v.IsLoading);

    /// <summary>Pages that hold drawings now (tests).</summary>
    internal int ShownPages => _shown.Count;

    // ───────────── coordinates ─────────────

    /// <summary>A page on the surface, in screen units.</summary>
    public Rect RectOf(int page)
    {
        var r = Stack[page];
        r.Offset(-_x, -_y);
        return r;
    }

    public Rect ToSurface(int page, Rect points)
    {
        var p = RectOf(page);
        var k = Scale;
        return new Rect(p.X + points.X * k, p.Y + points.Y * k, points.Width * k, points.Height * k);
    }

    public Point ToSurface(int page, Point points)
    {
        var p = RectOf(page);
        return new Point(p.X + points.X * Scale, p.Y + points.Y * Scale);
    }

    /// <summary>The place on the closest page (or on a certain one), in points; it may lie outside of the paper.</summary>
    public (int Page, Point Point) ToPage(Point surface, int page = -1)
    {
        if (page < 0 || page >= Stack.Count) page = Stack.Closest(new Point(surface.X + _x, surface.Y + _y));
        if (page < 0) return (-1, default);
        var p = RectOf(page);
        return (page, new Point((surface.X - p.X) / Scale, (surface.Y - p.Y) / Scale));
    }
}
