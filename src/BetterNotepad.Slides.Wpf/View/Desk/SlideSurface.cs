using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Slides.Wpf.View.Desk;

/// <summary>
/// The desk with the slide. Every shape has a visual of its own, so that dragging one only moves that visual, and a new version of the
/// slide draws only what changed. It knows nothing of editing: selection and handles are painted by the view through
/// <see cref="PaintOver"/> and <see cref="PaintTop"/>.
/// </summary>
internal sealed class SlideSurface : FrameworkElement
{
    private const int ShadowRings = 9;

    /// <summary>A shape as it was recorded, and how it is moved while it is dragged.</summary>
    private sealed class ShapeVisual : DrawingVisual
    {
        public IShapePiece? Piece { get; private set; }
        public bool WithoutText { get; private set; }

        public void Record(IShapePiece piece, bool withoutText)
        {
            Piece = piece;
            WithoutText = withoutText;
            using var dc = RenderOpen();
            dc.PushTransform(new MatrixTransform(piece.ToPage));
            if (withoutText) piece.DrawWithoutText(dc);
            else piece.Draw(dc);
        }
    }

    private readonly VisualCollection _children;
    private readonly ContainerVisual _slide = new(), _shapes = new();
    private readonly DrawingVisual _paper = new(), _backdrop = new(), _over = new(), _top = new();
    private readonly MatrixTransform _toView = new();
    private readonly Dictionary<int, ShapeVisual> _byId = [];
    private IPiece? _shownBackdrop;
    private Size _paperSize;
    private Skin? _paperSkin;

    public SlideSurface()
    {
        _slide.Transform = _toView;
        _slide.Children.Add(_backdrop);
        _slide.Children.Add(_shapes);
        _slide.Children.Add(_over);
        _children = new VisualCollection(this) { _paper, _slide, _top, Caret };
        ClipToBounds = true;
        Focusable = true;
        FocusVisualStyle = null;
        UseLayoutRounding = true;
        SetResourceReference(BackgroundProperty, "Brush.BgAlt");
    }

    public static readonly DependencyProperty BackgroundProperty = DependencyProperty.Register(nameof(Background), typeof(Brush), typeof(SlideSurface), new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));

    public Brush? Background
    {
        get => (Brush?)GetValue(BackgroundProperty);
        set => SetValue(BackgroundProperty, value);
    }

    public CaretLine Caret { get; } = new();

    public CanvasGeometry Geometry { get; private set; } = new();

    public ISlideScene? Scene { get; private set; }

    /// <summary>The shape whose text is drawn by the view itself (one that is just begun); 0 = none.</summary>
    public int TextlessShape { get; private set; }

    /// <summary>Selected text, squiggles, marks: in points of the slide.</summary>
    public Action<DrawingContext>? PaintOver { get; set; }

    /// <summary>Frames, handles, guides: in units of the surface.</summary>
    public Action<DrawingContext>? PaintTop { get; set; }

    public event Action? Resized;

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

    // ───────────── place ─────────────

    public void Place(CanvasGeometry g)
    {
        Geometry = g;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        // whole device pixels: the edge of the slide stays sharp
        var o = new Point(Math.Round(g.Origin.X * dpi) / dpi, Math.Round(g.Origin.Y * dpi) / dpi);
        _toView.Matrix = new Matrix(g.Scale, 0, 0, g.Scale, o.X, o.Y);
        var size = new Size(g.Page.Width * g.Scale, g.Page.Height * g.Scale);
        var skin = Skin.Of(this);
        if (size != _paperSize || !ReferenceEquals(skin, _paperSkin)) DrawPaper(size, skin);
        _paper.Offset = new Vector(o.X, o.Y);
        RedrawTop();
    }

    private void DrawPaper(Size size, Skin skin)
    {
        (_paperSize, _paperSkin) = (size, skin);
        using var dc = _paper.RenderOpen();
        if (size.Width <= 0) return;
        // a soft shadow from thin rings: no effect that would keep a bitmap of the slide
        for (var i = ShadowRings; i > 0; i--)
        {
            var t = 1 - (i - 0.5) / ShadowRings;
            var b = new SolidColorBrush(skin.IsDark ? Colors.Black : skin.Shadow) { Opacity = (skin.IsDark ? 0.34 : 0.10) * t * t * 0.28 };
            b.Freeze();
            dc.DrawRoundedRectangle(b, null, new Rect(-i * 1.1, 2.5 - i * 0.7, size.Width + i * 2.2, size.Height + i * 1.7), 2 + i, 2 + i);
        }
        dc.DrawRectangle(Skin.Solid(Color.FromArgb(skin.IsDark ? (byte)0x40 : (byte)0x24, 0, 0, 0)), null, new Rect(-1, -1, size.Width + 2, size.Height + 2));
        dc.DrawRectangle(Brushes.White, null, new Rect(size));
    }

    // ───────────── content ─────────────

    /// <summary>Shows a version of a slide; shapes that are the same pieces as before keep what was recorded.</summary>
    public void Show(ISlideScene scene, int textless = 0, bool again = false)
    {
        Scene = scene;
        TextlessShape = textless;
        if (again || !ReferenceEquals(_shownBackdrop, scene.Backdrop))
        {
            _shownBackdrop = scene.Backdrop;
            using var dc = _backdrop.RenderOpen();
            dc.PushClip(Clip(new Rect(0, 0, scene.Width, scene.Height)));
            scene.Backdrop.Draw(dc);
        }
        var order = new List<ShapeVisual>(scene.Shapes.Count);
        foreach (var piece in scene.Shapes)
        {
            var id = piece.Shape.Id;
            if (!_byId.TryGetValue(id, out var v)) _byId[id] = v = new ShapeVisual();
            var bare = id == textless;
            if (again || v.WithoutText != bare || !ReferenceEquals(v.Piece, piece)) v.Record(piece, bare);
            if (v.Transform is not null) v.Transform = null;
            order.Add(v);
        }
        foreach (var gone in _byId.Keys.Except(scene.Shapes.Select(static p => p.Shape.Id)).ToList()) _byId.Remove(gone);
        var same = _shapes.Children.Count == order.Count;
        for (var i = 0; same && i < order.Count; i++) same = ReferenceEquals(_shapes.Children[i], order[i]);
        if (!same)
        {
            _shapes.Children.Clear();
            foreach (var v in order) _shapes.Children.Add(v);
        }
        RedrawOver();
        RedrawTop();

        static RectangleGeometry Clip(Rect r)
        {
            var g = new RectangleGeometry(r);
            g.Freeze();
            return g;
        }
    }

    /// <summary>A small picture of the slide, stretched, until its scene is ready; null = an empty sheet.</summary>
    public void ShowPicture(ImageSource? picture)
    {
        Scene = null;
        TextlessShape = 0;
        _shownBackdrop = null;
        _byId.Clear();
        _shapes.Children.Clear();
        using (var dc = _backdrop.RenderOpen())
            if (picture is not null) dc.DrawImage(picture, new Rect(new Point(0, 0), Geometry.Page));
        RedrawOver();
        RedrawTop();
    }

    /// <summary>Moves what is recorded of a shape, in points of the slide, without drawing it anew: for dragging. False = it has no visual of its own (it is in a group).</summary>
    public bool Carry(int shape, Matrix by)
    {
        if (!_byId.TryGetValue(shape, out var v)) return false;
        if (v.Transform is MatrixTransform { IsFrozen: false } t) t.Matrix = by;
        else v.Transform = new MatrixTransform(by);
        return true;
    }

    /// <summary>Everything back to its place.</summary>
    public void PutDown()
    {
        foreach (var v in _byId.Values)
            if (v.Transform is not null) v.Transform = null;
    }

    public void RedrawOver()
    {
        using var dc = _over.RenderOpen();
        if (Scene is not null) PaintOver?.Invoke(dc);
    }

    public void RedrawTop()
    {
        using var dc = _top.RenderOpen();
        PaintTop?.Invoke(dc);
    }

    /// <summary>Drops all drawings (hidden tab, no slide).</summary>
    public void Release()
    {
        Scene = null;
        _shownBackdrop = null;
        _byId.Clear();
        _shapes.Children.Clear();
        Caret.Stop();
        foreach (var v in new[] { _backdrop, _over, _top })
            using (v.RenderOpen())
            {
            }
    }

    /// <summary>Visuals of shapes that hold drawings now (tests).</summary>
    internal int ShownShapes => _shapes.Children.Count;
}
