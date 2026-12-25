using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Stage;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>
/// The slide of a running show on black: one fills the audience's screen, a smaller one stands in the presenter view. Both have visuals
/// of their own for the same slide, so each stays sharp in its size and one can be covered while the other is not. It knows no mouse and
/// no keys.
/// </summary>
internal sealed class Board : FrameworkElement
{
    private readonly VisualCollection _children;
    private readonly ContainerVisual _slide = new(), _ink = new();
    private readonly DrawingVisual _curtain = new(), _laser = new(), _film = new();
    private readonly MatrixTransform _toView = new();
    private readonly Dictionary<InkStroke, DrawingVisual> _strokes = [];
    private ShowSession? _session;
    private SlideStage? _stage, _ahead;
    private TransitionStage? _transition;
    private SlideChange? _change;
    private bool _over;

    public Board()
    {
        _slide.Transform = _toView;
        _children = new VisualCollection(this) { _slide, _laser, _curtain };
        ClipToBounds = true;
        FocusVisualStyle = null;
        // letters move and grow: they are not pulled onto pixels, and look the same standing still
        TextOptions.SetTextRenderingMode(this, TextRenderingMode.Grayscale);
        TextOptions.SetTextHintingMode(this, TextHintingMode.Animated);
        RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.Linear);
    }

    /// <summary>The curtains cover the slide here; in the presenter view the speaker goes on seeing it.</summary>
    public bool HasCurtain { get; init; } = true;

    /// <summary>Corners of the slide in the presenter view.</summary>
    public double Rounding { get; init; }

    /// <summary>Says something at the end of the show and under a number that is typed; null = nothing.</summary>
    public string? EndText { get; init; }

    protected override int VisualChildrenCount => _children.Count;
    protected override Visual GetVisualChild(int index) => _children[index];
    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);
    protected override void OnRender(DrawingContext dc) => dc.DrawRectangle(Rounding > 0 ? Brushes.Transparent : Brushes.Black, null, new Rect(RenderSize));
    protected override Size MeasureOverride(Size available) => new(double.IsInfinity(available.Width) ? 0 : available.Width, double.IsInfinity(available.Height) ? 0 : available.Height);

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Place();
    }

    protected override void OnDpiChanged(DpiScale from, DpiScale to)
    {
        base.OnDpiChanged(from, to);
        Place();
    }

    // ───────────── place ─────────────

    /// <summary>The slide without zoom, in units of this element.</summary>
    public Rect SlideBox { get; private set; }

    private Size SlideSize => _stage?.Slide.Size ?? new Size(960, 540);

    /// <summary>Fits the slide in, on whole pixels, and applies the zoom.</summary>
    public void Place()
    {
        var size = SlideSize;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        double k = Math.Min(ActualWidth / size.Width, ActualHeight / size.Height);
        if (k <= 0 || !double.IsFinite(k)) return;
        double w = Math.Max(1, Math.Round(size.Width * k * dpi)) / dpi, h = Math.Max(1, Math.Round(size.Height * k * dpi)) / dpi;
        SlideBox = new Rect(Math.Round((ActualWidth - w) / 2 * dpi) / dpi, Math.Round((ActualHeight - h) / 2 * dpi) / dpi, w, h);
        var (zoom, middle) = _session?.Zoom ?? (1, new Point(0.5, 0.5));
        double sx = w / size.Width * zoom, sy = h / size.Height * zoom;
        var at = new Point(SlideBox.X + w / 2 - middle.X * w * zoom, SlideBox.Y + h / 2 - middle.Y * h * zoom);
        if (zoom > 1) at = new Point(Math.Round(at.X * dpi) / dpi, Math.Round(at.Y * dpi) / dpi);
        _toView.Matrix = new Matrix(sx, 0, 0, sy, at.X, at.Y);
        if (_transition is { } t) t.Pixel = Pixel;
        // zoomed in, the slide may use the black edges too on the big screen
        _slide.Clip = Rounding > 0 ? InSlide(new RectangleGeometry(SlideBox, Rounding, Rounding)) : null;
        PaintCurtain();
        PaintLaser();
    }

    /// <summary>Points of the slide per device pixel.</summary>
    private double Pixel => _toView.Matrix.M11 is > 0 and var k ? 1 / (k * VisualTreeHelper.GetDpi(this).PixelsPerDip) : 0;

    private Geometry InSlide(Geometry inView)
    {
        var back = _toView.Matrix;
        if (!back.HasInverse) return inView;
        back.Invert();
        inView.Transform = new MatrixTransform(back);
        return inView.Frozen();
    }

    public Point ToSlide(Point p)
    {
        var m = _toView.Matrix;
        if (!m.HasInverse) return default;
        m.Invert();
        return m.Transform(p);
    }

    public Point ToView(Point p) => _toView.Matrix.Transform(p);

    // ───────────── the show ─────────────

    public void Follow(ShowSession? session)
    {
        if (_session is { } old) old.Ink.Changed -= OnInk;
        _session = session;
        Clear();
        if (session is null) return;
        session.Ink.Changed += OnInk;
    }

    private void Clear()
    {
        _transition?.Release();
        _transition = null;
        _change = null;
        _stage = _ahead = null;
        _slide.Children.Clear();
        _ink.Children.Clear();
        _strokes.Clear();
        foreach (var v in new[] { _curtain, _laser, _film })
            using (v.RenderOpen())
            {
            }
    }

    /// <summary>The next slide lies ready under the present one: it is painted there before it is needed.</summary>
    public void SetAhead(ShowSession.Ahead? next)
    {
        if (_ahead is { } old && !ReferenceEquals(old, _stage)) _slide.Children.Remove(old.Root);
        _ahead = null;
        if (next is null || _session is null) return;
        _ahead = SlideStage.WithMedia(next.Slide, next.Run);
        _ahead.Show(0);
        _ahead.Root.Opacity = 1;
        if (_stage is not null && _transition is null) _slide.Children.Insert(0, _ahead.Root);
    }

    /// <summary>Shows the present moment.</summary>
    public void Show(double now)
    {
        if (_session is not { } s) return;
        var run = s.Run;
        if (_stage is null || !ReferenceEquals(_stage.Run, run.Run)) Enter(s, now);
        else if (_transition is not null && !ReferenceEquals(run.Change, _change)) Settle();
        if (_over != run.IsOver)
        {
            _over = run.IsOver;
            _slide.Opacity = _over ? 0 : 1;
            PaintCurtain();
        }
        if (_over) return;
        if (_transition is { } t && _change is { } c) t.Show(c.ShareAt(now));
        else _stage!.Show(now);
    }

    private void Enter(ShowSession s, double now)
    {
        var before = _stage;
        _transition?.Release();
        _transition = null;
        if (_ahead is { } a && ReferenceEquals(a.Run, s.Run.Run))
        {
            _slide.Children.Remove(a.Root);
            _stage = a;
        }
        else _stage = SlideStage.WithMedia(s.Prepared(s.Run.Slide), s.Run.Run);
        if (_ahead is { } unused && !ReferenceEquals(unused, _stage)) _slide.Children.Remove(unused.Root);
        _ahead = null;
        _slide.Children.Clear();
        _stage.Show(now);
        _change = s.Run.Change;
        if (_change is { } c)
        {
            _transition = new TransitionStage(c.From >= 0 ? before : null, _stage, c.Transition) { Pixel = Pixel };
            _slide.Children.Add(_transition);
        }
        else _slide.Children.Add(_stage.Root);
        _slide.Children.Add(_film);
        _slide.Children.Add(_ink);
        // slides of one deck are all of one size, the first one tells which
        if (before is null) Place();
        PaintInk();
        PaintFilms();
        PaintCurtain();
    }

    private void Settle()
    {
        _transition!.Release();
        _slide.Children.Remove(_transition);
        _transition = null;
        _change = null;
        _slide.Children.Insert(0, _stage!.Root);
        if (_ahead is { } a) _slide.Children.Insert(0, a.Root);
    }

    /// <summary>The slide as visuals, for asking what lies under the pointer.</summary>
    public SlideStage? Stage => _transition is null ? _stage : null;

    // ───────────── films ─────────────

    public void PaintFilms()
    {
        if (_session is not { } session || _stage is null) return;
        _stage.ConcealSilent(shape => session.Media?.IsPlaying(shape) == true);
        if (session.Media is not { } media) return;
        var films = media.Films.ToList();
        foreach (var piece in _stage.Slide.Scene.Shapes)
        {
            if (piece.Shape is not PictureShape { Media.IsVideo: true } || _stage.Actor(piece.Shape.Id) is not { } actor) continue;
            using var dc = actor.Front.RenderOpen();
            if (films.Find(f => f.Shape == piece.Shape.Id && !f.FullScreen) is not { } film) continue;
            dc.PushTransform(new MatrixTransform(piece.ToPage).Frozen());
            dc.PushClip(piece.Outline);
            dc.DrawVideo(film.Player, new Rect(0, 0, piece.Width, piece.Height));
            dc.Pop();
            dc.Pop();
        }
        using var over = _film.RenderOpen();
        if (films.Find(static f => f is { FullScreen: true, Runs: true }) is not { } large) return;
        var size = _stage.Slide.Size;
        over.DrawRectangle(Brushes.Black, null, new Rect(size));
        double vw = large.Player.NaturalVideoWidth, vh = large.Player.NaturalVideoHeight, k = vw > 0 && vh > 0 ? Math.Min(size.Width / vw, size.Height / vh) : 0;
        if (k > 0) over.DrawVideo(large.Player, new Rect((size.Width - vw * k) / 2, (size.Height - vh * k) / 2, vw * k, vh * k));
    }

    // ───────────── pen and pointer ─────────────

    private void OnInk(InkStroke? grown)
    {
        if (grown is not null && _strokes.TryGetValue(grown, out var v)) Paint(v, grown);
        else PaintInk();
    }

    private static void Paint(DrawingVisual v, InkStroke stroke)
    {
        using var dc = v.RenderOpen();
        stroke.Draw(dc);
    }

    private void PaintInk()
    {
        if (_session is not { } s) return;
        var now = s.Ink.IsShown ? s.Ink.On(s.Run.Slide.Part) : [];
        foreach (var gone in _strokes.Keys.Except(now).ToList())
        {
            _ink.Children.Remove(_strokes[gone]);
            _strokes.Remove(gone);
        }
        foreach (var stroke in now)
        {
            if (_strokes.ContainsKey(stroke)) continue;
            var v = _strokes[stroke] = new DrawingVisual();
            Paint(v, stroke);
            _ink.Children.Add(v);
        }
    }

    private static readonly Brush LaserBrush = new RadialGradientBrush(
        [new GradientStop(Colors.White, 0), new GradientStop(Color.FromRgb(0xFF, 0x4A, 0x3D), 0.22), new GradientStop(Color.FromArgb(0xE8, 0xFF, 0x20, 0x14), 0.42), new GradientStop(Color.FromArgb(0x50, 0xFF, 0x20, 0x14), 0.62), new GradientStop(Color.FromArgb(0, 0xFF, 0x20, 0x14), 1)]).Frozen();

    public void PaintLaser()
    {
        using var dc = _laser.RenderOpen();
        if (_session?.Laser is not { } at || SlideBox.Width <= 0) return;
        var r = Math.Max(5, SlideBox.Width * 0.0085);
        dc.DrawEllipse(LaserBrush, null, ToView(at), r * 1.6, r * 1.6);
    }

    // ───────────── over the slide ─────────────

    public void PaintCurtain()
    {
        using var dc = _curtain.RenderOpen();
        if (_session is not { } s) return;
        if (_over && EndText is { } text)
        {
            var t = new FormattedText(text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, new Typeface(Office.Wpf.Controls.Txt.Ui, FontStyles.Normal, FontWeights.Normal, FontStretches.Normal), Math.Max(12, ActualWidth * 0.012), Brushes.WhiteSmoke, VisualTreeHelper.GetDpi(this).PixelsPerDip);
            dc.DrawText(t, new Point((ActualWidth - t.Width) / 2, Rounding > 0 ? (ActualHeight - t.Height) / 2 : Math.Max(16, ActualHeight * 0.03)));
        }
        if (HasCurtain && s.Curtain != ShowCurtain.None) dc.DrawRectangle(s.Curtain == ShowCurtain.Black ? Brushes.Black : Brushes.White, null, new Rect(RenderSize));
    }
}
