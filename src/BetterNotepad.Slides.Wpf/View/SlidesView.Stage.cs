using System.Windows;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Desk;

namespace BetterNotepad.Slides.Wpf.View;

// The slide on its desk: which page is in front, its scene, zoom and scrolling.
public sealed partial class SlidesView
{
    /// <summary>How long opening another slide may hold up the window before it is finished in the background.</summary>
    private const int PatienceMs = 70;

    private ISlideScene? _scene;
    private (Presentation Presentation, SlidePage Page)? _wanted, _tried;
    private bool _fits = true, _gliding, _toEnd;
    private double _glideTo, _wheelRest, _sharpness = 2;
    private TimeSpan _glideAt;
    private int _sceneNumber;

    // ───────────── the page in front ─────────────

    /// <summary>The page on the desk: notes are written in their own pane, their slide stays in front.</summary>
    internal SlidePage? Front
    {
        get
        {
            var page = Editor.Page;
            if (_mode == SlidesViewMode.Notes) return page is Slide s ? s.Notes ?? page : page;
            return page is NotesPage n ? Document.OwnerOfNotes(n.Part) ?? page : page;
        }
    }

    /// <summary>The slide in front, also while its notes are written; null in the master view.</summary>
    internal Slide? FrontSlide => Editor.Page switch { Slide s => s, NotesPage n => Document.OwnerOfNotes(n.Part), _ => null };

    internal int FrontIndex => FrontSlide is { } s ? Document.IndexOf(s.Part) : -1;

    internal ISlideScene? Scene => _scene;

    /// <summary>What is shown is only tried out (dragged, chosen in a list), not the presentation itself.</summary>
    internal bool IsTrying => _tried is not null;

    private static Size SizeOf(Presentation p, SlidePage page)
    {
        var (w, h) = page.Kind is PageKind.Notes or PageKind.NotesMaster or PageKind.HandoutMaster ? p.NotesSize : p.SlideSize;
        return new Size(w / (double)Units.EmuPerPoint, h / (double)Units.EmuPerPoint);
    }

    /// <summary>Shows the page in front as it is now; what is shown already stays.</summary>
    private void ShowFront()
    {
        if (_released || _disposed || Front is not { } front) return;
        var (p, page) = _tried ?? (Document, front);
        if (_wanted is { } w && ReferenceEquals(w.Presentation, p) && ReferenceEquals(w.Page, page))
        {
            // only another caret: a prompt goes when something is written in its place
            if (_scene is { } same && Textless != _surface.TextlessShape) _surface.Show(same, Textless);
            return;
        }
        // what is played belongs to the slide as it was
        StopPlaying();
        StopMedia();
        var other = _wanted?.Page.Part != page.Part;
        _wanted = (p, page);
        var number = ++_sceneNumber;
        if (!other || !IsVisible)
        {
            // an edit shows at once
            if (Make(p, page) is { } now) Take(now, other);
            return;
        }
        var work = Task.Run(() => Make(p, page));
        if (work.Wait(PatienceMs))
        {
            if (work.Result is { } quick) Take(quick, true);
            return;
        }
        // a slide with much on it: its small picture stands in until it is ready
        ShowPlaceholder(p, page);
        work.ContinueWith(t => Dispatcher.BeginInvoke(() =>
        {
            if (number == _sceneNumber && !_released && !_disposed && t.Result is { } late) Take(late, true);
        }), TaskScheduler.Default);
    }

    private ISlideScene? Make(Presentation p, SlidePage page)
    {
        try
        {
            return _services.Renderer.Create(p, page, new SceneOptions(SceneUse.Edit) { PixelsPerPoint = _sharpness, Prompts = CanEdit, Now = _services.Now() });
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            Dispatcher.BeginInvoke(() => Failed?.Invoke(ex));
            return null;
        }
    }

    private void Take(ISlideScene scene, bool other)
    {
        if (!ReferenceEquals(_scene, scene))
        {
            if (_scene is not null) _scene.Ready -= OnPicturesReady;
            _scene = scene;
            scene.Ready += OnPicturesReady;
        }
        var g = _surface.Geometry with { Page = new Size(scene.Width, scene.Height), Content = Around(scene) };
        if (other) g = g.Scrolled(g.X, _toEnd ? g.MaxY : 0);
        _toEnd = false;
        Place(_fits ? Fitted(g) : g.Scrolled(g.X, g.Y));
        _surface.Show(scene, Textless);
        UpdateCaret();
        PlaceParts();
        UpdateGalleries();
        StartSpelling();
        RaiseStatus();
    }

    private static Rect Around(ISlideScene scene)
    {
        var r = Rect.Empty;
        foreach (var s in scene.Shapes)
            if (!s.Bounds.IsEmpty) r.Union(s.Bounds);
        return r;
    }

    private void OnPicturesReady()
    {
        if (!_disposed && !_released && _scene is { } s) _surface.Show(s, Textless, again: true);
    }

    private void ShowPlaceholder(Presentation p, SlidePage page)
    {
        if (_scene is not null) _scene.Ready -= OnPicturesReady;
        _scene = null;
        var g = _surface.Geometry with { Page = SizeOf(p, page), Content = Rect.Empty };
        Place(_fits ? Fitted(g) : g.Scrolled(g.X, 0));
        _surface.ShowPicture(_thumbnails.Get(p, page, p.IndexOf(page.Part) is >= 0 and var i ? p.NumberOf(i) : null, 240));
        UpdateCaret();
        PlaceParts();
    }

    /// <summary>The shape in whose empty text the caret stands: its prompt is gone, the view lays out the caret's line by itself. 0 = none.</summary>
    private int Textless => Editor.Selection.Text?.Text is { InCell: false } t && t.Page == Front?.Part && Editor.TextOf(t) is null or { IsEmpty: true } ? Editor.Selection.Text?.Text.Shape ?? 0 : 0;

    // ───────────── trying out ─────────────

    /// <summary>
    /// Shows the page as it would be after some operations, without changing the presentation: a shape that is resized, a color under
    /// the pointer.
    /// </summary>
    internal void Try(Action<PresentationEditor> operations)
    {
        var e = new PresentationEditor(Document, Editor.Package) { Names = Editor.Names, Language = Editor.Language };
        e.Select(Editor.Selection);
        operations(e);
        if (Front is not { } front || e.Presentation.Page(front.Part) is not { } page) return;
        _tried = (e.Presentation, page);
        ShowFront();
    }

    internal void EndTrying()
    {
        if (_tried is null) return;
        _tried = null;
        ShowFront();
    }

    // ───────────── zoom ─────────────

    /// <summary>1 = 100 %.</summary>
    public double Zoom
    {
        get => _surface.Geometry.Zoom;
        set => SetZoom(value, null);
    }

    /// <summary>The zoom follows the window so that the whole slide is seen.</summary>
    public bool FitsWindow
    {
        get => _fits;
        set
        {
            StopGlide();
            _fits = value;
            if (value) Place(Fitted(_surface.Geometry));
            AfterZoom();
        }
    }

    /// <summary>One step in (+1) or out (−1).</summary>
    public void ZoomStep(int direction)
    {
        if (_mode == SlidesViewMode.Sorter && _sorter is not null) _sorter.PictureWidth *= direction > 0 ? 1.15 : 1 / 1.15;
        else SetZoom(_surface.Geometry.Step(direction), null);
    }

    private static CanvasGeometry Fitted(CanvasGeometry g) => g with { X = 0, Y = 0, Zoom = Math.Floor(g.Fit * 1000) / 1000 };

    /// <param name="around">The place of the surface that stays where it is; null = the middle of what is selected, or of the window.</param>
    private void SetZoom(double zoom, Point? around)
    {
        StopGlide();
        _fits = false;
        var g = _surface.Geometry;
        if (around is null && g.ToView(SelectionBounds) is { IsEmpty: false } r && new Rect(g.View).IntersectsWith(r)) around = new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
        Place(g.Zoomed(zoom, around));
        AfterZoom();
    }

    private void AfterZoom()
    {
        if (_wanted is null) ShowFront();
        UpdateCaret();
        PlaceParts();
        _surface.RedrawOver();
        RaiseStatus();
        RaiseState();
    }

    private void Place(CanvasGeometry g)
    {
        _surface.Place(g);
        // pictures are decoded for the size they are shown at, in steps: zooming a little needs no new ones
        var step = Math.Pow(2, Math.Ceiling(Math.Log2(Math.Max(g.Scale * VisualTreeHelper.GetDpi(this).PixelsPerDip, 0.5))));
        if (step > _sharpness)
        {
            _sharpness = step;
            if (_scene?.Shapes.Any(static x => x.Shape is PictureShape or GroupShape) == true) _wanted = null;
        }
        UpdateScrollBars();
        PlaceRulers();
    }

    private void OnResized()
    {
        var g = _surface.Geometry with { View = _surface.RenderSize };
        Place(_fits ? Fitted(g) : g.Scrolled(g.X, g.Y));
        if (_wanted is null) ShowFront();
        UpdateCaret();
        PlaceParts();
        RaiseStatus();
    }

    // ───────────── scrolling ─────────────

    private void ConnectScrolling()
    {
        _vertical.Scroll += (_, e) => OnDeckScroll(e);
        _horizontal.Scroll += (_, e) =>
        {
            StopGlide();
            ScrollTo(e.NewValue, _surface.Geometry.Y);
        };
    }

    /// <summary>The upright bar goes through the whole presentation: one stretch per slide, as long as that slide is high.</summary>
    private double Stretch => _surface.Geometry.MaxY + Math.Max(1, _surface.Geometry.View.Height);

    private void UpdateScrollBars()
    {
        var g = _surface.Geometry;
        var n = _mode is SlidesViewMode.Normal or SlidesViewMode.Notes ? Math.Max(1, Document.Slides.Length) : 1;
        Set(_vertical, n * Stretch - g.View.Height, g.View.Height, Math.Max(0, FrontIndex) * Stretch + g.Y);
        Set(_horizontal, g.MaxX, g.View.Width, g.X);

        void Set(ScrollBar bar, double max, double view, double value)
        {
            bar.Maximum = Math.Max(0, max);
            bar.ViewportSize = view;
            bar.LargeChange = Math.Max(1, view);
            bar.SmallChange = 48;
            bar.Value = value;
            bar.Visibility = max > 0.5 && !_options.Compact ? Visibility.Visible : Visibility.Collapsed;
        }
    }

    private void OnDeckScroll(ScrollEventArgs e)
    {
        switch (e.ScrollEventType)
        {
            case ScrollEventType.SmallDecrement or ScrollEventType.SmallIncrement: ScrollDown(e.ScrollEventType == ScrollEventType.SmallIncrement ? 48 : -48); break;
            case ScrollEventType.LargeDecrement or ScrollEventType.LargeIncrement: ScrollDown((e.ScrollEventType == ScrollEventType.LargeIncrement ? 1 : -1) * _surface.Geometry.View.Height * 0.9); break;
            default:
                var index = Math.Clamp((int)(e.NewValue / Stretch), 0, Math.Max(0, Document.Slides.Length - 1));
                var deck = _mode != SlidesViewMode.Master && Document.Slides.Length > 0;
                if (!deck || index == FrontIndex)
                {
                    StopGlide();
                    ScrollTo(_surface.Geometry.X, e.NewValue - (deck ? index * Stretch : 0));
                }
                // while the thumb moves only the number and title of the slide are shown; it opens when the thumb is let go
                if (e.ScrollEventType == ScrollEventType.ThumbTrack)
                {
                    if (deck && Document.Slides.Length > 1) ShowDeckTip(index);
                    return;
                }
                HideDeckTip();
                if (deck && index != FrontIndex) GoToSlide(index);
                break;
        }
        UpdateScrollBars();
    }

    private void ScrollTo(double x, double y)
    {
        Place(_surface.Geometry.Scrolled(x, y));
        UpdateCaret();
        PlaceParts();
    }

    /// <summary>Down or up by so much; at the end of the slide comes the next one.</summary>
    private void ScrollDown(double by)
    {
        var g = _surface.Geometry;
        var y = _gliding ? _glideTo : g.Y;
        if (by > 0 ? y >= g.MaxY - 0.5 : y <= 0.5) StepSlide(by > 0 ? 1 : -1, fromBelow: by < 0);
        else GlideTo(y + by);
    }

    private void OnWheel(MouseWheelEventArgs e)
    {
        // lists, cards and dialogs over the slide scroll themselves
        if (e.OriginalSource is DependencyObject d && !ReferenceEquals(d, _surface) && _overlay.IsAncestorOf(d)) return;
        e.Handled = true;
        Wheel(e.Delta, Keyboard.Modifiers, e.GetPosition(_surface));
    }

    internal void Wheel(int delta, ModifierKeys mods, Point at)
    {
        if (mods.HasFlag(ModifierKeys.Control))
        {
            SetZoom(_surface.Geometry.Zoom * Math.Pow(1.1, delta / 120.0), at);
            return;
        }
        var g = _surface.Geometry;
        if (mods.HasFlag(ModifierKeys.Shift))
        {
            StopGlide();
            ScrollTo(g.X - delta, g.Y);
            return;
        }
        var by = -delta / 120.0 * Math.Max(1, SystemParameters.WheelScrollLines) * 34;
        var y = _gliding ? _glideTo : g.Y;
        if (delta > 0 ? y > 0.5 : y < g.MaxY - 0.5)
        {
            _wheelRest = 0;
            // the small steps of a touch pad are followed directly
            if (Math.Abs(delta) >= 60) GlideTo(y + by);
            else
            {
                StopGlide();
                ScrollTo(g.X, g.Y + by);
            }
            return;
        }
        // at the end a whole notch turns to the next slide
        if (Math.Sign(_wheelRest) != Math.Sign(delta)) _wheelRest = 0;
        _wheelRest += delta;
        if (Math.Abs(_wheelRest) < 120 || _drag is not null) return;
        _wheelRest = 0;
        StepSlide(delta > 0 ? -1 : 1, fromBelow: delta > 0);
    }

    private void GlideTo(double y)
    {
        _glideTo = Math.Clamp(y, 0, _surface.Geometry.MaxY);
        if (!OfficeMotion.Enabled() || !IsVisible)
        {
            StopGlide();
            ScrollTo(_surface.Geometry.X, _glideTo);
            return;
        }
        if (_gliding) return;
        _gliding = true;
        _glideAt = TimeSpan.Zero;
        CompositionTarget.Rendering += OnGlide;
    }

    private void OnGlide(object? sender, EventArgs e)
    {
        var now = ((RenderingEventArgs)e).RenderingTime;
        var ms = _glideAt == TimeSpan.Zero ? 16 : (now - _glideAt).TotalMilliseconds;
        if (ms <= 0) return;
        _glideAt = now;
        var g = _surface.Geometry;
        var left = _glideTo - g.Y;
        var step = left * (1 - Math.Exp(-Math.Min(ms, 64) / 55));
        if (Math.Abs(left) < 1 || Math.Abs(step) < 0.5)
        {
            StopGlide();
            ScrollTo(g.X, _glideTo);
        }
        else ScrollTo(g.X, g.Y + step);
    }

    private void StopGlide()
    {
        if (!_gliding) return;
        _gliding = false;
        CompositionTarget.Rendering -= OnGlide;
    }

    /// <summary>For drags near the edge; false = there is nothing further.</summary>
    internal bool ScrollBy(double x, double y)
    {
        var g = _surface.Geometry;
        var to = g.Scrolled(g.X + x, g.Y + y);
        if (to.X == g.X && to.Y == g.Y) return false;
        ScrollTo(to.X, to.Y);
        return true;
    }

    /// <summary>Brings a rectangle of the slide into sight.</summary>
    private void Reveal(Rect page)
    {
        var g = _surface.Geometry.Revealing(page);
        if (g != _surface.Geometry) ScrollTo(g.X, g.Y);
    }

    // ───────────── from slide to slide ─────────────

    /// <summary>Opens a slide by its place (0-based).</summary>
    public void GoToSlide(int index)
    {
        if (index < 0 || index >= Document.Slides.Length) return;
        if (_mode == SlidesViewMode.Master) Mode = SlidesViewMode.Normal;
        Editor.SelectPage(Document.Slides[index].Part);
    }

    private void StepSlide(int by, bool fromBelow = false)
    {
        StopGlide();
        if (_mode == SlidesViewMode.Master)
        {
            _panel?.HandleKey(by > 0 ? Key.Down : Key.Up, ModifierKeys.None);
            return;
        }
        var to = FrontIndex + by;
        if (to < 0 || to >= Document.Slides.Length) return;
        _toEnd = fromBelow;
        GoToSlide(to);
    }
}
