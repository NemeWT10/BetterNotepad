using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>
/// What the audience sees: the slide on black and nothing else. Moving the mouse shows the pointer and a quiet bar in the corner for a
/// moment. With a presenter view on another screen the bar stays away.
/// </summary>
internal sealed class AudienceView : Grid
{
    private static readonly TimeSpan Still = TimeSpan.FromSeconds(2.5);

    private readonly SlideShow _show;
    private readonly BoardInput _input;
    private readonly StackPanel _bar;
    private readonly ShowButton _tools, _zoom;
    private readonly LinkFrame _link = new();
    private readonly DispatcherTimer _still = new() { Interval = Still };
    private Point? _last;

    public AudienceView(SlideShow show)
    {
        _show = show;
        var l = show.Labels;
        Background = Brushes.Black;
        Focusable = true;
        FocusVisualStyle = null;
        Skin.Follow(this);
        UseLayoutRounding = true;
        Board = new Board { EndText = l["end"] };
        Overlay = new ShowOverlay(show);
        _input = new BoardInput(Board, show, OpenMenu);
        _tools = Button("show.pen", l["tools"], null, () => Overlay.OpenTools(Above(_tools!)));
        _zoom = Button("zoom", l["zoom"], "+", show.ToggleZoom);
        _bar = new StackPanel
        {
            Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(22, 0, 0, 20), Opacity = 0, IsHitTestVisible = false,
            Children =
            {
                Button("show.previous", l["previous"], "P", () => show.Session?.Backward()), Button("show.next", l["next"], "N", () => show.Session?.Forward()), _tools, Button("view.sorter", l["grid"], "G", Overlay.OpenSlides), _zoom,
                Button("more", l["more"], null, () => Overlay.OpenMain(Above(_bar!))),
            },
        };
        Children.Add(Board);
        Children.Add(_link);
        Children.Add(_bar);
        Children.Add(Note);
        Children.Add(Overlay);
        Cursor = Cursors.None;
        _still.Tick += (_, _) => Rest();
        PreviewMouseMove += (_, e) => Woken(e.GetPosition(this));
        Overlay.Closed += Woken;
        Loaded += (_, _) => Focus();
        Unloaded += (_, _) => Release();

        static ShowButton Button(string icon, string label, string? keys, Action run) => new(icon, label, keys, run, overSlide: true, size: 40) { Margin = new Thickness(0, 0, 9, 0) };
    }

    public Board Board { get; }

    public ShowOverlay Overlay { get; }

    public ShowNote Note { get; } = new();

    internal BoardInput Input => _input;

    internal bool IsBarShown => _bar.IsHitTestVisible;

    private Point Above(FrameworkElement e) => e.TranslatePoint(new Point(0, -6), this);

    private void OpenMenu(Point at) => Overlay.OpenMain(at);

    /// <summary>The session says that something else is chosen or shown.</summary>
    public void Refresh()
    {
        if (_show.Session is not { } s) return;
        _tools.Dot = s.Tool is ShowTool.Pen ? s.PenColor : s.Tool is ShowTool.Highlighter ? s.MarkerColor : null;
        _tools.Icon = s.Tool switch { ShowTool.Laser => "show.laser", ShowTool.Highlighter => "show.marker", ShowTool.Eraser => "eraser", _ => "show.pen" };
        _zoom.IsOn = s.Zoom.Scale > 1;
        if (_last is { } p) Board.Cursor = _input.CursorAt(p);
        _link.Show(null);
    }

    /// <summary>Nothing of it wakes up any more.</summary>
    public void Release()
    {
        _still.Stop();
        Note.Clear();
        Overlay.Close();
        _still.Stop();
    }

    /// <summary>A frame around the link the keyboard has reached.</summary>
    public void ShowLink(Rect? onSlide) => _link.Show(onSlide is { } r ? new Rect(Board.ToView(r.TopLeft), Board.ToView(r.BottomRight)) : null);

    /// <summary>As if the mouse had just been moved, without waiting (pictures).</summary>
    internal void Pose()
    {
        Woken();
        _bar.BeginAnimation(OpacityProperty, null);
    }

    // ───────────── pointer and bar ─────────────

    private void Woken(Point at)
    {
        // a window that has just come tells a move although nobody touched the mouse
        if (_last is not { } before || (at - before).Length < 2)
        {
            _last ??= at;
            return;
        }
        _last = at;
        Woken();
    }

    private void Woken()
    {
        Cursor = Cursors.Arrow;
        ShowBar(!_show.HasPresenter && _show.Session is { Run.RunsByItself: false });
        _still.Stop();
        _still.Start();
    }

    private void Rest()
    {
        _still.Stop();
        if (Overlay.IsOpen || _bar.IsMouseOver) return;
        ShowBar(false);
        // the pen and the red point stay, the arrow goes
        if (_show.Session is not { Tool: not ShowTool.Arrow }) Board.Cursor = Cursors.None;
        Cursor = Cursors.None;
    }

    private void ShowBar(bool on)
    {
        if (_bar.IsHitTestVisible == on) return;
        _bar.IsHitTestVisible = on;
        OfficeMotion.To(_bar, OpacityProperty, on ? 1 : 0, on ? 140 : 260);
    }

    /// <summary>The frame around a link; it is only there while the keyboard goes through the links.</summary>
    private sealed class LinkFrame : FrameworkElement
    {
        private Rect? _box;

        public LinkFrame() => IsHitTestVisible = false;

        public void Show(Rect? box)
        {
            if (_box == box) return;
            _box = box;
            InvalidateVisual();
        }

        protected override void OnRender(DrawingContext dc)
        {
            if (_box is not { } b) return;
            b.Inflate(4, 4);
            dc.DrawRoundedRectangle(null, new Pen(Brushes.White, 4).Frozen(), b, 5, 5);
            dc.DrawRoundedRectangle(null, new Pen(Brushes.Black, 2) { DashStyle = DashStyles.Dash }.Frozen(), b, 5, 5);
        }
    }
}
