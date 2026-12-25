using System.Windows;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Slides.Wpf.View.Input;

/// <summary>
/// What goes on between pressing and releasing the mouse button on the slide. Near the edges a slide larger than the window scrolls by
/// itself; that is the only time anything runs without the pointer moving.
/// </summary>
internal abstract class SlideDrag(SlidesView view, Point start)
{
    private const double EdgeRoom = 22;

    private Point _last;
    private ModifierKeys _mods;
    private Vector _speed;
    private bool _scrolling;

    protected SlidesView View { get; } = view;

    /// <summary>Where the button went down, units of the surface.</summary>
    protected Point From { get; } = start;

    /// <summary>The same on the slide, points: it stays right when the slide is scrolled meanwhile.</summary>
    protected Point PageFrom { get; } = view.Surface.Geometry.ToPage(start);

    /// <summary>The pointer left the place it was pressed at: from here on it is a drag, not a click.</summary>
    protected bool HasMoved { get; private set; }

    /// <summary>The end is being carried out: losing the mouse now cancels nothing.</summary>
    public bool IsEnding { get; set; }

    protected virtual bool ScrollsAtEdge => true;

    /// <summary>The caret would only be in the way.</summary>
    public virtual bool HidesCaret => true;

    /// <summary>How close something has to be to stick, points of the slide.</summary>
    protected double Reach => 6 / View.Surface.Geometry.Scale;

    protected Point ToPage(Point at) => View.Surface.Geometry.ToPage(at);

    public virtual void Start()
    {
    }

    protected abstract void Move(Point at, ModifierKeys mods);

    /// <summary>The button was let go; without having moved it was a click.</summary>
    public abstract void Finish(Point at, ModifierKeys mods);

    public virtual void Cancel()
    {
    }

    public void Update(Point at, ModifierKeys mods)
    {
        (_last, _mods) = (at, mods);
        if (!HasMoved)
        {
            if (Math.Abs(at.X - From.X) < SystemParameters.MinimumHorizontalDragDistance && Math.Abs(at.Y - From.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            HasMoved = true;
        }
        Move(at, mods);
        if (!ScrollsAtEdge) return;
        var room = View.Surface.Geometry.View;
        _speed = new Vector(Beyond(at.X, room.Width), Beyond(at.Y, room.Height));
        if (_speed is { X: 0, Y: 0 }) StopScrolling();
        else if (!_scrolling && View.IsVisible)
        {
            _scrolling = true;
            CompositionTarget.Rendering += OnFrame;
        }

        static double Beyond(double at, double size) => at < EdgeRoom ? at - EdgeRoom : at > size - EdgeRoom ? at - (size - EdgeRoom) : 0;
    }

    private void OnFrame(object? sender, EventArgs e)
    {
        // farther out = faster
        if (View.ScrollBy(Step(_speed.X), Step(_speed.Y))) Move(_last, _mods);
        else StopScrolling();

        static double Step(double v) => v == 0 ? 0 : Math.Sign(v) * Math.Min(40, 1 + Math.Abs(v) * 0.3);
    }

    public void StopScrolling()
    {
        if (!_scrolling) return;
        _scrolling = false;
        CompositionTarget.Rendering -= OnFrame;
    }
}
