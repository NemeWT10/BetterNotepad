using System.Windows;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Word.Wpf.View.Input;

/// <summary>
/// What goes on between pressing and releasing the mouse button. Near the upper and lower edge the pages scroll by themselves; that
/// is the only time anything runs without the pointer moving.
/// </summary>
internal abstract class Drag(WordView view, Point start)
{
    private const double EdgeRoom = 26;

    private Point _last;
    private ModifierKeys _mods;
    private double _speed;
    private bool _scrolling;

    protected WordView View { get; } = view;
    protected Point From { get; } = start;

    /// <summary>The pointer left the place it was pressed at: from here on it is a drag, not a click.</summary>
    protected bool HasMoved { get; private set; }

    /// <summary>The end is being carried out: losing the mouse now cancels nothing.</summary>
    public bool IsEnding { get; set; }

    protected virtual bool ScrollsAtEdge => true;

    public virtual void Start()
    {
    }

    protected abstract void Move(Point at, ModifierKeys mods);

    public abstract void Finish(Point at);

    public virtual void Cancel()
    {
    }

    public void Update(Point at, ModifierKeys mods)
    {
        _last = at;
        _mods = mods;
        if (!HasMoved)
        {
            if (Math.Abs(at.X - From.X) < SystemParameters.MinimumHorizontalDragDistance && Math.Abs(at.Y - From.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            HasMoved = true;
        }
        Move(at, mods);
        if (!ScrollsAtEdge) return;
        var high = View.SurfaceHeight;
        _speed = at.Y < EdgeRoom ? at.Y - EdgeRoom : at.Y > high - EdgeRoom ? at.Y - (high - EdgeRoom) : 0;
        if (_speed == 0) StopScrolling();
        else if (!_scrolling && View.IsVisible)
        {
            _scrolling = true;
            CompositionTarget.Rendering += OnFrame;
        }
    }

    private void OnFrame(object? sender, EventArgs e)
    {
        // farther out = faster
        if (View.ScrollBy(Math.Sign(_speed) * Math.Min(60, 2 + Math.Abs(_speed) * 0.35))) Move(_last, _mods);
        else StopScrolling();
    }

    public void StopScrolling()
    {
        if (!_scrolling) return;
        _scrolling = false;
        CompositionTarget.Rendering -= OnFrame;
    }
}
