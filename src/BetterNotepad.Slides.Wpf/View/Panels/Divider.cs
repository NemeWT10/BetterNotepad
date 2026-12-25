using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>The line between two parts of the window; it can be dragged, a double click goes back to the usual size.</summary>
internal sealed class Divider : FrameworkElement
{
    private const double Grip = 7;

    private readonly bool _upright;
    private double? _from;
    private double _at;

    /// <param name="upright">Between a left and a right part.</param>
    public Divider(bool upright)
    {
        _upright = upright;
        Cursor = upright ? Cursors.SizeWE : Cursors.SizeNS;
        // lies over both neighbors: the line is thin, the place to grab it is not
        Margin = upright ? new Thickness(-3, 0, -4, 0) : new Thickness(0, -3, 0, -4);
        Panel.SetZIndex(this, 5);
    }

    /// <summary>The size the divider changes, when dragging starts.</summary>
    public required Func<double> Size { get; init; }

    /// <summary>+1: dragging to the right (or down) makes it larger, −1: smaller.</summary>
    public int Direction { get; init; } = 1;

    public required Action<double> Resize { get; init; }
    public Action? Done { get; init; }
    public Action? Reset { get; init; }

    protected override Size MeasureOverride(Size available) => _upright ? new Size(Grip, 0) : new Size(0, Grip);

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        var over = IsMouseOver || _from is not null;
        double thick = over ? 2 : 1, middle = Math.Floor(((_upright ? ActualWidth : ActualHeight) - thick) / 2);
        dc.DrawRectangle(over ? skin.Accent : skin.Border, null, _upright ? new Rect(middle, 0, thick, ActualHeight) : new Rect(0, middle, ActualWidth, thick));
    }

    protected override void OnMouseEnter(MouseEventArgs e) => InvalidateVisual();
    protected override void OnMouseLeave(MouseEventArgs e) => InvalidateVisual();

    private double Along(MouseEventArgs e)
    {
        var p = e.GetPosition((IInputElement)Parent);
        return _upright ? p.X : p.Y;
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        if (e.ClickCount == 2)
        {
            Reset?.Invoke();
            Done?.Invoke();
            return;
        }
        (_from, _at) = (Size(), Along(e));
        CaptureMouse();
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        if (_from is { } from) Resize(from + (Along(e) - _at) * Direction);
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => ReleaseMouseCapture();

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        if (_from is null) return;
        _from = null;
        InvalidateVisual();
        Done?.Invoke();
    }
}
