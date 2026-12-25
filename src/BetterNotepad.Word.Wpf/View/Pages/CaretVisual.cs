using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>
/// The caret. Blinks with the speed set in Windows and, like the caret of Windows itself, stays on after a few seconds without a key:
/// an open document nobody types in runs no timer.
/// </summary>
internal sealed class CaretVisual : DrawingVisual
{
    private const int MostBlinks = 20;

    [DllImport("user32.dll")]
    private static extern uint GetCaretBlinkTime();

    private readonly DispatcherTimer _timer = new(DispatcherPriority.Background);
    private Rect _at = Rect.Empty;
    private double _angle;
    private Brush? _brush;
    private int _blinks;
    private bool _active;

    public CaretVisual() => _timer.Tick += (_, _) => Blink();

    public bool IsBlinking => _timer.IsEnabled;

    /// <summary>Puts it somewhere on the surface; empty = no caret. It is fully visible right after a move.</summary>
    /// <param name="angle">Turned around its middle (text in a turned box).</param>
    public void Show(Rect at, Brush brush, bool active, double angle = 0)
    {
        if (at != _at || !Equals(brush, _brush) || angle != _angle)
        {
            _at = at;
            _angle = angle;
            _brush = brush;
            using var dc = RenderOpen();
            if (!at.IsEmpty)
            {
                if (angle != 0) dc.PushTransform(new RotateTransform(angle, at.X + at.Width / 2, at.Y + at.Height / 2));
                dc.DrawRectangle(brush, null, at);
                if (angle != 0) dc.Pop();
            }
        }
        _active = active && !at.IsEmpty;
        Restart();
    }

    private void Restart()
    {
        _blinks = 0;
        Opacity = _active ? 1 : 0;
        _timer.Stop();
        var ms = GetCaretBlinkTime();
        if (!_active || ms is 0 or uint.MaxValue) return;
        _timer.Interval = TimeSpan.FromMilliseconds(ms);
        _timer.Start();
    }

    private void Blink()
    {
        if (++_blinks >= MostBlinks)
        {
            _timer.Stop();
            Opacity = 1;
            return;
        }
        Opacity = Opacity > 0.5 ? 0 : 1;
    }

    public void Stop() => _timer.Stop();
}
