using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;

namespace BetterNotepad.Slides.Wpf.View.Desk;

/// <summary>
/// The caret, turned together with its text. Blinks at the speed set in Windows and stays on after some seconds without a key: a
/// presentation nobody types in runs no timer.
/// </summary>
internal sealed class CaretLine : DrawingVisual
{
    private const int MostBlinks = 20;

    [DllImport("user32.dll")]
    private static extern uint GetCaretBlinkTime();

    private readonly DispatcherTimer _timer = new(DispatcherPriority.Background);
    private int _blinks;
    private bool _active;

    public CaretLine() => _timer.Tick += (_, _) =>
    {
        if (++_blinks >= MostBlinks) _timer.Stop();
        Opacity = _blinks >= MostBlinks || Opacity < 0.5 ? 1 : 0;
    };

    public bool IsBlinking => _timer.IsEnabled;

    /// <summary>Where it stands in units of its element, before <see cref="To"/>; empty = there is none.</summary>
    public Rect At { get; private set; } = Rect.Empty;

    /// <summary>From the measures of the text to the element.</summary>
    public Matrix To { get; private set; } = Matrix.Identity;

    /// <summary>The upright box around it in the element, for input methods.</summary>
    public Rect Bounds => At.IsEmpty ? At : Rect.Transform(At, To);

    public void Show(Rect at, Matrix to, Brush brush, bool active)
    {
        (At, To) = (at, to);
        using (var dc = RenderOpen())
            if (!at.IsEmpty)
            {
                dc.PushTransform(new MatrixTransform(to));
                // at least one and a half units wide, whatever the zoom
                var k = Math.Sqrt(Math.Abs(to.Determinant));
                var wide = Math.Max(1.5 / Math.Max(k, 1e-6), 0.6);
                dc.DrawRectangle(brush, null, at.Width <= at.Height ? new Rect(at.X, at.Y, Math.Max(at.Width, wide), at.Height) : new Rect(at.X, at.Y, at.Width, Math.Max(at.Height, wide)));
            }
        _active = active && !at.IsEmpty;
        _blinks = 0;
        Opacity = _active ? 1 : 0;
        _timer.Stop();
        var ms = GetCaretBlinkTime();
        if (!_active || ms is 0 or uint.MaxValue) return;
        _timer.Interval = TimeSpan.FromMilliseconds(ms);
        _timer.Start();
    }

    public void Hide() => Show(Rect.Empty, Matrix.Identity, Brushes.Black, false);

    public void Stop() => _timer.Stop();
}
