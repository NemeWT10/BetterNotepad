using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// Draws pages as pictures for previews, on a thread of its own that ends when nothing is asked for: a heavy page never holds up the
/// window, and only what was asked for last is drawn.
/// </summary>
internal sealed class PagePainter : IDisposable
{
    private sealed record Wish(PrintPage Page, int Width, int Height, bool Gray, Action<BitmapSource?> Done);

    private readonly Dispatcher _ui = Dispatcher.CurrentDispatcher;
    private readonly object _lock = new();
    private readonly LinkedList<(object Place, Wish Wish)> _wishes = [];
    private bool _running, _disposed;

    /// <summary>Draw at once on the calling thread (pictures in tests).</summary>
    public static bool Immediate { get; set; }

    /// <param name="place">Who asks: a newer wish of the same place replaces the older one.</param>
    /// <param name="done">Gets the picture on the UI thread; null = the page could not be drawn.</param>
    public void Ask(object place, PrintPage page, int width, int height, bool gray, Action<BitmapSource?> done)
    {
        var wish = new Wish(page, Math.Clamp(width, 1, 6000), Math.Clamp(height, 1, 6000), gray, done);
        if (Immediate)
        {
            done(Draw(wish));
            return;
        }
        lock (_lock)
        {
            if (_disposed) return;
            for (var n = _wishes.First; n is not null; n = n.Next)
                if (ReferenceEquals(n.Value.Place, place))
                {
                    _wishes.Remove(n);
                    break;
                }
            _wishes.AddLast((place, wish));
            if (_running) return;
            _running = true;
        }
        _ = StaTask.Run("BetterNotepad.Preview", Work, CancellationToken.None);
    }

    private void Work()
    {
        while (true)
        {
            Wish wish;
            lock (_lock)
            {
                if (_disposed || _wishes.First is not { } first)
                {
                    _running = false;
                    return;
                }
                wish = first.Value.Wish;
                _wishes.RemoveFirst();
            }
            var picture = Draw(wish);
            _ui.BeginInvoke(DispatcherPriority.Render, () =>
            {
                if (!_disposed) wish.Done(picture);
            });
        }
    }

    private static BitmapSource? Draw(Wish wish)
    {
        try
        {
            using var printing = PrintScope.Enter(Math.Max(48, 72 * wish.Width / Math.Max(1, wish.Page.Width)));
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen())
            {
                dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, wish.Width, wish.Height));
                dc.PushTransform(new ScaleTransform(wish.Width / wish.Page.Width, wish.Height / wish.Page.Height));
                dc.PushClip(new RectangleGeometry(new Rect(0, 0, wish.Page.Width, wish.Page.Height)));
                wish.Page.Draw(dc);
                dc.Pop();
                dc.Pop();
            }
            var bitmap = new RenderTargetBitmap(wish.Width, wish.Height, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual);
            BitmapSource result = wish.Gray ? new FormatConvertedBitmap(bitmap, PixelFormats.Gray8, null, 0) : bitmap;
            result.Freeze();
            return result;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return null; // the document changed underneath, or something in it cannot be drawn: the place stays white
        }
    }

    public void Dispose()
    {
        lock (_lock)
        {
            _disposed = true;
            _wishes.Clear();
        }
    }
}
