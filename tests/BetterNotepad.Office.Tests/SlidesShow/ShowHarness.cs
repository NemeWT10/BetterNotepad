using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Ribbon;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>A show without a window whose clock is moved by hand; what it shows can be looked at as pixels.</summary>
internal sealed class ShowHarness : IDisposable
{
    private readonly OfficePackage _package;

    public ShowHarness((OfficePackage Package, Presentation Presentation) deck, int start = 0, int width = 480, bool fits = true, Func<ShowOptions, ShowOptions>? options = null)
    {
        (_package, Presentation) = deck;
        Renderer = new SlideRenderer(_package, new TextLayouter());
        var o = new ShowOptions { Package = _package, Silent = true, Clock = () => Now };
        var (w, h) = Presentation.SlideSize;
        Session = new ShowSession(Presentation, Renderer, options?.Invoke(o) ?? o, start, width / (w / 12700.0));
        Board = new Board { EndText = "End" };
        Arrange(Board, width, fits ? Math.Round(width * (double)h / w) : width * 0.75);
        Session.Join(Board);
    }

    public Presentation Presentation { get; }
    public SlideRenderer Renderer { get; }
    public ShowSession Session { get; }
    public Board Board { get; }

    /// <summary>The time, in milliseconds.</summary>
    public double Now { get; private set; }

    public static void Arrange(FrameworkElement e, double w, double h)
    {
        e.Measure(new Size(w, h));
        e.Arrange(new Rect(0, 0, w, h));
        e.UpdateLayout();
    }

    /// <summary>Lets so much time pass and shows the moment.</summary>
    public ShowHarness Wait(double ms)
    {
        Now += ms;
        Session.Refresh();
        return this;
    }

    /// <summary>Lets the work in the background arrive.</summary>
    public static void Pump(int ms = 0)
    {
        var until = Environment.TickCount64 + ms;
        do Dispatcher.CurrentDispatcher.Invoke(static () => { }, DispatcherPriority.ApplicationIdle);
        while (Environment.TickCount64 < until);
    }

    /// <summary>Waits for something that comes by itself. The limit is only for what never comes: beside other work a moment can take long.</summary>
    public static bool Until(Func<bool> done, int ms = 120000)
    {
        var end = Environment.TickCount64 + ms;
        while (!done())
        {
            if (Environment.TickCount64 > end) return false;
            Pump();
            Thread.Sleep(2);
        }
        return true;
    }

    public BitmapSource Picture() => Picture(Board);

    public static BitmapSource Picture(FrameworkElement e, double dpi = 96)
    {
        var b = new RenderTargetBitmap((int)Math.Ceiling(e.ActualWidth * dpi / 96), (int)Math.Ceiling(e.ActualHeight * dpi / 96), dpi, dpi, PixelFormats.Pbgra32);
        b.Render(e);
        b.Freeze();
        return b;
    }

    public Func<double, double, Color> Pixels() => Pixels(Picture());

    /// <summary>Colors by share of the width and height.</summary>
    public static Func<double, double, Color> Pixels(BitmapSource b)
    {
        int w = b.PixelWidth, h = b.PixelHeight;
        var d = new byte[w * h * 4];
        b.CopyPixels(d, w * 4, 0);
        return (x, y) =>
        {
            var o = (Math.Clamp((int)(y * h), 0, h - 1) * w + Math.Clamp((int)(x * w), 0, w - 1)) * 4;
            return Color.FromArgb(d[o + 3], d[o + 2], d[o + 1], d[o]);
        };
    }

    // ───────────── pictures to look at ─────────────

    /// <summary>artifacts\slides-ui-review\show, when the folder for reviews is there and pictures are wanted (BN_SHOW_PICTURES=1).</summary>
    public static string? PictureFolder
    {
        get
        {
            if (Environment.GetEnvironmentVariable("BN_SHOW_PICTURES") != "1") return null;
            for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
                if (Path.Combine(d.FullName, "artifacts", "slides-ui-review") is var folder && Directory.Exists(folder)) return Directory.CreateDirectory(Path.Combine(folder, "show")).FullName;
            return null;
        }
    }

    public static void Save(BitmapSource b, string name)
    {
        if (PictureFolder is not { } folder) return;
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(b));
        using var f = File.Create(Path.Combine(folder, name + ".png"));
        png.Save(f);
    }

    /// <summary>Rows of pictures with a name in front of each.</summary>
    public static BitmapSource Sheet(IReadOnlyList<(string Name, IReadOnlyList<BitmapSource> Pictures)> rows, int columns = 1)
    {
        const int gap = 6, label = 108;
        var first = rows[0].Pictures[0];
        int w = first.PixelWidth, h = first.PixelHeight, count = rows.Max(static r => r.Pictures.Count), across = label + count * (w + gap), down = (rows.Count + columns - 1) / columns;
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(Brushes.DimGray, null, new Rect(0, 0, across * columns, down * (h + gap) + gap));
            for (var r = 0; r < rows.Count; r++)
            {
                double x = r / down * across, y = gap + r % down * (h + gap);
                var t = new FormattedText(rows[r].Name, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), 11, Brushes.White, 1) { MaxTextWidth = label - 8 };
                dc.DrawText(t, new Point(x + 4, y));
                for (var i = 0; i < rows[r].Pictures.Count; i++) dc.DrawImage(rows[r].Pictures[i], new Rect(x + label + i * (w + gap), y, w, h));
            }
        }
        var b = new RenderTargetBitmap(across * columns, down * (h + gap) + gap, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        b.Freeze();
        return b;
    }

    public static void Run(Action test) => Sta.Run(test);

    public void Dispose()
    {
        Session.Dispose();
        _package.Dispose();
    }
}
