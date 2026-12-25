using System.Windows;

namespace BetterNotepad.Slides.Wpf.View.Desk;

/// <summary>
/// Where the slide lies in the window: zoom, scroll place and the way between points of the slide and units of the screen. Immutable,
/// no UI: a change of the window, the zoom or the slide makes a new one.
/// </summary>
internal sealed record CanvasGeometry
{
    public const double MinZoom = 0.1, MaxZoom = 4;

    /// <summary>Desk around the slide: room for handles and for the shadow.</summary>
    public const double Margin = 30;

    /// <summary>Screen units per point at 100 %.</summary>
    private const double Unit = 96.0 / 72;

    public static readonly double[] Steps = [0.1, 0.17, 0.25, 0.33, 0.5, 0.66, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];

    /// <summary>The window, screen units.</summary>
    public Size View { get; init; } = new(800, 600);

    /// <summary>The slide in points.</summary>
    public Size Page { get; init; } = new(960, 540);

    /// <summary>What sticks out of the slide, points of the slide; it can be scrolled to.</summary>
    public Rect Content { get; init; } = Rect.Empty;

    public double Zoom { get; init; } = 1;

    /// <summary>Scrolled so far, screen units; between 0 and <see cref="MaxX"/> / <see cref="MaxY"/>.</summary>
    public double X { get; init; }
    public double Y { get; init; }

    /// <summary>Screen units per point.</summary>
    public double Scale => Zoom * Unit;

    /// <summary>The slide with everything that sticks out and the desk around, relative to the slide's corner, in screen units.</summary>
    private Rect Extent
    {
        get
        {
            var k = Scale;
            var r = new Rect(0, 0, Page.Width * k, Page.Height * k);
            r.Inflate(Margin, Margin);
            if (!Content.IsEmpty)
            {
                var c = new Rect(Content.X * k, Content.Y * k, Content.Width * k, Content.Height * k);
                if (!new Rect(0, 0, Page.Width * k, Page.Height * k).Contains(c))
                {
                    c.Inflate(12, 12);
                    r.Union(c);
                }
            }
            return r;
        }
    }

    public double MaxX => Math.Max(0, Extent.Width - View.Width);
    public double MaxY => Math.Max(0, Extent.Height - View.Height);

    /// <summary>The slide's upper left corner in the window.</summary>
    public Point Origin
    {
        get
        {
            var e = Extent;
            // what fits stands in the middle: the slide itself as long as there is room for it with all that sticks out
            double x = e.Width > View.Width ? -e.X - X : Centered(View.Width, Page.Width * Scale, e.X, e.Right), y = e.Height > View.Height ? -e.Y - Y : Centered(View.Height, Page.Height * Scale, e.Y, e.Bottom);
            return new Point(x, y);

            static double Centered(double room, double size, double from, double to) => Math.Clamp((room - size) / 2, -from, Math.Max(-from, room - to));
        }
    }

    public Rect PageRect => new(Origin, new Size(Page.Width * Scale, Page.Height * Scale));

    public Point ToView(Point page) => new(Origin.X + page.X * Scale, Origin.Y + page.Y * Scale);

    public Rect ToView(Rect page) => page.IsEmpty ? page : new Rect(ToView(page.TopLeft), new Size(page.Width * Scale, page.Height * Scale));

    public Point ToPage(Point view) => new((view.X - Origin.X) / Scale, (view.Y - Origin.Y) / Scale);

    /// <summary>The zoom at which the whole slide is seen.</summary>
    public double Fit => View.Width <= 2 * Margin || View.Height <= 2 * Margin || Page.Width <= 0 || Page.Height <= 0 ? Zoom
        : Math.Clamp(Math.Min((View.Width - 2 * Margin) / (Page.Width * Unit), (View.Height - 2 * Margin) / (Page.Height * Unit)), MinZoom, MaxZoom);

    public CanvasGeometry Scrolled(double x, double y) => this with { X = Math.Clamp(x, 0, MaxX), Y = Math.Clamp(y, 0, MaxY) };

    /// <summary>Another zoom; the point of the slide under <paramref name="around"/> stays there.</summary>
    public CanvasGeometry Zoomed(double zoom, Point? around = null)
    {
        var at = around ?? new Point(View.Width / 2, View.Height / 2);
        var p = ToPage(at);
        var g = this with { Zoom = Math.Clamp(Math.Round(zoom, 3), MinZoom, MaxZoom), X = 0, Y = 0 };
        var now = g.ToView(p);
        return g.Scrolled(now.X - at.X, now.Y - at.Y);
    }

    /// <summary>The next step in (+1) or out (−1).</summary>
    public double Step(int direction) => direction > 0 ? Steps.FirstOrDefault(s => s > Zoom * 1.02, MaxZoom) : Steps.LastOrDefault(s => s < Zoom * 0.98, MinZoom);

    /// <summary>Scrolled just far enough to show a rectangle of the slide.</summary>
    public CanvasGeometry Revealing(Rect page, double room = 24)
    {
        if (page.IsEmpty) return this;
        var r = ToView(page);
        return Scrolled(X + By(r.Left, r.Right, View.Width), Y + By(r.Top, r.Bottom, View.Height));

        double By(double from, double to, double size) => to - from > size - 2 * room || from < room ? from - room > 0 && to <= size - room ? 0 : from - room : to > size - room ? to - (size - room) : 0;
    }
}
