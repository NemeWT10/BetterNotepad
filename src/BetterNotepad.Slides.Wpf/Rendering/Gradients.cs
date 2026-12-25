using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>How PowerPoint runs from one color to the next.</summary>
internal static class Gradients
{
    private const int Steps = 24;

    /// <summary>The share of the second color along a gradient of two: the bell curve's sum between two deviations on either side of the middle.</summary>
    private static readonly double[] Curve = MakeCurve();

    private static double[] MakeCurve()
    {
        double low = Below(-2), high = Below(2);
        var c = new double[Steps + 1];
        for (var i = 0; i <= Steps; i++) c[i] = (Below((i / (double)Steps - 0.5) * 4) - low) / (high - low);
        return c;

        // the share of a normal distribution below z, by Simpson's rule
        static double Below(double z)
        {
            const int n = 200;
            double h = (z + 8) / n, sum = 0;
            for (var i = 0; i <= n; i++) sum += Math.Exp(-Math.Pow(-8 + i * h, 2) / 2) * (i == 0 || i == n ? 1 : i % 2 == 1 ? 4 : 2);
            return sum * h / 3 / Math.Sqrt(2 * Math.PI);
        }
    }

    /// <summary>
    /// A gradient of two solid colors starts and ends gently and mixes light, not numbers; with more colors, or see-through ones, it is
    /// straight. The former is written as many stops here, so that everything that draws gradients shows it.
    /// </summary>
    public static GradientFill AsShown(GradientFill g)
    {
        if (g.Stops is not [var (from, a), var (until, b)] || a.A < 255 || b.A < 255 || a == b || until <= from) return g;
        var stops = new (double, Rgba)[Steps + 1];
        for (var i = 0; i <= Steps; i++) stops[i] = (from + (until - from) * i / Steps, i == 0 ? a : i == Steps ? b : Mix(a, b, Curve[i]));
        return g with { Stops = stops };
    }

    private static Rgba Mix(Rgba a, Rgba b, double t)
    {
        return Rgba.From(One(a.R, b.R), One(a.G, b.G), One(a.B, b.B));

        double One(byte x, byte y)
        {
            var light = Light(x) * (1 - t) + Light(y) * t;
            return light <= 0.0031308 ? light * 12.92 : 1.055 * Math.Pow(light, 1 / 2.4) - 0.055;
        }

        static double Light(byte v) => v <= 10 ? v / 255.0 / 12.92 : Math.Pow((v / 255.0 + 0.055) / 1.055, 2.4);
    }

    /// <summary>
    /// Colors that run from a place to the circle around the box: along every ray the last color is reached where the ray leaves that circle,
    /// so off the middle they are closer together on the near side.
    /// </summary>
    public static Brush Round(GradientFill g, Rect box, PathShade shade)
    {
        var middle = new Point(box.X + box.Width / 2, box.Y + box.Height / 2);
        var radius = Math.Max(Math.Sqrt(box.Width * box.Width + box.Height * box.Height) / 2, 0.01);
        var from = new Point(box.X + (g.Focus.Left + g.Focus.Right) / 2 * box.Width, box.Y + (g.Focus.Top + g.Focus.Bottom) / 2 * box.Height) - middle;
        // a brush cannot start on the circle itself
        if (from.Length > radius * 0.985) from *= radius * 0.985 / from.Length;
        var stops = new GradientStopCollection(g.Stops.Select(s => new GradientStop(Paint.Shade(s.Color, shade).ToColor(), s.Position)));
        return new RadialGradientBrush(stops) { MappingMode = BrushMappingMode.Absolute, Center = middle, GradientOrigin = middle + from, RadiusX = radius, RadiusY = radius }.Frozen();
    }

    /// <summary>Colors that run along the shape's own outline: smaller and smaller copies of it around the place the colors start from.</summary>
    public static Brush Along(GradientFill g, Rect box, Geometry shape, PathShade shade)
    {
        const int rings = 96;
        double x = box.X + (g.Focus.Left + g.Focus.Right) / 2 * box.Width, y = box.Y + (g.Focus.Top + g.Focus.Bottom) / 2 * box.Height;
        var all = new DrawingGroup();
        // the outermost color also where the smoothing of the edge would show nothing
        all.Children.Add(new GeometryDrawing(Paint.Solid(Paint.Shade(At(g, 1), shade)), null, new RectangleGeometry(box)));
        for (var i = rings - 1; i >= 0; i--)
        {
            var size = (i + 1.0) / rings;
            var ring = shape.Clone();
            ring.Transform = new MatrixTransform((shape.Transform?.Value ?? Matrix.Identity) * new Matrix(size, 0, 0, size, x * (1 - size), y * (1 - size)));
            all.Children.Add(new GeometryDrawing(Paint.Solid(Paint.Shade(At(g, (i + 0.5) / rings), shade)), null, ring));
        }
        all.ClipGeometry = new RectangleGeometry(box);
        return new DrawingBrush(all) { Stretch = Stretch.Fill, Viewbox = box, ViewboxUnits = BrushMappingMode.Absolute, Viewport = box, ViewportUnits = BrushMappingMode.Absolute }.Frozen();
    }

    private static Rgba At(GradientFill g, double t)
    {
        var s = g.Stops;
        if (t <= s[0].Position) return s[0].Color;
        for (var i = 1; i < s.Count; i++)
        {
            if (t > s[i].Position) continue;
            var (a, b) = (s[i - 1].Color, s[i].Color);
            var k = (t - s[i - 1].Position) / Math.Max(s[i].Position - s[i - 1].Position, 1e-9);
            return Rgba.From(One(a.A, b.A), One(a.R, b.R), One(a.G, b.G), One(a.B, b.B));

            byte One(byte x, byte y) => (byte)Math.Round(x + (y - x) * k);
        }
        return s[^1].Color;
    }
}
