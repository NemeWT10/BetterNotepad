using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>Lines as PowerPoint draws them: whole pixels wide on a screen, dashes that hold their caps, double and triple lines on open paths.</summary>
internal static class Strokes
{
    /// <summary>The line as it is drawn.</summary>
    /// <param name="pixels">Device pixels per point, 0 on paper.</param>
    public static LineLook AsShown(LineLook line, double pixels)
    {
        if (!line.Visible) return line;
        var width = Math.Max(line.Width, 0.25);
        if (pixels > 0) width = Math.Max(Math.Round(width * pixels, MidpointRounding.AwayFromZero), 1) / pixels;
        return Paint.EndsInDashes(line with { Width = width });
    }

    /// <summary>The pen for a line as it is shown.</summary>
    public static Pen? Pen(LineLook line, Rect box, Func<PictureFill, Rect, Brush?>? picture = null)
    {
        var pen = Paint.Pen(line, box, picture);
        // square ends are only at the ends of the whole line, its dashes are cut straight
        if (pen is null || line.Cap != LineCap.Square || line.Dash.Count == 0) return pen;
        pen = pen.Clone();
        pen.DashCap = PenLineCap.Flat;
        return pen.Frozen();
    }

    /// <summary>The path as separate runs of points, curves cut into short lines.</summary>
    public static List<List<Point>> Points(IReadOnlyList<PathStep> steps)
    {
        List<List<Point>> all = [];
        List<Point>? run = null;
        foreach (var s in steps)
            switch (s.Kind)
            {
                case 'M': all.Add(run = [new Point(s.X1, s.Y1)]); break;
                case 'L': Add(new Point(s.X1, s.Y1)); break;
                case 'C' when run is not null:
                {
                    Point a = run[^1], b = new(s.X1, s.Y1), c = new(s.X2, s.Y2), d = new(s.X3, s.Y3);
                    var n = (int)Math.Clamp(((b - a).Length + (c - b).Length + (d - c).Length) / 2, 8, 64);
                    for (var i = 1; i <= n; i++) Add(At(a, b, c, d, (double)i / n));
                    break;
                }
                case 'Z' when run is { Count: > 0 }: Add(run[0]); break;
            }
        return all;

        void Add(Point p)
        {
            if (run is not null && (p - run[^1]).Length > 1e-4) run.Add(p);
        }
    }

    private static Point At(Point a, Point b, Point c, Point d, double t)
    {
        var u = 1 - t;
        double k0 = u * u * u, k1 = 3 * u * u * t, k2 = 3 * u * t * t, k3 = t * t * t;
        return new Point(k0 * a.X + k1 * b.X + k2 * c.X + k3 * d.X, k0 * a.Y + k1 * b.Y + k2 * c.Y + k3 * d.Y);
    }

    /// <summary>Edges that are to lie between pixels, not across them; null when nothing can be won.</summary>
    /// <param name="reach">Half the line's width.</param>
    public static GuidelineSet? Guides(Rect box, double reach, double angle, double pixels)
    {
        if (pixels <= 0 || angle % 90 != 0 || !double.IsFinite(box.Width + box.Height)) return null;
        double[] x = reach > 0 ? [box.Left - reach, box.Left + reach, box.Right - reach, box.Right + reach] : [box.Left, box.Right], y = reach > 0 ? [box.Top - reach, box.Top + reach, box.Bottom - reach, box.Bottom + reach] : [box.Top, box.Bottom];
        return new GuidelineSet(x, y).Frozen();
    }

    /// <summary>A finished drawing with its lines as many whole pixels wide as they should be, upright and level ones between pixels: charts.</summary>
    public static DrawingGroup Crisp(DrawingGroup from, double pixels)
    {
        var g = new DrawingGroup { Transform = from.Transform, ClipGeometry = from.ClipGeometry, Opacity = from.Opacity, OpacityMask = from.OpacityMask };
        foreach (var d in from.Children)
            switch (d)
            {
                case DrawingGroup inner: g.Children.Add(Crisp(inner, pixels)); break;
                case GeometryDrawing { Geometry: { } shape } a:
                {
                    var pen = a.Pen;
                    if (pen is not null)
                    {
                        pen = pen.Clone();
                        pen.Thickness = Math.Max(Math.Round(pen.Thickness * pixels, MidpointRounding.AwayFromZero), 1) / pixels;
                        pen = pen.Frozen();
                    }
                    var line = new GeometryDrawing(a.Brush, pen, shape);
                    var box = shape.Bounds;
                    if (!box.IsEmpty && (shape is RectangleGeometry || shape is LineGeometry && (box.Width == 0 || box.Height == 0)) && Guides(box, pen is null ? 0 : pen.Thickness / 2, 0, pixels) is { } guides)
                    {
                        var held = new DrawingGroup { GuidelineSet = guides };
                        held.Children.Add(line);
                        g.Children.Add(held);
                    }
                    else g.Children.Add(line);
                    break;
                }
                default: g.Children.Add(d); break;
            }
        return g.Frozen();
    }

    /// <summary>Bands of a double or triple line, as shares of its width from its left side to the right.</summary>
    private static (double From, double To)[] Bands(string compound) => compound switch
    {
        "tri" => [(0, 1 / 6.0), (1 / 3.0, 2 / 3.0), (5 / 6.0, 1)], "thickThin" => [(0, 0.6), (0.8, 1)], "thinThick" => [(0, 0.2), (0.4, 1)], _ => [(0, 1 / 3.0), (2 / 3.0, 1)],
    };

    /// <summary>A double or triple line along open runs of points.</summary>
    public static void DrawCompound(DrawingContext dc, IEnumerable<List<Point>> runs, string compound, Pen pen)
    {
        var w = pen.Thickness;
        foreach (var points in runs)
        {
            if (points.Count < 2) continue;
            foreach (var (from, to) in Bands(compound))
            {
                var band = new StreamGeometry { FillRule = FillRule.Nonzero };
                using (var c = band.Open())
                {
                    c.BeginFigure(Beside(points, 0, (from - 0.5) * w), true, true);
                    for (var i = 1; i < points.Count; i++) c.LineTo(Beside(points, i, (from - 0.5) * w), false, false);
                    for (var i = points.Count - 1; i >= 0; i--) c.LineTo(Beside(points, i, (to - 0.5) * w), false, false);
                }
                dc.DrawGeometry(pen.Brush, null, band.Frozen());
            }
        }

        // to the right of the way the line goes, mitred at corners
        static Point Beside(List<Point> p, int i, double distance)
        {
            Vector a = i > 0 ? p[i] - p[i - 1] : p[1] - p[0], b = i < p.Count - 1 ? p[i + 1] - p[i] : a;
            a.Normalize();
            b.Normalize();
            var side = new Vector(-a.Y - b.Y, a.X + b.X);
            if (side.Length < 1e-6) side = new Vector(-a.Y, a.X);
            side.Normalize();
            var cos = Math.Max(side.X * -a.Y + side.Y * a.X, 0.25);
            return p[i] + side * (distance / cos);
        }
    }
}
