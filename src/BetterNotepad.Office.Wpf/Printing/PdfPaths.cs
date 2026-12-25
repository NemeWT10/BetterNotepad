using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>WPF geometry as PDF path operators: every curve kind becomes lines and cubic Béziers, transforms are applied to the points.</summary>
internal static class PdfPaths
{
    /// <summary>Writes the figures that are filled (<paramref name="stroke"/> false) or the segments that are stroked.</summary>
    public static bool Write(PdfStreamBuilder to, Geometry geometry, bool stroke)
    {
        if (geometry is RectangleGeometry { RadiusX: 0, RadiusY: 0 } r && (r.Transform is null || r.Transform.Value.IsIdentity))
        {
            if (r.Rect.IsEmpty) return false;
            to.Rect(r.Rect);
            return true;
        }
        var path = geometry as PathGeometry ?? PathGeometry.CreateFromGeometry(geometry);
        var m = path.Transform?.Value ?? Matrix.Identity;
        var any = false;
        foreach (var figure in path.Figures)
        {
            if (!stroke && !figure.IsFilled || figure.Segments.Count == 0) continue;
            any |= Figure(to, figure, m, stroke);
        }
        return any;
    }

    private static bool Figure(PdfStreamBuilder to, PathFigure figure, Matrix m, bool stroke)
    {
        var at = figure.StartPoint;
        var open = false; // whether the current point has been written
        var gaps = false;
        var any = false;

        void Start()
        {
            if (open) return;
            to.Op($"{P(m.Transform(at))} m");
            open = any = true;
        }
        void Line(Point p, bool on)
        {
            if (on)
            {
                Start();
                to.Op($"{P(m.Transform(p))} l");
            }
            else open = false;
            at = p;
        }
        void Curve(Point a, Point b, Point c, bool on)
        {
            if (on)
            {
                Start();
                to.Op($"{P(m.Transform(a))} {P(m.Transform(b))} {P(m.Transform(c))} c");
            }
            else open = false;
            at = c;
        }
        void Quad(Point control, Point end, bool on) => Curve(at + (control - at) * (2.0 / 3), end + (control - end) * (2.0 / 3), end, on);

        foreach (var segment in figure.Segments)
        {
            var on = !stroke || segment.IsStroked;
            gaps |= !on;
            switch (segment)
            {
                case LineSegment l: Line(l.Point, on); break;
                case PolyLineSegment l:
                    foreach (var p in l.Points) Line(p, on);
                    break;
                case BezierSegment b: Curve(b.Point1, b.Point2, b.Point3, on); break;
                case PolyBezierSegment b:
                    for (var i = 0; i + 2 < b.Points.Count; i += 3) Curve(b.Points[i], b.Points[i + 1], b.Points[i + 2], on);
                    break;
                case QuadraticBezierSegment q: Quad(q.Point1, q.Point2, on); break;
                case PolyQuadraticBezierSegment q:
                    for (var i = 0; i + 1 < q.Points.Count; i += 2) Quad(q.Points[i], q.Points[i + 1], on);
                    break;
                case ArcSegment a: Arc(at, a, on, Curve, Line); break;
            }
        }
        if (!figure.IsClosed) return any;
        if (!stroke) { if (any) to.Op("h"); }
        else if (!gaps && open) to.Op("h");
        else if (at != figure.StartPoint) Line(figure.StartPoint, true);
        return any;
    }

    /// <summary>An elliptical arc given by its end points (the SVG form) as cubic Béziers of at most a quarter turn.</summary>
    private static void Arc(Point from, ArcSegment arc, bool on, Action<Point, Point, Point, bool> curve, Action<Point, bool> line)
    {
        var to = arc.Point;
        double rx = Math.Abs(arc.Size.Width), ry = Math.Abs(arc.Size.Height);
        if (from == to) return;
        if (rx < 1e-9 || ry < 1e-9)
        {
            line(to, on);
            return;
        }
        var phi = arc.RotationAngle * Math.PI / 180;
        double cos = Math.Cos(phi), sin = Math.Sin(phi);
        double dx = (from.X - to.X) / 2, dy = (from.Y - to.Y) / 2;
        double x = cos * dx + sin * dy, y = -sin * dx + cos * dy;
        var scale = x * x / (rx * rx) + y * y / (ry * ry);
        if (scale > 1)
        {
            rx *= Math.Sqrt(scale);
            ry *= Math.Sqrt(scale);
        }
        var sweep = arc.SweepDirection == SweepDirection.Clockwise;
        var den = rx * rx * y * y + ry * ry * x * x;
        var k = Math.Sqrt(Math.Max(0, (rx * rx * ry * ry - den) / den)) * (arc.IsLargeArc != sweep ? 1 : -1);
        double cx = k * rx * y / ry, cy = -k * ry * x / rx;
        var centre = new Point(cos * cx - sin * cy + (from.X + to.X) / 2, sin * cx + cos * cy + (from.Y + to.Y) / 2);
        var start = Math.Atan2((y - cy) / ry, (x - cx) / rx);
        var delta = Math.Atan2((-y - cy) / ry, (-x - cx) / rx) - start;
        if (sweep && delta < 0) delta += 2 * Math.PI;
        else if (!sweep && delta > 0) delta -= 2 * Math.PI;

        var pieces = Math.Max(1, (int)Math.Ceiling(Math.Abs(delta) / (Math.PI / 2) - 1e-6));
        var step = delta / pieces;
        var h = 4.0 / 3 * Math.Tan(step / 4);
        Point At(double a) => new(centre.X + rx * Math.Cos(a) * cos - ry * Math.Sin(a) * sin, centre.Y + rx * Math.Cos(a) * sin + ry * Math.Sin(a) * cos);
        Vector Slope(double a) => new(-rx * Math.Sin(a) * cos - ry * Math.Cos(a) * sin, -rx * Math.Sin(a) * sin + ry * Math.Cos(a) * cos);
        for (var i = 0; i < pieces; i++)
        {
            double a = start + i * step, b = a + step;
            var end = i == pieces - 1 ? to : At(b);
            curve(At(a) + Slope(a) * h, end - Slope(b) * h, end, on);
        }
    }

    private static string P(Point p) => PdfFile.N(p.X) + " " + PdfFile.N(p.Y);
}
