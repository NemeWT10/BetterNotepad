using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// A shape turned in space or made thick (a:scene3d camera, a:sp3d extrusion): its face is moved as a plane, its sides are shaded areas.
/// Simple, but in the right place: angles and distances are those of PowerPoint's cameras.
/// </summary>
internal sealed class Stage
{
    /// <summary>Latitude, longitude and revolution of the ready-made cameras, in degrees.</summary>
    private static readonly Dictionary<string, (double Lat, double Lon, double Rev)> Cameras = new(StringComparer.Ordinal)
    {
        ["isometricBottomDown"] = (35.4, 314.7, 299.8), ["isometricBottomUp"] = (35.4, 45.3, 60.2), ["isometricLeftDown"] = (35, 45, 0), ["isometricLeftUp"] = (325, 45, 0), ["isometricRightDown"] = (325, 315, 0), ["isometricRightUp"] = (35, 315, 0),
        ["isometricTopDown"] = (324.6, 45.3, 299.8), ["isometricTopUp"] = (324.6, 314.7, 60.2), ["isometricOffAxis1Left"] = (18, 64, 0), ["isometricOffAxis1Right"] = (18, 334, 0), ["isometricOffAxis1Top"] = (301.3, 306.5, 57.6),
        ["isometricOffAxis2Left"] = (18, 26, 0), ["isometricOffAxis2Right"] = (18, 296, 0), ["isometricOffAxis2Top"] = (301.3, 53.5, 302.4), ["isometricOffAxis3Bottom"] = (58.7, 306.5, 302.4), ["isometricOffAxis3Left"] = (342, 64, 0),
        ["isometricOffAxis3Right"] = (342, 334, 0), ["isometricOffAxis4Bottom"] = (58.7, 53.5, 57.6), ["isometricOffAxis4Left"] = (342, 26, 0), ["isometricOffAxis4Right"] = (342, 296, 0), ["perspectiveAbove"] = (340, 0, 0),
        ["perspectiveAboveLeftFacing"] = (39.3, 14.3, 341.1), ["perspectiveAboveRightFacing"] = (39.3, 345.7, 18.9), ["perspectiveBelow"] = (20, 0, 0), ["perspectiveContrastingLeftFacing"] = (10.4, 43.9, 356.4),
        ["perspectiveContrastingRightFacing"] = (10.4, 316.1, 3.6), ["perspectiveHeroicExtremeLeftFacing"] = (8.1, 34.5, 357.1), ["perspectiveHeroicExtremeRightFacing"] = (8.1, 325.5, 2.9), ["perspectiveHeroicLeftFacing"] = (349, 14.3, 2.6),
        ["perspectiveHeroicRightFacing"] = (349, 345.7, 357.4), ["perspectiveLeft"] = (0, 20, 0), ["perspectiveRight"] = (0, 340, 0), ["perspectiveRelaxed"] = (309.6, 0, 0), ["perspectiveRelaxedModerately"] = (324.8, 0, 0),
    };

    // how the axes of the shape (right, down, into the screen) lie for the viewer
    private readonly double[,] _m;
    /// <summary>From the eye to the page; infinite = no perspective.</summary>
    private readonly double _distance;
    /// <summary>Where the back lies for a point of depth in the cameras that only push it aside.</summary>
    private readonly Vector _push;
    private readonly double _depth, _lift;
    private readonly Rgba? _side;

    private Stage(double[,] m, double distance, Vector push, double depth, double lift, Rgba? side) => (_m, _distance, _push, _depth, _lift, _side) = (m, distance, push, depth, lift, side);

    /// <param name="page">The width of the page: the eye stands so far away that all of it is in sight.</param>
    /// <returns>Null when the shape lies flat on the page.</returns>
    public static Stage? Read(XElem? scene, XElem? shape, Theme theme, Rgba? placeholder, double page)
    {
        var camera = scene?.Child("a:camera");
        var name = camera?["prst"] ?? "orthographicFront";
        var (lat, lon, rev) = camera?.Child("a:rot") is { } r ? ((r.Double("lat") ?? 0) / 60000, (r.Double("lon") ?? 0) / 60000, (r.Double("rev") ?? 0) / 60000) : Cameras.GetValueOrDefault(name);
        var depth = Math.Max((shape?.Double("extrusionH") ?? 0) / Units.EmuPerPoint, 0);
        var perspective = name.Contains("erspective", StringComparison.Ordinal);
        var lift = perspective ? (shape?.Double("z") ?? 0) / Units.EmuPerPoint : 0;
        Vector push = default;
        if (name.Contains("blique", StringComparison.Ordinal))
        {
            const double share = 0.207;
            push = new Vector(name.EndsWith("Left", StringComparison.Ordinal) ? -share : name.EndsWith("Right", StringComparison.Ordinal) ? share : 0, name.Contains("Top", StringComparison.Ordinal) ? -share : name.Contains("Bottom", StringComparison.Ordinal) ? share : 0);
            (lat, lon, rev) = (0, 0, 0);
        }
        if (lat % 360 == 0 && lon % 360 == 0 && rev % 360 == 0 && lift == 0 && (push == default || depth == 0) && (!perspective || depth == 0)) return null;
        var fov = Math.Clamp((camera?.Double("fov") ?? 2700000) / 60000, 1, 170);
        var side = theme.ColorIn(shape?.Child("a:extrusionClr"), placeholder);
        return new Stage(Turn(lat, lon, rev), perspective ? page / 2 / Math.Tan(fov / 2 * Math.PI / 180) : double.PositiveInfinity, push, depth, lift, side);
    }

    /// <summary>First around the upright axis, then around the level one, then in the plane.</summary>
    private static double[,] Turn(double lat, double lon, double rev)
    {
        const double k = Math.PI / 180;
        double sa = Math.Sin(lat * k), ca = Math.Cos(lat * k), so = Math.Sin(lon * k), co = Math.Cos(lon * k), sr = Math.Sin(-rev * k), cr = Math.Cos(-rev * k);
        double[,] y = { { co, 0, so }, { 0, 1, 0 }, { -so, 0, co } }, x = { { 1, 0, 0 }, { 0, ca, -sa }, { 0, sa, ca } }, z = { { cr, -sr, 0 }, { sr, cr, 0 }, { 0, 0, 1 } };
        return Times(z, Times(x, y));

        static double[,] Times(double[,] a, double[,] b)
        {
            var r = new double[3, 3];
            for (var i = 0; i < 3; i++)
                for (var j = 0; j < 3; j++) r[i, j] = a[i, 0] * b[0, j] + a[i, 1] * b[1, j] + a[i, 2] * b[2, j];
            return r;
        }
    }

    /// <summary>The face can be drawn through a plain matrix.</summary>
    public bool IsFlat => double.IsInfinity(_distance);

    public bool HasSides => _depth > 0.1;

    /// <summary>Where the face's points go, without perspective; the same box before and after.</summary>
    public Matrix Face(Size size)
    {
        var m = new Matrix(_m[0, 0], _m[1, 0], _m[0, 1], _m[1, 1], 0, 0);
        // seen from the edge nothing is left of it, but a matrix must stay usable
        if (Math.Abs(m.Determinant) < 0.001) m = new Matrix(m.M11 == 0 ? 0.03 : m.M11, m.M12, m.M21, m.M22 == 0 ? 0.03 : m.M22, 0, 0);
        m.Translate(size.Width / 2, size.Height / 2);
        m.TranslatePrepend(-size.Width / 2, -size.Height / 2);
        return m;
    }

    private Point Map(Point p, Size size, double depth)
    {
        double x = p.X - size.Width / 2, y = p.Y - size.Height / 2, z = depth - _lift;
        double px = _m[0, 0] * x + _m[0, 1] * y + _m[0, 2] * z + _push.X * depth, py = _m[1, 0] * x + _m[1, 1] * y + _m[1, 2] * z + _push.Y * depth;
        if (!IsFlat)
        {
            var k = _distance / Math.Max(_distance + _m[2, 0] * x + _m[2, 1] * y + _m[2, 2] * z, _distance * 0.1);
            (px, py) = (px * k, py * k);
        }
        return new Point(px + size.Width / 2, py + size.Height / 2);
    }

    private Geometry Map(Geometry g, Size size, Matrix to)
    {
        var flat = g.GetFlattenedPathGeometry(0.05, ToleranceType.Absolute);
        if (flat.Transform is { } own) to = own.Value * to;
        var result = new StreamGeometry { FillRule = flat.FillRule };
        using (var c = result.Open())
            foreach (var f in flat.Figures)
            {
                // a straight line stays one, so its ends are enough
                c.BeginFigure(Map(to.Transform(f.StartPoint), size, 0), f.IsFilled, f.IsClosed);
                foreach (var s in f.Segments)
                    if (s is PolyLineSegment p) c.PolyLineTo([.. p.Points.Select(q => Map(to.Transform(q), size, 0))], true, false);
                    else if (s is LineSegment l) c.LineTo(Map(to.Transform(l.Point), size, 0), true, false);
            }
        return result.Frozen();
    }

    /// <summary>The face as seen in perspective: every area and letter with its corners in their place.</summary>
    public System.Windows.Media.Drawing Seen(DrawingGroup face, Size size)
    {
        var plane = Face(size);
        var all = new DrawingGroup();
        Add(face, all, Matrix.Identity);
        return all.Frozen();

        void Add(DrawingGroup from, DrawingGroup into, Matrix to)
        {
            if (from.Transform is { } t) to = t.Value * to;
            var target = into;
            if (from.Opacity < 1 || from.ClipGeometry is not null)
            {
                target = new DrawingGroup { Opacity = from.Opacity, ClipGeometry = from.ClipGeometry is { } clip ? Map(clip, size, to) : null };
                into.Children.Add(target);
            }
            foreach (var d in from.Children)
                switch (d)
                {
                    case DrawingGroup inner: Add(inner, target, to); break;
                    case GlyphRunDrawing { GlyphRun: { } run } text: target.Children.Add(new GeometryDrawing(Moved(text.ForegroundBrush, to), null, Map(run.BuildGeometry(), size, to))); break;
                    case ImageDrawing i: target.Children.Add(new GeometryDrawing(Moved(new ImageBrush(i.ImageSource) { Stretch = Stretch.Fill, Viewport = i.Rect, ViewportUnits = BrushMappingMode.Absolute }, to), null, Map(new RectangleGeometry(i.Rect), size, to))); break;
                    case GeometryDrawing g:
                        if (g.Brush is not null) target.Children.Add(new GeometryDrawing(Moved(g.Brush, to), null, Map(g.Geometry, size, to)));
                        if (g.Pen is { Brush: not null } pen) target.Children.Add(new GeometryDrawing(Moved(pen.Brush, to), null, Map(g.Geometry.GetWidenedPathGeometry(pen, 0.05, ToleranceType.Absolute), size, to)));
                        break;
                }
        }

        Brush? Moved(Brush? brush, Matrix to)
        {
            if (brush is null or SolidColorBrush) return brush;
            var b = brush.Clone();
            b.Transform = new MatrixTransform((brush.Transform?.Value ?? Matrix.Identity) * to * plane);
            return b.Frozen();
        }
    }

    /// <summary>The sides that can be seen, those farther away first.</summary>
    /// <param name="shapes">The outlines of what is thick.</param>
    /// <param name="own">The color of the face before light falls on it.</param>
    public void DrawSides(DrawingContext dc, IEnumerable<Geometry> shapes, Rgba own, Lights lights, Size size)
    {
        var color = _side ?? own;
        var sides = new List<(double Far, Brush Brush, Geometry Side)>();
        foreach (var g in shapes)
        {
            var flat = g.GetFlattenedPathGeometry(0.1, ToleranceType.Absolute);
            foreach (var f in flat.Figures)
            {
                var points = new List<Point> { f.StartPoint };
                foreach (var s in f.Segments)
                    foreach (var p in s switch { PolyLineSegment poly => poly.Points, LineSegment l => [l.Point], _ => new PointCollection() })
                        if ((p - points[^1]).Length > 0.05) points.Add(p);
                if (points.Count < 2) continue;
                points.Add(points[0]);
                double way = 0;
                for (var i = 0; i + 1 < points.Count; i++)
                {
                    Point a = points[i], b = points[i + 1];
                    var normal = new Vector(b.Y - a.Y, a.X - b.X);
                    if (normal.Length < 0.05) continue;
                    normal.Normalize();
                    var middle = a + (b - a) / 2;
                    // which side is outside is the same all along a figure
                    if (way == 0) way = flat.FillContains(middle + normal * 0.4, 0.01, ToleranceType.Absolute) ? -1 : 1;
                    normal *= way;
                    Point a0 = Map(a, size, 0), b0 = Map(b, size, 0), a1 = Map(a, size, _depth), b1 = Map(b, size, _depth), m0 = Map(middle, size, 0);
                    var back = Map(middle, size, _depth) - m0;
                    var outside = Map(middle + normal, size, 0) - m0;
                    if (outside.X * back.X + outside.Y * back.Y <= 1e-6) continue;
                    var area = new StreamGeometry();
                    using (var c = area.Open())
                    {
                        c.BeginFigure(a0, true, true);
                        c.PolyLineTo([b0, b1, a1], false, false);
                    }
                    sides.Add((m0.X * back.X + m0.Y * back.Y, Paint.Solid(lights.Lit(color, normal.X, normal.Y, 0, Viewer)), area.Frozen()));
                }
            }
        }
        // a hair of the same color closes the seams between the pieces of a curve
        foreach (var (_, brush, side) in sides.OrderByDescending(static s => s.Far)) dc.DrawGeometry(brush, new Pen(brush, 0.3) { LineJoin = PenLineJoin.Bevel }.Frozen(), side);
    }

    /// <summary>Where the viewer is, seen from the shape: right, down, and out of its face.</summary>
    public (double Right, double Down, double Out) Viewer => (-_m[2, 0], -_m[2, 1], _m[2, 2]);

    /// <summary>All the room the shape takes, sides included.</summary>
    public Rect Extent(Rect box, Size size)
    {
        var all = Rect.Empty;
        foreach (var p in new[] { box.TopLeft, box.TopRight, box.BottomRight, box.BottomLeft })
        {
            all.Union(Map(p, size, 0));
            all.Union(Map(p, size, _depth));
        }
        return all;
    }

    /// <summary>The way from the face to the back in small steps: the outline swept along it is what throws a shadow.</summary>
    public IEnumerable<Matrix> Copies(Size size)
    {
        if (!HasSides) yield break;
        var face = Face(size);
        var middle = new Point(size.Width / 2, size.Height / 2);
        var back = Map(middle, size, _depth) - Map(middle, size, 0);
        var n = (int)Math.Clamp(back.Length / 2, 1, 24);
        for (var i = 1; i <= n; i++) yield return face * new Matrix(1, 0, 0, 1, back.X * i / n, back.Y * i / n);
    }
}
