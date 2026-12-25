using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>Office fills, lines and outlines as frozen WPF brushes, pens and geometries. All measures in points.</summary>
internal static class Paint
{
    public static Color ToColor(this Rgba c) => Color.FromArgb(c.A, c.R, c.G, c.B);

    public static Brush Solid(Rgba c)
    {
        var b = new SolidColorBrush(c.ToColor());
        b.Freeze();
        return b;
    }

    public static T Frozen<T>(this T f) where T : Freezable
    {
        if (f.CanFreeze) f.Freeze();
        return f;
    }

    // ───────────── fills ─────────────

    /// <param name="bounds">The box a gradient or picture stretches over.</param>
    /// <param name="picture">Gives the bitmap of a picture fill (null while it loads).</param>
    public static Brush? Brush(Fill fill, Rect bounds, PathShade shade = PathShade.Normal, Func<PictureFill, Rect, Brush?>? picture = null)
    {
        switch (fill)
        {
            case SolidFill s: return Solid(Shade(s.Color, shade));
            case GradientFill g: return Gradient(g, bounds, shade);
            case PatternFill p: return Patterns.Brush(p.Name, Shade(p.Foreground, shade), Shade(p.Background, shade), bounds.IsEmpty ? default : bounds.TopLeft);
            case PictureFill p: return picture?.Invoke(p, bounds);
            default: return null;
        }
    }

    /// <summary>The lighter and darker faces of shapes such as the cube.</summary>
    public static Rgba Shade(Rgba c, PathShade shade)
    {
        return shade switch
        {
            PathShade.Darken => Mix(0, 0.4), PathShade.DarkenLess => Mix(0, 0.2), PathShade.Lighten => Mix(255, 0.4), PathShade.LightenLess => Mix(255, 0.2), _ => c,
        };

        Rgba Mix(byte to, double part) => Rgba.From(c.A, One(c.R, to, part), One(c.G, to, part), One(c.B, to, part));

        static byte One(byte v, byte to, double part) => (byte)Math.Round(v + (to - v) * part);
    }

    private static Brush Gradient(GradientFill g, Rect b, PathShade shade)
    {
        var stops = new GradientStopCollection(g.Stops.Select(s => new GradientStop(Shade(s.Color, shade).ToColor(), s.Position)));
        if (g.Kind == GradientKind.Linear)
        {
            double a = g.Angle * Math.PI / 180, dx = Math.Cos(a), dy = Math.Sin(a);
            if (g.Scaled)
            {
                // the bands are stretched with the box (at 45 degrees they run along its diagonal), so the direction across them turns
                (dx, dy) = (dx * b.Height, dy * b.Width);
                var length = Math.Sqrt(dx * dx + dy * dy);
                if (length > 0) (dx, dy) = (dx / length, dy / length);
            }
            var half = (Math.Abs(b.Width * dx) + Math.Abs(b.Height * dy)) / 2;
            double cx = b.X + b.Width / 2, cy = b.Y + b.Height / 2;
            return new LinearGradientBrush(stops, new Point(cx - dx * half, cy - dy * half), new Point(cx + dx * half, cy + dy * half)) { MappingMode = BrushMappingMode.Absolute }.Frozen();
        }
        double fx = (g.Focus.Left + g.Focus.Right) / 2, fy = (g.Focus.Top + g.Focus.Bottom) / 2;
        if (g.Kind == GradientKind.Circle)
        {
            // a true circle also in a flat box; the last color is reached at the farthest corner
            double rx = Math.Max(Math.Abs(fx), Math.Abs(1 - fx)) * b.Width, ry = Math.Max(Math.Abs(fy), Math.Abs(1 - fy)) * b.Height, r = Math.Max(Math.Sqrt(rx * rx + ry * ry), 0.01);
            var middle = new Point(b.X + fx * b.Width, b.Y + fy * b.Height);
            return new RadialGradientBrush(stops) { MappingMode = BrushMappingMode.Absolute, Center = middle, GradientOrigin = middle, RadiusX = r, RadiusY = r }.Frozen();
        }
        // a pyramid: four wedges that meet at the focus. Each lies over the ones before, which reach under its edges, so no seams show
        var group = new DrawingGroup();
        Point c = new(Math.Clamp(fx, 0, 1), Math.Clamp(fy, 0, 1)), tl = new(0, 0), tr = new(1, 0), br = new(1, 1), bl = new(0, 1), low = new(c.X, 1);
        Wedge(new Point(c.X, 0), tl, tr, br, bl);
        Wedge(new Point(1, c.Y), c, tr, br, low);
        Wedge(new Point(0, c.Y), c, low, bl, tl);
        Wedge(low, c, br, bl);
        group.ClipGeometry = new RectangleGeometry(new Rect(0, 0, 1, 1));
        return new DrawingBrush(group) { Stretch = Stretch.Fill, Viewbox = new Rect(0, 0, 1, 1), ViewboxUnits = BrushMappingMode.Absolute }.Frozen();

        void Wedge(Point end, params ReadOnlySpan<Point> corners)
        {
            if ((end - c).Length < 1e-6) return; // the focus lies on this side
            var wedge = new StreamGeometry();
            using (var ctx = wedge.Open())
            {
                ctx.BeginFigure(corners[0], true, true);
                foreach (var p in corners[1..]) ctx.LineTo(p, false, false);
            }
            group.Children.Add(new GeometryDrawing(new LinearGradientBrush(stops, c, end) { MappingMode = BrushMappingMode.Absolute }, null, wedge));
        }
    }

    // ───────────── lines ─────────────

    public static Pen? Pen(LineLook line, Rect bounds, Func<PictureFill, Rect, Brush?>? picture = null)
    {
        if (!line.Visible || Brush(line.Fill, bounds, PathShade.Normal, picture) is not { } brush) return null;
        var width = Math.Max(line.Width, 0.25); // Office's "0" is the thinnest visible line
        var cap = line.Cap switch { LineCap.Round => PenLineCap.Round, LineCap.Square => PenLineCap.Square, _ => PenLineCap.Flat };
        var pen = new Pen(brush, width)
        {
            StartLineCap = cap, EndLineCap = cap, DashCap = cap,
            LineJoin = line.Join switch { LineJoin.Miter => PenLineJoin.Miter, LineJoin.Bevel => PenLineJoin.Bevel, _ => PenLineJoin.Round },
            MiterLimit = 8,
        };
        if (line.Dash.Count > 0) pen.DashStyle = new DashStyle(line.Dash, 0);
        return pen.Frozen();
    }

    /// <summary>Round ends are part of a dash in Office: with them it is as long as without. A pen here adds them, so the dash itself gets shorter.</summary>
    public static LineLook EndsInDashes(LineLook line) =>
        line.Dash.Count == 0 || line.Cap != LineCap.Round ? line : line with { Dash = [.. line.Dash.Select(static (d, i) => i % 2 == 0 ? Math.Max(d - 1, 0) : d + 1)] };

    /// <summary>The half width of the space an outline takes outside its path.</summary>
    public static double Reach(LineLook line) => line.Visible ? Math.Max(line.Width, 0.25) / 2 : 0;

    // ───────────── geometry ─────────────

    /// <param name="corners">Curves that meet at an angle get the line's corner there instead of a round one.</param>
    public static Geometry ToGeometry(this OutlinePath path, bool corners = false) => ToGeometry(path.Steps, path.Shade != PathShade.None, corners);

    public static Geometry ToGeometry(IReadOnlyList<PathStep> steps, bool filled, bool corners = false)
    {
        var g = new StreamGeometry { FillRule = FillRule.EvenOdd };
        using (var c = g.Open())
        {
            var open = false;
            Point start = default;
            for (var i = 0; i < steps.Count; i++)
            {
                var s = steps[i];
                switch (s.Kind)
                {
                    case 'M':
                        start = new Point(s.X1, s.Y1);
                        open = false;
                        break;
                    case 'L': Begin(i); c.LineTo(new Point(s.X1, s.Y1), true, false); break;
                    case 'C': Begin(i); c.BezierTo(new Point(s.X1, s.Y1), new Point(s.X2, s.Y2), new Point(s.X3, s.Y3), true, !corners || !IsCorner(i)); break;
                    case 'Z': open = false; break; // the pen goes back to the start
                }
            }

            // the way out of this curve is not the way into the next step
            bool IsCorner(int at)
            {
                if (at + 1 >= steps.Count || steps[at + 1].Kind is not ('L' or 'C')) return false;
                PathStep s = steps[at], next = steps[at + 1];
                Vector a = new(s.X3 - s.X2, s.Y3 - s.Y2), b = new(next.X1 - s.X3, next.Y1 - s.Y3);
                return a.Length > 1e-6 && b.Length > 1e-6 && Math.Abs(Vector.AngleBetween(a, b)) > 5;
            }

            void Begin(int at)
            {
                if (open) return;
                open = true;
                var closed = false;
                for (var k = at; k < steps.Count && steps[k].Kind != 'M'; k++)
                    if (steps[k].Kind == 'Z') { closed = true; break; }
                c.BeginFigure(start, filled, closed);
            }
        }
        return g.Frozen();
    }

    /// <summary>Double and triple lines: the wide line minus the gaps.</summary>
    public static void DrawCompound(DrawingContext dc, Geometry geometry, string compound, Pen pen)
    {
        var w = pen.Thickness;
        var all = Wide(w);
        var result = compound switch
        {
            "tri" => Geometry.Combine(Minus(all, Wide(w * 0.66)), Wide(w * 0.33), GeometryCombineMode.Union, null),
            // 60 : 20 : 20 from the outside, or the other way round
            "thickThin" => Minus(all, Minus(Minus(geometry, Wide(w * 0.2)), Minus(geometry, Wide(w * 0.6)))),
            "thinThick" => Minus(all, Minus(Geometry.Combine(geometry, Wide(w * 0.6), GeometryCombineMode.Union, null), Geometry.Combine(geometry, Wide(w * 0.2), GeometryCombineMode.Union, null))),
            _ => Minus(all, Wide(w / 3)),
        };
        dc.DrawGeometry(pen.Brush, null, result.Frozen());

        static Geometry Minus(Geometry a, Geometry b) => Geometry.Combine(a, b, GeometryCombineMode.Exclude, null);

        Geometry Wide(double width) => geometry.GetWidenedPathGeometry(new Pen(Brushes.Black, width) { LineJoin = pen.LineJoin }, 0.02, ToleranceType.Absolute);
    }

    // ───────────── arrow heads ─────────────

    /// <summary>Draws an open path with its arrow heads; the line ends inside a head so that its tip stays sharp.</summary>
    /// <param name="slide">Open heads as PowerPoint draws them: a little longer, their tip exactly at the end of the line.</param>
    public static void DrawWithHeads(DrawingContext dc, IReadOnlyList<PathStep> steps, LineLook line, Pen pen, bool slide = false)
    {
        var list = steps.ToList();
        var filled = pen.Brush;
        if (line.Head.Kind != ArrowKind.None && list.Count > 1) HeadAt(dc, list, true, line.Head, pen, filled, slide);
        if (line.Tail.Kind != ArrowKind.None && list.Count > 1) HeadAt(dc, list, false, line.Tail, pen, filled, slide);
        dc.DrawGeometry(null, pen, ToGeometry(list, false, slide));
    }

    private static void HeadAt(DrawingContext dc, List<PathStep> steps, bool first, ArrowHead head, Pen pen, Brush brush, bool slide)
    {
        var at = first ? 0 : steps.Count - 1;
        if (steps[at].Kind == 'Z') return;
        var (ex, ey) = steps[at].End;
        if (slide && steps[first ? 1 : at].Kind == 'C')
        {
            CurvedHead(dc, steps, first, head, pen, brush);
            return;
        }
        // the direction from the neighbouring point (control points count) towards the end
        var (nx, ny) = first ? (steps[1].X1, steps[1].Y1) : steps[at].Kind == 'C' ? (steps[at].X2, steps[at].Y2) : steps[at - 1].End;
        if (nx == ex && ny == ey) (nx, ny) = first ? steps[1].End : steps[at - 1].End;
        var d = new Vector(ex - nx, ey - ny);
        if (d.Length < 1e-6) return;
        var free = d.Length;
        d.Normalize();

        var unit = Math.Max(pen.Thickness, 2);
        var open = head.Kind == ArrowKind.Open;
        double length = Size(head.Length) * unit, width = Size(head.Width) * unit;
        if (open && slide) (length, width) = (head.Length switch { 0 => 3, 2 => 5.5, _ => 4 } * unit, head.Width switch { 0 => 2.6, 2 => 5.2, _ => 3.6 } * unit);
        var side = new Vector(-d.Y, d.X) * (width / 2);
        var tip = new Point(ex, ey);
        var back = tip - d * length;
        double cut = 0;
        switch (head.Kind)
        {
            case ArrowKind.Triangle: Polygon(tip, back + side, back - side); cut = length * 0.9; break;
            case ArrowKind.Stealth: Polygon(tip, back + side, tip - d * (length * 0.6), back - side); cut = length * 0.55; break;
            case ArrowKind.Diamond: Polygon(tip + d * (length / 2), tip + side, tip - d * (length / 2), tip - side); break;
            case ArrowKind.Oval:
            {
                dc.PushTransform(new MatrixTransform(d.X, d.Y, -d.Y, d.X, ex, ey).Frozen());
                dc.DrawEllipse(brush, null, default, length / 2, width / 2);
                dc.Pop();
                break;
            }
            case ArrowKind.Open:
            {
                // the tip of a mitred angle reaches further than its corner
                var reach = pen.Thickness * Math.Sqrt(length * length + width * width / 4) / Math.Max(width, 0.1);
                // the angle depends on where the corner is, and the other way round
                for (var i = 0; slide && i < 6; i++) reach = pen.Thickness / 2 / Math.Sin(Math.Atan2(width / 2, Math.Max(length - reach, 0.01)));
                var corner = tip - d * Math.Min(reach, length);
                var g = new StreamGeometry();
                using (var c = g.Open()) { c.BeginFigure(back + side, false, false); c.LineTo(corner, true, false); c.LineTo(back - side, true, false); }
                dc.DrawGeometry(null, new Pen(brush, pen.Thickness) { LineJoin = PenLineJoin.Miter, StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round }.Frozen(), g.Frozen());
                cut = Math.Min(reach, length);
                break;
            }
        }
        cut = Math.Min(cut, free * 0.95);
        if (cut <= 0) return;
        var p = tip - d * cut;
        var s = steps[at];
        steps[at] = s.Kind == 'C' ? s with { X3 = p.X, Y3 = p.Y } : s with { X1 = p.X, Y1 = p.Y };

        double Size(int s) => (s switch { 0 => 2, 2 => 5, _ => 3 }) + (open ? 0.5 : 0);

        void Polygon(params ReadOnlySpan<Point> pts)
        {
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(pts[0], true, true);
                foreach (var q in pts[1..]) c.LineTo(q, true, false);
            }
            dc.DrawGeometry(brush, null, g.Frozen());
        }
    }

    /// <summary>A head at the end of a curve looks back to where the curve is a head's length before its end; from there on the head stands for it.</summary>
    private static void CurvedHead(DrawingContext dc, List<PathStep> steps, bool first, ArrowHead head, Pen pen, Brush brush)
    {
        var at = first ? 1 : steps.Count - 1;
        var c = steps[at];
        var (sx, sy) = steps[at - 1].End;
        // from the tip backwards
        Point p0 = first ? new Point(sx, sy) : new Point(c.X3, c.Y3), p1 = first ? new Point(c.X1, c.Y1) : new Point(c.X2, c.Y2), p2 = first ? new Point(c.X2, c.Y2) : new Point(c.X1, c.Y1), p3 = first ? new Point(c.X3, c.Y3) : new Point(sx, sy);
        var length = (head.Kind == ArrowKind.Open ? head.Length switch { 0 => 3, 2 => 5.5, _ => 4 } : head.Length switch { 0 => 2, 2 => 5, _ => 3 }) * Math.Max(pen.Thickness, 2);
        double t = 1, low = 0, high = 1;
        if ((p3 - p0).Length > length)
        {
            for (var i = 0; i < 30; i++)
            {
                t = (low + high) / 2;
                if ((At(t) - p0).Length < length) low = t;
                else high = t;
            }
        }
        var back = At(t);
        if ((back - p0).Length < 1e-6) return;
        // the head itself: at the end of a straight line from there
        List<PathStep> straight = [new('M', back.X, back.Y), new('L', p0.X, p0.Y)];
        HeadAt(dc, straight, false, head, pen, brush, true);
        if (head.Kind is ArrowKind.Diamond or ArrowKind.Oval) return;
        // the rest of the curve, its end moved into the head
        Point b = Mix(p1, p2, t), d = Mix(p2, p3, t), f = Mix(b, d, t);
        var end = new Point(straight[^1].X1, straight[^1].Y1);
        var into = new PathStep('L', end.X, end.Y);
        var rest = first ? new PathStep('C', f.X, f.Y, d.X, d.Y, p3.X, p3.Y) : new PathStep('C', d.X, d.Y, f.X, f.Y, back.X, back.Y);
        if (first)
        {
            steps[0] = new PathStep('M', end.X, end.Y);
            steps[1] = rest;
            steps.Insert(1, new PathStep('L', back.X, back.Y));
        }
        else
        {
            steps[at] = rest;
            steps.Add(into);
        }

        Point At(double t) => Mix(Mix(Mix(p0, p1, t), Mix(p1, p2, t), t), Mix(Mix(p1, p2, t), Mix(p2, p3, t), t), t);

        static Point Mix(Point a, Point b, double t) => a + (b - a) * t;
    }

    // ───────────── shadow ─────────────

    /// <summary>A soft shadow made of a few translucent layers of growing size: no bitmap, sharp at every zoom.</summary>
    public static void DrawShadow(DrawingContext dc, Geometry shape, ShadowLook s, Rect box, double shapeRotation)
    {
        var a = (s.Angle - shapeRotation) * Math.PI / 180;
        var m = new Matrix(s.ScaleX, 0, 0, s.ScaleY, 0, 0);
        m.OffsetX = box.X + box.Width / 2 * (1 - s.ScaleX) + s.Distance * Math.Cos(a);
        m.OffsetY = box.Y + box.Height / 2 * (1 - s.ScaleY) + s.Distance * Math.Sin(a);
        dc.PushTransform(new MatrixTransform(m).Frozen());
        if (s.Blur < 0.4) dc.DrawGeometry(Solid(s.Color), null, shape);
        else
        {
            // the edge fades like a normal distribution with a deviation of a third of the blur
            var layers = (int)Math.Clamp(s.Blur + 6, 8, 18);
            const double reach = 0.75, deviation = 0.32;
            var target = s.Color.A / 255.0;
            double done = 0;
            for (var i = 0; i < layers; i++)
            {
                // from the widest, faintest layer to the innermost
                var offset = s.Blur * reach * (1 - 2 * (i + 0.5) / layers);
                var goal = target * (i == layers - 1 ? 1 : Below(-offset / (s.Blur * deviation)));
                var alpha = (goal - done) / Math.Max(1 - done, 1e-6);
                done = goal;
                var g = shape;
                if (Math.Abs(offset) > 0.05)
                {
                    var edge = shape.GetWidenedPathGeometry(new Pen(Brushes.Black, Math.Abs(offset) * 2) { LineJoin = PenLineJoin.Round }, 0.1, ToleranceType.Absolute);
                    g = Geometry.Combine(shape, edge, offset > 0 ? GeometryCombineMode.Union : GeometryCombineMode.Exclude, null, 0.1, ToleranceType.Absolute).Frozen();
                }
                dc.DrawGeometry(Solid(Rgba.From((byte)Math.Round(255 * Math.Clamp(alpha, 0, 1)), s.Color.R, s.Color.G, s.Color.B)), null, g);
            }
        }
        dc.Pop();

        // the share of a normal distribution below z
        static double Below(double z) => 1 / (1 + Math.Exp(-1.5976 * z - 0.070565 * z * z * z));
    }

    // ───────────── placeholder ─────────────

    private static readonly Brush PlaceholderFill = Solid(new Rgba(0xFFF4F4F4)), PlaceholderText = Solid(new Rgba(0xFF6E6E6E));
    private static readonly Pen PlaceholderPen = new Pen(Solid(new Rgba(0xFFBDBDBD)), 0.75).Frozen();

    /// <summary>What stands for something this app cannot draw: a box of the right size with a few words.</summary>
    public static void Placeholder(DrawingContext dc, Rect box, string? text)
    {
        dc.DrawRectangle(PlaceholderFill, PlaceholderPen, new Rect(box.X + 0.375, box.Y + 0.375, Math.Max(box.Width - 0.75, 0), Math.Max(box.Height - 0.75, 0)));
        if (string.IsNullOrEmpty(text) || box.Width < 24 || box.Height < 12) return;
        var lines = text.Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            var t = TextLine.Of(lines[i], Fonts.FontLibrary.Get("Segoe UI"), 9, PlaceholderText).Fitted(box.Width - 8);
            t.Draw(dc, box.X + (box.Width - t.Width) / 2, box.Y + box.Height / 2 + t.Ascent / 2 - t.Descent / 2 + (i - (lines.Length - 1) / 2.0) * 14);
        }
    }
}

/// <summary>The 52 hatch patterns of Office as tiling brushes. GDI+ has the same ones built in: it draws the 8 × 8 tile.</summary>
internal static class Patterns
{
    private static readonly string[] Names =
    [
        "horz", "vert", "dnDiag", "upDiag", "cross", "diagCross", "pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90", "ltDnDiag", "ltUpDiag", "dkDnDiag", "dkUpDiag",
        "wdDnDiag", "wdUpDiag", "ltVert", "ltHorz", "narVert", "narHorz", "dkVert", "dkHorz", "dashDnDiag", "dashUpDiag", "dashHorz", "dashVert", "smConfetti", "lgConfetti", "zigZag", "wave", "diagBrick", "horzBrick", "weave",
        "plaid", "divot", "dotGrid", "dotDmnd", "shingle", "trellis", "sphere", "smGrid", "smCheck", "lgCheck", "openDmnd", "solidDmnd",
    ];

    /// <param name="origin">Where the first tile starts.</param>
    public static Brush Brush(string name, Rgba fore, Rgba back, Point origin)
    {
        var index = Array.IndexOf(Names, name == "lgGrid" ? "cross" : name);
        if (index < 0 || GdiPlus.HatchTile(index, fore, back) is not { } pixels) return Paint.Solid(fore);
        // drawn as squares, not as a bitmap: sharp at every zoom
        var dots = new StreamGeometry { FillRule = FillRule.Nonzero };
        using (var c = dots.Open())
            for (var y = 0; y < 8; y++)
                for (var x = 0; x < 8; x++)
                {
                    if (!IsFore(x, y)) continue;
                    var from = x;
                    while (x < 7 && IsFore(x + 1, y)) x++;
                    c.BeginFigure(new Point(from, y), true, true);
                    c.PolyLineTo([new Point(x + 1, y), new Point(x + 1, y + 1), new Point(from, y + 1)], false, false);
                }
        var tile = new DrawingGroup();
        tile.Children.Add(new GeometryDrawing(Paint.Solid(back), null, new RectangleGeometry(new Rect(0, 0, 8, 8))));
        tile.Children.Add(new GeometryDrawing(Paint.Solid(fore), null, dots));
        return new DrawingBrush(tile)
        {
            TileMode = TileMode.Tile, Stretch = Stretch.Fill, Viewbox = new Rect(0, 0, 8, 8), ViewboxUnits = BrushMappingMode.Absolute, Viewport = new Rect(origin.X, origin.Y, 6, 6), ViewportUnits = BrushMappingMode.Absolute,
        }.Frozen();

        // some diagonal tiles come smoothed: a pixel belongs to the color it is nearer to
        bool IsFore(int x, int y)
        {
            var i = (y * 8 + x) * 4;
            return Far(fore) < Far(back);

            int Far(Rgba c) => Math.Abs(pixels[i] - c.B) + Math.Abs(pixels[i + 1] - c.G) + Math.Abs(pixels[i + 2] - c.R) + Math.Abs(pixels[i + 3] - c.A);
        }
    }
}
