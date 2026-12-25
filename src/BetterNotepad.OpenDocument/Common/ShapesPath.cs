using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Outlines: svg:d and draw:points ↔ steps of a pen ↔ a:custGeom.</summary>
public static class OdfPaths
{
    /// <summary>"0 0 21600 21600"</summary>
    public static (double X, double Y, double Width, double Height)? ViewBox(string? s)
    {
        var n = Numbers(s);
        return n.Count >= 4 ? (n[0], n[1], n[2], n[3]) : null;
    }

    public static List<double> Numbers(string? s)
    {
        var list = new List<double>();
        for (var at = 0; s is not null && Number(s, ref at) is { } v;) list.Add(v);
        return list;
    }

    /// <summary>The next number of a list where commas, blanks and signs all separate ("10-20.5.5").</summary>
    private static double? Number(string s, ref int at)
    {
        while (at < s.Length && (char.IsWhiteSpace(s[at]) || s[at] == ',')) at++;
        var from = at;
        if (at < s.Length && s[at] is '+' or '-') at++;
        while (at < s.Length && char.IsAsciiDigit(s[at])) at++;
        if (at < s.Length && s[at] == '.')
        {
            at++;
            while (at < s.Length && char.IsAsciiDigit(s[at])) at++;
        }
        if (at > from && at < s.Length && s[at] is 'e' or 'E')
        {
            var back = at++;
            if (at < s.Length && s[at] is '+' or '-') at++;
            if (at >= s.Length || !char.IsAsciiDigit(s[at])) at = back;
            else
                while (at < s.Length && char.IsAsciiDigit(s[at])) at++;
        }
        if (at > from && double.TryParse(s.AsSpan(from, at - from), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v)) return v;
        at = from;
        return null;
    }

    /// <summary>The path of draw:path, of a marker or of a contour, in its own coordinates.</summary>
    public static List<PathStep> Parse(string? d)
    {
        var pen = new PathPen(1, 1);
        if (d is null) return pen.Steps;
        var at = 0;
        var kind = ' ';
        double lastX = 0, lastY = 0; // the control point a smooth curve goes on from
        var before = ' ';
        while (at < d.Length && pen.Steps.Count < 2_000_000)
        {
            while (at < d.Length && (char.IsWhiteSpace(d[at]) || d[at] == ',')) at++;
            if (at >= d.Length) break;
            if (char.IsAsciiLetter(d[at])) kind = d[at++];
            else if (kind is ' ' or 'z' or 'Z') break;
            var relative = char.IsAsciiLetterLower(kind);
            var (px, py) = pen.At;
            double ox = relative ? px : 0, oy = relative ? py : 0;
            var how = char.ToUpperInvariant(kind);
            var need = how switch { 'M' or 'L' or 'T' => 2, 'H' or 'V' => 1, 'C' => 6, 'S' or 'Q' => 4, 'A' => 7, _ => 0 };
            var a = new double[7];
            var got = 0;
            while (got < need && Number(d, ref at) is { } v) a[got++] = v;
            if (got < need) break;
            switch (how)
            {
                case 'M':
                    pen.Move(ox + a[0], oy + a[1]);
                    // further pairs are lines
                    kind = relative ? 'l' : 'L';
                    break;
                case 'L': pen.Line(ox + a[0], oy + a[1]); break;
                case 'H': pen.Line(ox + a[0], py); break;
                case 'V': pen.Line(px, oy + a[0]); break;
                case 'C':
                    pen.Cubic(ox + a[0], oy + a[1], ox + a[2], oy + a[3], ox + a[4], oy + a[5]);
                    (lastX, lastY) = (ox + a[2], oy + a[3]);
                    break;
                case 'S':
                {
                    var (cx, cy) = before is 'C' or 'S' ? (2 * px - lastX, 2 * py - lastY) : (px, py);
                    pen.Cubic(cx, cy, ox + a[0], oy + a[1], ox + a[2], oy + a[3]);
                    (lastX, lastY) = (ox + a[0], oy + a[1]);
                    break;
                }
                case 'Q':
                    pen.Quad(ox + a[0], oy + a[1], ox + a[2], oy + a[3]);
                    (lastX, lastY) = (ox + a[0], oy + a[1]);
                    break;
                case 'T':
                {
                    var (cx, cy) = before is 'Q' or 'T' ? (2 * px - lastX, 2 * py - lastY) : (px, py);
                    pen.Quad(cx, cy, ox + a[0], oy + a[1]);
                    (lastX, lastY) = (cx, cy);
                    break;
                }
                case 'A': Arc(pen, a[0], a[1], a[2], a[3] != 0, a[4] != 0, ox + a[5], oy + a[6]); break;
                case 'Z': pen.Close(); break;
                default: return pen.Steps;
            }
            before = how;
        }
        return pen.Steps;
    }

    /// <summary>SVG's arc: two radii, the turn of the ellipse, and which of the four ways to the end.</summary>
    private static void Arc(PathPen pen, double rx, double ry, double turn, bool large, bool clockwise, double x, double y)
    {
        var (x0, y0) = pen.At;
        (rx, ry) = (Math.Abs(rx), Math.Abs(ry));
        if (rx < 1e-9 || ry < 1e-9 || (x0 == x && y0 == y))
        {
            pen.Line(x, y);
            return;
        }
        double phi = turn * Math.PI / 180, cos = Math.Cos(phi), sin = Math.Sin(phi);
        double dx = (x0 - x) / 2, dy = (y0 - y) / 2, x1 = cos * dx + sin * dy, y1 = -sin * dx + cos * dy;
        var over = x1 * x1 / (rx * rx) + y1 * y1 / (ry * ry);
        if (over > 1) (rx, ry) = (rx * Math.Sqrt(over), ry * Math.Sqrt(over));
        double top = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1, root = Math.Sqrt(Math.Max(0, top / (rx * rx * y1 * y1 + ry * ry * x1 * x1))) * (large == clockwise ? -1 : 1);
        double cx1 = root * rx * y1 / ry, cy1 = -root * ry * x1 / rx, cx = cos * cx1 - sin * cy1 + (x0 + x) / 2, cy = sin * cx1 + cos * cy1 + (y0 + y) / 2;
        double from = Math.Atan2((y1 - cy1) / ry, (x1 - cx1) / rx), sweep = Math.Atan2((-y1 - cy1) / ry, (-x1 - cx1) / rx) - from;
        if (clockwise && sweep < 0) sweep += 2 * Math.PI;
        if (!clockwise && sweep > 0) sweep -= 2 * Math.PI;
        var arc = new PathPen(1, 1);
        arc.ArcAround(0, 0, rx, ry, from, sweep);
        foreach (var s in arc.Steps)
        {
            (double, double) Turn(double u, double v) => (cos * u - sin * v + cx, sin * u + cos * v + cy);
            var ((ax, ay), (bx, by), (ex, ey)) = (Turn(s.X1, s.Y1), Turn(s.X2, s.Y2), Turn(s.X3, s.Y3));
            pen.Cubic(ax, ay, bx, by, ex, ey);
        }
    }

    /// <summary>"0,0 100,50 …" of draw:polygon and draw:polyline.</summary>
    public static List<PathStep> Points(string? points, bool closed)
    {
        var n = Numbers(points);
        var pen = new PathPen(1, 1);
        for (var i = 0; i + 1 < n.Count; i += 2)
            if (i == 0) pen.Move(n[0], n[1]);
            else pen.Line(n[i], n[i + 1]);
        if (closed && pen.Steps.Count > 0) pen.Close();
        return pen.Steps;
    }

    /// <summary>Moved and stretched: x' = (x − x0) · sx.</summary>
    public static List<PathStep> Fit(IEnumerable<PathStep> steps, double x0, double y0, double sx, double sy) => Map(steps, (x, y) => ((x - x0) * sx, (y - y0) * sy));

    public static List<PathStep> Map(IEnumerable<PathStep> steps, Func<double, double, (double X, double Y)> to)
    {
        var list = new List<PathStep>();
        foreach (var s in steps)
        {
            if (s.Kind == 'Z')
            {
                list.Add(s);
                continue;
            }
            var ((a, b), (c, d), (e, f)) = (to(s.X1, s.Y1), s.Kind == 'C' ? to(s.X2, s.Y2) : default, s.Kind == 'C' ? to(s.X3, s.Y3) : default);
            list.Add(new PathStep(s.Kind, a, b, c, d, e, f));
        }
        return list;
    }

    public static (double Left, double Top, double Right, double Bottom)? Bounds(IEnumerable<PathStep> steps)
    {
        double l = double.MaxValue, t = double.MaxValue, r = double.MinValue, b = double.MinValue;
        void Add(double x, double y) => (l, t, r, b) = (Math.Min(l, x), Math.Min(t, y), Math.Max(r, x), Math.Max(b, y));
        foreach (var s in steps)
        {
            if (s.Kind == 'Z') continue;
            Add(s.X1, s.Y1);
            if (s.Kind != 'C') continue;
            Add(s.X2, s.Y2);
            Add(s.X3, s.Y3);
        }
        return l > r ? null : (l, t, r, b);
    }

    /// <summary>The path as text, in whole numbers.</summary>
    public static string Write(IEnumerable<PathStep> steps, double scale = 1, double dx = 0, double dy = 0)
    {
        var sb = new StringBuilder();
        void Put(double x, double y) => sb.Append(CultureInfo.InvariantCulture, $"{(sb.Length > 0 && char.IsAsciiLetter(sb[^1]) ? "" : " ")}{(long)Math.Round((x + dx) * scale)} {(long)Math.Round((y + dy) * scale)}");
        foreach (var s in steps)
        {
            sb.Append(s.Kind);
            if (s.Kind == 'Z') continue;
            Put(s.X1, s.Y1);
            if (s.Kind != 'C') continue;
            Put(s.X2, s.Y2);
            Put(s.X3, s.Y3);
        }
        return sb.ToString();
    }

    // ───────────── DrawingML ─────────────

    /// <summary>An a:custGeom for a box of this size in points; paths, text box and glue points are given in points from its corner.</summary>
    public static string Custom(IReadOnlyList<OutlinePath> paths, double width, double height, BoxD? text = null, IReadOnlyList<(double X, double Y)>? sites = null)
    {
        long w = Math.Max(1, Units.PtToEmu(width)), h = Math.Max(1, Units.PtToEmu(height));
        var guides = new StringBuilder();
        var number = 0;
        // places that move along when the shape gets another size
        string Guide(double v, char side)
        {
            var all = side == 'w' ? w : h;
            var emu = Units.PtToEmu(v);
            if (emu == 0) return side == 'w' ? "l" : "t";
            if (emu == all) return side == 'w' ? "r" : "b";
            var name = $"g{++number}";
            guides.Append(CultureInfo.InvariantCulture, $"<a:gd name=\"{name}\" fmla=\"*/ {side} {emu} {all}\"/>");
            return name;
        }
        var glue = new StringBuilder();
        foreach (var (x, y) in sites ?? []) glue.Append($"<a:cxn ang=\"0\"><a:pos x=\"{Guide(x, 'w')}\" y=\"{Guide(y, 'h')}\"/></a:cxn>");
        var rect = text is { } t ? $"<a:rect l=\"{Guide(t.Left, 'w')}\" t=\"{Guide(t.Top, 'h')}\" r=\"{Guide(t.Right, 'w')}\" b=\"{Guide(t.Bottom, 'h')}\"/>" : "<a:rect l=\"l\" t=\"t\" r=\"r\" b=\"b\"/>";
        var sb = new StringBuilder("<a:custGeom><a:avLst/>").Append(guides.Length == 0 ? "<a:gdLst/>" : $"<a:gdLst>{guides}</a:gdLst>").Append("<a:ahLst/>").Append(glue.Length == 0 ? "<a:cxnLst/>" : $"<a:cxnLst>{glue}</a:cxnLst>").Append(rect).Append("<a:pathLst>");
        void Point(double x, double y) => sb.Append(CultureInfo.InvariantCulture, $"<a:pt x=\"{Units.PtToEmu(x)}\" y=\"{Units.PtToEmu(y)}\"/>");
        foreach (var p in paths)
        {
            var shade = p.Shade switch { PathShade.None => " fill=\"none\"", PathShade.Lighten => " fill=\"lighten\"", PathShade.LightenLess => " fill=\"lightenLess\"", PathShade.Darken => " fill=\"darken\"", PathShade.DarkenLess => " fill=\"darkenLess\"", _ => "" };
            sb.Append(CultureInfo.InvariantCulture, $"<a:path w=\"{w}\" h=\"{h}\"{shade}{(p.Stroke ? "" : " stroke=\"0\"")}>");
            var open = false;
            foreach (var s in p.Steps)
            {
                // Office refuses a path that does not begin with a move
                if (!open && s.Kind != 'M')
                {
                    if (s.Kind == 'Z') continue;
                    sb.Append("<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo>");
                }
                open = true;
                switch (s.Kind)
                {
                    case 'M' or 'L':
                        sb.Append(s.Kind == 'M' ? "<a:moveTo>" : "<a:lnTo>");
                        Point(s.X1, s.Y1);
                        sb.Append(s.Kind == 'M' ? "</a:moveTo>" : "</a:lnTo>");
                        break;
                    case 'C':
                        sb.Append("<a:cubicBezTo>");
                        Point(s.X1, s.Y1);
                        Point(s.X2, s.Y2);
                        Point(s.X3, s.Y3);
                        sb.Append("</a:cubicBezTo>");
                        break;
                    case 'Z': sb.Append("<a:close/>"); break;
                }
            }
            sb.Append("</a:path>");
        }
        return sb.Append("</a:pathLst></a:custGeom>").ToString();
    }

    public static string Custom(IReadOnlyList<PathStep> steps, bool filled, double width, double height) => Custom([new OutlinePath(filled ? PathShade.Normal : PathShade.None, true, steps)], width, height);

    /// <summary>The outline as short straight pieces.</summary>
    internal static List<List<(double X, double Y)>> Flatten(IEnumerable<PathStep> steps)
    {
        var all = new List<List<(double, double)>>();
        List<(double X, double Y)>? now = null;
        foreach (var s in steps)
        {
            if (s.Kind == 'M' || now is null) all.Add(now = [(s.X1, s.Y1)]);
            else if (s.Kind == 'L') now.Add((s.X1, s.Y1));
            else if (s.Kind == 'Z') now.Add(now[0]);
            else
            {
                var (x, y) = now[^1];
                for (var i = 1; i <= 8; i++)
                {
                    double t = i / 8.0, u = 1 - t;
                    now.Add((u * u * u * x + 3 * u * u * t * s.X1 + 3 * u * t * t * s.X2 + t * t * t * s.X3, u * u * u * y + 3 * u * u * t * s.Y1 + 3 * u * t * t * s.Y2 + t * t * t * s.Y3));
                }
            }
        }
        return all;
    }

    /// <summary>Both outlines run along the same lines, wherever they begin and whichever way they go.</summary>
    internal static bool Same(IReadOnlyList<OutlinePath> a, IReadOnlyList<OutlinePath> b, double tolerance)
    {
        List<List<(double X, double Y)>> one = [.. a.Where(p => p.Stroke).SelectMany(p => Flatten(p.Steps))], two = [.. b.Where(p => p.Stroke).SelectMany(p => Flatten(p.Steps))];
        return one.Count > 0 && two.Count > 0 && Along(one, two) && Along(two, one);

        bool Along(List<List<(double X, double Y)>> points, List<List<(double X, double Y)>> lines)
        {
            foreach (var line in points)
                for (var i = 0; i < line.Count; i++)
                {
                    if (!Near(line[i].X, line[i].Y, lines)) return false;
                    // long straight pieces are looked at in between too
                    if (i > 0 && !Near((line[i].X + line[i - 1].X) / 2, (line[i].Y + line[i - 1].Y) / 2, lines)) return false;
                }
            return true;
        }

        bool Near(double x, double y, List<List<(double X, double Y)>> lines)
        {
            foreach (var l in lines)
                for (var i = 0; i < l.Count; i++)
                {
                    var (x1, y1) = l[Math.Max(0, i - 1)];
                    double dx = l[i].X - x1, dy = l[i].Y - y1, len = dx * dx + dy * dy, t = len == 0 ? 0 : Math.Clamp(((x - x1) * dx + (y - y1) * dy) / len, 0, 1);
                    double ex = x - x1 - t * dx, ey = y - y1 - t * dy;
                    if (ex * ex + ey * ey <= tolerance * tolerance) return true;
                }
            return false;
        }
    }
}
