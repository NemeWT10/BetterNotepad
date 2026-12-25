using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>How a path of a shape is filled: with the shape's fill, a lighter or darker version of it, or not at all.</summary>
public enum PathShade : byte { Normal, None, Lighten, LightenLess, Darken, DarkenLess }

/// <summary>One step of an outline in points: M x y, L x y, C (two control points and the end), Z.</summary>
public readonly record struct PathStep(char Kind, double X1, double Y1, double X2 = 0, double Y2 = 0, double X3 = 0, double Y3 = 0)
{
    /// <summary>Where the pen is after this step (not for Z).</summary>
    public (double X, double Y) End => Kind == 'C' ? (X3, Y3) : (X1, Y1);
}

/// <summary>One path of a shape's outline, ready to draw.</summary>
public sealed record OutlinePath(PathShade Shade, bool Stroke, IReadOnlyList<PathStep> Steps);

public readonly record struct BoxD(double Left, double Top, double Right, double Bottom)
{
    public double Width => Right - Left;
    public double Height => Bottom - Top;
}

/// <summary>A shape computed for one size: its paths and the rectangle its text goes into, in points from the top left corner.</summary>
public sealed record ShapeOutline(IReadOnlyList<OutlinePath> Paths, BoxD Text);

/// <summary>
/// The geometry of a shape as DrawingML describes it: adjust values, formulas ("guides") computed in order from the shape's width
/// and height, and paths whose coordinates are guide names or numbers. Comes from the preset table or from a:custGeom.
/// </summary>
public sealed class ShapeGeometry
{
    internal readonly record struct Guide(string Name, string Op, string A, string B, string C);

    /// <summary>Commands as in the file: M L A Q C Z followed by their arguments.</summary>
    internal sealed record PathDef(PathShade Shade, bool Stroke, double Width, double Height, IReadOnlyList<(char Kind, string[] Args)> Commands);

    internal IReadOnlyList<(string Name, string Value)> Adjusts { get; init; } = [];
    internal IReadOnlyList<Guide> Guides { get; init; } = [];
    internal IReadOnlyList<PathDef> Paths { get; init; } = [];
    internal string[] TextRect { get; init; } = ["l", "t", "r", "b"];

    /// <summary>Connection points a freeform names itself (a:cxnLst): x, y, angle.</summary>
    internal IReadOnlyList<(string X, string Y, string Angle)> OwnSites { get; init; } = [];

    /// <summary>The geometry is another one turned over: x and y exchanged, mirrored left-right, mirrored top-bottom.</summary>
    internal bool Transposed { get; init; }
    internal bool FlipH { get; init; }
    internal bool FlipV { get; init; }

    /// <summary>The names of the adjust values, in order ("adj", or "adj1", "adj2"…).</summary>
    public IEnumerable<string> AdjustNames => Adjusts.Select(a => a.Name);

    /// <summary>
    /// The outline for a size in points. <paramref name="adjusts"/>: values from the file (a:avLst) by name; the others keep their defaults.
    /// </summary>
    public ShapeOutline Compute(double width, double height, IReadOnlyDictionary<string, double>? adjusts = null)
    {
        const double emu = Units.EmuPerPoint;
        var g = Evaluate(width, height, adjusts);

        var paths = new List<OutlinePath>(Paths.Count);
        foreach (var p in Paths)
        {
            double sx = (p.Width > 0 ? g.W / p.Width : 1) / emu, sy = (p.Height > 0 ? g.H / p.Height : 1) / emu;
            var pen = new PathPen(sx, sy);
            foreach (var (kind, a) in p.Commands)
                switch (kind)
                {
                    case 'M': pen.Move(g[a[0]], g[a[1]]); break;
                    case 'L': pen.Line(g[a[0]], g[a[1]]); break;
                    case 'A': pen.Arc(g[a[0]], g[a[1]], g[a[2]], g[a[3]]); break;
                    case 'Q': pen.Quad(g[a[0]], g[a[1]], g[a[2]], g[a[3]]); break;
                    case 'C': pen.Cubic(g[a[0]], g[a[1]], g[a[2]], g[a[3]], g[a[4]], g[a[5]]); break;
                    case 'Z': pen.Close(); break;
                }
            paths.Add(new OutlinePath(p.Shade, p.Stroke, Placed(pen.Steps, width, height)));
        }
        var text = Placed(new BoxD(g[TextRect[0]] / emu, g[TextRect[1]] / emu, g[TextRect[2]] / emu, g[TextRect[3]] / emu), width, height);
        return new ShapeOutline(paths, text);
    }

    /// <summary>All formulas for a size in points; the values are EMU. Of a geometry that is turned over they are those of the other one (see <see cref="Placed(double, double, double, double)"/>).</summary>
    internal GuideValues Evaluate(double width, double height, IReadOnlyDictionary<string, double>? adjusts)
    {
        double w = Math.Max(width, 0) * Units.EmuPerPoint, h = Math.Max(height, 0) * Units.EmuPerPoint;
        var g = new GuideValues(Transposed ? h : w, Transposed ? w : h);
        foreach (var (name, value) in Adjusts) g.Set(name, adjusts is not null && adjusts.TryGetValue(name, out var v) ? v : g[value]);
        foreach (var d in Guides) g.Set(d.Name, GuideValues.Apply(d.Op, g[d.A], g[d.B], g[d.C]));
        return g;
    }

    /// <summary>A point of the formulas (in the unit of <paramref name="w"/> and <paramref name="h"/>) as it lies in the shape.</summary>
    internal (double X, double Y) Placed(double x, double y, double w, double h)
    {
        if (Transposed) (x, y) = (y, x);
        return (FlipH ? w - x : x, FlipV ? h - y : y);
    }

    private BoxD Placed(BoxD b, double w, double h)
    {
        var (x1, y1) = Placed(b.Left, b.Top, w, h);
        var (x2, y2) = Placed(b.Right, b.Bottom, w, h);
        return new BoxD(Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2));
    }

    private List<PathStep> Placed(List<PathStep> steps, double w, double h)
    {
        if (!Transposed && !FlipH && !FlipV) return steps;
        for (var i = 0; i < steps.Count; i++)
        {
            var s = steps[i];
            if (s.Kind == 'Z') continue;
            var (x1, y1) = Placed(s.X1, s.Y1, w, h);
            var (x2, y2) = Placed(s.X2, s.Y2, w, h);
            var (x3, y3) = Placed(s.X3, s.Y3, w, h);
            steps[i] = new PathStep(s.Kind, x1, y1, x2, y2, x3, y3);
        }
        return steps;
    }

    // ───────────── from a file ─────────────

    /// <summary>The geometry of a:spPr (a:prstGeom or a:custGeom) with its adjust values; a rectangle when there is none.</summary>
    public static (ShapeGeometry Geometry, IReadOnlyDictionary<string, double> Adjusts, string? Preset) FromProperties(XElem? spPr)
    {
        if (spPr?.Child("a:custGeom") is { } cust) return (FromCustom(cust), NoAdjusts, null);
        var prst = spPr?.Child("a:prstGeom");
        var name = prst?["prst"] ?? "rect";
        return (PresetShapes.Get(name) ?? PresetShapes.Get("rect")!, ReadAdjusts(prst?.Child("a:avLst")), name);
    }

    private static readonly Dictionary<string, double> NoAdjusts = [];

    /// <summary>a:avLst: name → value.</summary>
    public static IReadOnlyDictionary<string, double> ReadAdjusts(XElem? avLst)
    {
        if (avLst is null || avLst.Children.Count == 0) return NoAdjusts;
        var d = new Dictionary<string, double>(StringComparer.Ordinal);
        foreach (var gd in avLst.ChildrenNamed("a:gd"))
            if (gd["name"] is { } n && gd["fmla"] is { } f && f.StartsWith("val ", StringComparison.Ordinal) && double.TryParse(f.AsSpan(4), NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) d[n] = v;
        return d;
    }

    /// <summary>a:custGeom: a drawing made with points, arcs and curves (freeforms, edited shapes, icons).</summary>
    public static ShapeGeometry FromCustom(XElem cust)
    {
        var paths = new List<PathDef>();
        foreach (var p in cust.Child("a:pathLst")?.ChildrenNamed("a:path") ?? [])
        {
            var commands = new List<(char, string[])>();
            foreach (var c in p.Children)
            {
                var pts = new List<string>();
                foreach (var pt in c.ChildrenNamed("a:pt"))
                {
                    pts.Add(pt["x"] ?? "0");
                    pts.Add(pt["y"] ?? "0");
                }
                switch (c.Local)
                {
                    case "moveTo" when pts.Count >= 2: commands.Add(('M', [.. pts])); break;
                    case "lnTo" when pts.Count >= 2: commands.Add(('L', [.. pts])); break;
                    case "quadBezTo" when pts.Count >= 4: commands.Add(('Q', [.. pts])); break;
                    case "cubicBezTo" when pts.Count >= 6: commands.Add(('C', [.. pts])); break;
                    case "arcTo": commands.Add(('A', [c["wR"] ?? "0", c["hR"] ?? "0", c["stAng"] ?? "0", c["swAng"] ?? "0"])); break;
                    case "close": commands.Add(('Z', [])); break;
                }
            }
            var shade = p["fill"] switch
            {
                "none" => PathShade.None, "lighten" => PathShade.Lighten, "lightenLess" => PathShade.LightenLess, "darken" => PathShade.Darken, "darkenLess" => PathShade.DarkenLess, _ => PathShade.Normal,
            };
            paths.Add(new PathDef(shade, p.Bool("stroke") ?? true, p.Double("w") ?? 0, p.Double("h") ?? 0, commands));
        }
        var rect = cust.Child("a:rect");
        return new ShapeGeometry
        {
            Adjusts = [.. ReadGuides(cust.Child("a:avLst")).Select(g => (g.Name, g.A))],
            Guides = [.. ReadGuides(cust.Child("a:gdLst"))],
            Paths = paths,
            TextRect = [rect?["l"] ?? "l", rect?["t"] ?? "t", rect?["r"] ?? "r", rect?["b"] ?? "b"],
            OwnSites = [.. (cust.Child("a:cxnLst")?.ChildrenNamed("a:cxn") ?? []).Select(static c => (c.Child("a:pos")?["x"] ?? "0", c.Child("a:pos")?["y"] ?? "0", c["ang"] ?? "0"))],
        };
    }

    private static IEnumerable<Guide> ReadGuides(XElem? list)
    {
        foreach (var gd in list?.ChildrenNamed("a:gd") ?? [])
            if (gd["name"] is { } name && gd["fmla"] is { } f && f.Split(' ', StringSplitOptions.RemoveEmptyEntries) is { Length: > 0 } t)
                yield return new Guide(name, t[0], t.ElementAtOrDefault(1) ?? "0", t.ElementAtOrDefault(2) ?? "0", t.ElementAtOrDefault(3) ?? "0");
    }

    /// <summary>A geometry written in the short form of <see cref="PresetShapes"/>.</summary>
    internal static ShapeGeometry Parse(string text)
    {
        var adjusts = new List<(string, string)>();
        var guides = new List<Guide>();
        var paths = new List<PathDef>();
        string[] rect = ["l", "t", "r", "b"];
        var i = 0;
        while (i < text.Length)
        {
            var c = text[i];
            if (char.IsWhiteSpace(c) || c == ';') i++;
            else if (c == '[') rect = Words(Until(']'));
            else if (c == '{') paths.Add(Path(Until('}')));
            else if (c == '@')
            {
                i++;
                var eq = text.IndexOf('=', i);
                var name = text[i..eq];
                i = eq + 1;
                var from = i;
                while (i < text.Length && !char.IsWhiteSpace(text[i])) i++;
                adjusts.Add((name, text[from..i]));
            }
            else
            {
                var end = text.IndexOf(';', i);
                if (end < 0) end = text.Length;
                var eq = text.IndexOf('=', i);
                var f = Words(text[(eq + 1)..end]);
                guides.Add(new Guide(text[i..eq], f[0], f[1], f.Length > 2 ? f[2] : "0", f.Length > 3 ? f[3] : "0"));
                i = end + 1;
            }
        }
        return new ShapeGeometry { Adjusts = adjusts, Guides = guides, Paths = paths, TextRect = rect };

        string Until(char close)
        {
            var end = text.IndexOf(close, i);
            var s = text[(i + 1)..end];
            i = end + 1;
            return s;
        }

        static string[] Words(string s) => s.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

        // {flags M x y L x y … Z}: n = no fill, - = no outline, l / L = lighter / a little, d / D = darker / a little, 5x6 = own coordinates
        static PathDef Path(string s)
        {
            var t = Words(s);
            var shade = PathShade.Normal;
            var stroke = true;
            double pw = 0, ph = 0;
            var at = 0;
            for (; at < t.Length && t[at] != "M"; at++)
            {
                if (char.IsDigit(t[at][0]))
                {
                    var x = t[at].IndexOf('x');
                    pw = double.Parse(t[at].AsSpan(0, x), CultureInfo.InvariantCulture);
                    ph = double.Parse(t[at].AsSpan(x + 1), CultureInfo.InvariantCulture);
                    continue;
                }
                foreach (var flag in t[at])
                    switch (flag)
                    {
                        case 'n': shade = PathShade.None; break;
                        case '-': stroke = false; break;
                        case 'l': shade = PathShade.Lighten; break;
                        case 'L': shade = PathShade.LightenLess; break;
                        case 'd': shade = PathShade.Darken; break;
                        case 'D': shade = PathShade.DarkenLess; break;
                    }
            }
            var commands = new List<(char, string[])>();
            while (at < t.Length)
            {
                var kind = t[at++][0];
                var n = kind switch { 'M' or 'L' => 2, 'A' or 'Q' => 4, 'C' => 6, _ => 0 };
                commands.Add((kind, t[at..(at + n)]));
                at += n;
            }
            return new PathDef(shade, stroke, pw, ph, commands);
        }
    }
}

/// <summary>The variables of a shape's formulas: the built-in ones (l, t, r, b, w, h, ss, wd2, 3cd4…) and the computed guides.</summary>
internal sealed class GuideValues(double w, double h)
{
    private readonly Dictionary<string, double> _values = new(StringComparer.Ordinal);

    public double W => w;
    public double H => h;

    public void Set(string name, double value) => _values[name] = double.IsFinite(value) ? value : 0;

    public double this[string name]
    {
        get
        {
            if (_values.TryGetValue(name, out var v)) return v;
            v = double.TryParse(name, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : BuiltIn(name);
            return _values[name] = v;
        }
    }

    private double BuiltIn(string name)
    {
        switch (name)
        {
            case "l" or "t": return 0;
            case "r" or "w": return w;
            case "b" or "h": return h;
            case "hc": return w / 2;
            case "vc": return h / 2;
            case "ss": return Math.Min(w, h);
            case "ls": return Math.Max(w, h);
            case "cd2": return 10800000;
            case "cd4": return 5400000;
            case "cd8": return 2700000;
            case "3cd4": return 16200000;
            case "3cd8": return 8100000;
            case "5cd8": return 13500000;
            case "7cd8": return 18900000;
        }
        // wd2, hd12, ssd16…
        var of = name.StartsWith("ssd", StringComparison.Ordinal) ? 3 : name.StartsWith("wd", StringComparison.Ordinal) || name.StartsWith("hd", StringComparison.Ordinal) ? 2 : 0;
        if (of == 0 || !double.TryParse(name.AsSpan(of), NumberStyles.None, CultureInfo.InvariantCulture, out var n) || n == 0) return 0;
        return (of == 3 ? Math.Min(w, h) : name[0] == 'w' ? w : h) / n;
    }

    /// <summary>One formula. Angles are 60000ths of a degree.</summary>
    public static double Apply(string op, double x, double y, double z) => op switch
    {
        "val" => x,
        "*/" => z == 0 ? 0 : x * y / z,
        "+-" => x + y - z,
        "+/" => z == 0 ? 0 : (x + y) / z,
        "?:" => x > 0 ? y : z,
        "abs" => Math.Abs(x),
        "min" => Math.Min(x, y),
        "max" => Math.Max(x, y),
        "pin" => y < x ? x : y > z ? z : y,
        "mod" => Math.Sqrt(x * x + y * y + z * z),
        "sqrt" => Math.Sqrt(Math.Max(x, 0)),
        "sin" => x * Math.Sin(Rad(y)),
        "cos" => x * Math.Cos(Rad(y)),
        "tan" => x * Math.Tan(Rad(y)),
        "at2" => Math.Atan2(y, x) * 10800000 / Math.PI,
        "cat2" => x * Math.Cos(Math.Atan2(z, y)),
        "sat2" => x * Math.Sin(Math.Atan2(z, y)),
        _ => 0,
    };

    private static double Rad(double angle) => angle * Math.PI / 10800000;
}

/// <summary>Turns path commands into steps; arcs and quadratic curves become cubic curves.</summary>
public sealed class PathPen(double scaleX, double scaleY)
{
    private double _x, _y, _startX, _startY;

    public List<PathStep> Steps { get; } = [];

    /// <summary>Where the pen is, in the path's own coordinates.</summary>
    public (double X, double Y) At => (_x, _y);

    public void Move(double x, double y)
    {
        Steps.Add(new PathStep('M', x * scaleX, y * scaleY));
        (_x, _y, _startX, _startY) = (x, y, x, y);
    }

    public void Line(double x, double y)
    {
        Steps.Add(new PathStep('L', x * scaleX, y * scaleY));
        (_x, _y) = (x, y);
    }

    public void Cubic(double x1, double y1, double x2, double y2, double x, double y)
    {
        Steps.Add(new PathStep('C', x1 * scaleX, y1 * scaleY, x2 * scaleX, y2 * scaleY, x * scaleX, y * scaleY));
        (_x, _y) = (x, y);
    }

    public void Quad(double cx, double cy, double x, double y) =>
        Cubic(_x + (cx - _x) * 2 / 3, _y + (cy - _y) * 2 / 3, x + (cx - x) * 2 / 3, y + (cy - y) * 2 / 3, x, y);

    /// <summary>
    /// DrawingML's arcTo: the pen is on an ellipse with these radii at <paramref name="start"/> and goes along it by
    /// <paramref name="sweep"/>. The angles are those seen from the middle (not the ellipse's parameter), in 60000ths of a degree.
    /// </summary>
    public void Arc(double rx, double ry, double start, double sweep)
    {
        double a = Parameter(start, rx, ry), b = Parameter(start + sweep, rx, ry);
        if (Math.Abs(sweep) >= 21600000) b = a + Math.CopySign(2 * Math.PI, sweep);
        double cx = _x - rx * Math.Cos(a), cy = _y - ry * Math.Sin(a);
        ArcAround(cx, cy, rx, ry, a, b - a);
    }

    /// <summary>An elliptic arc around a middle point; angles are the ellipse's parameter in radians. The pen must be at its start.</summary>
    public void ArcAround(double cx, double cy, double rx, double ry, double a, double sweep)
    {
        if (sweep == 0) return;
        var n = Math.Clamp((int)Math.Ceiling(Math.Abs(sweep) / (Math.PI / 2) - 1e-9), 1, 8);
        var step = sweep / n;
        var k = 4.0 / 3 * Math.Tan(step / 4);
        for (var i = 0; i < n; i++, a += step)
        {
            double c1 = Math.Cos(a), s1 = Math.Sin(a), c2 = Math.Cos(a + step), s2 = Math.Sin(a + step);
            Cubic(cx + rx * (c1 - k * s1), cy + ry * (s1 + k * c1), cx + rx * (c2 + k * s2), cy + ry * (s2 - k * c2), cx + rx * c2, cy + ry * s2);
        }
    }

    public void Close()
    {
        Steps.Add(new PathStep('Z', 0, 0));
        (_x, _y) = (_startX, _startY);
    }

    /// <summary>The ellipse's parameter (radians) at a visible angle; whole turns are kept.</summary>
    private static double Parameter(double angle, double rx, double ry)
    {
        var rad = angle * Math.PI / 10800000;
        if (rx <= 0 || ry <= 0) return rad;
        var turns = Math.Round(rad / (2 * Math.PI)) * 2 * Math.PI;
        return Math.Atan2(Math.Sin(rad) / ry, Math.Cos(rad) / rx) is var p && Math.Abs(p + turns - rad) <= Math.PI + 1e-9 ? p + turns : p + turns + Math.CopySign(2 * Math.PI, rad - p - turns);
    }
}
