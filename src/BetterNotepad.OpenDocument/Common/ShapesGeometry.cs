using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>What draw:enhanced-geometry comes out as for one size, in points from the corner of the shape.</summary>
public sealed record OdfOutline(IReadOnlyList<OutlinePath> Paths, BoxD Text, IReadOnlyList<(double X, double Y)> Glue);

/// <summary>
/// The geometry of a custom shape: numbers that can be changed (draw:modifiers), formulas counted from them (draw:equation) and a path written with
/// both. It is worked out for the size the shape has.
/// </summary>
public sealed class OdfGeometry
{
    private readonly Dictionary<string, string> _formulas = new(StringComparer.Ordinal);
    private readonly Dictionary<string, double?> _known = new(StringComparer.Ordinal);
    private readonly double[] _modifiers;
    private readonly double _x, _y, _viewWidth, _viewHeight, _width, _height, _stretchX, _stretchY, _wide, _tall, _scaleX, _scaleY;
    private readonly bool _fills, _strokes;
    private readonly XElem _element;
    private int _depth;

    private OdfGeometry(XElem e, double width, double height, bool fills, bool strokes)
    {
        _element = e;
        (_width, _height, _fills, _strokes) = (Math.Max(width, 0.01), Math.Max(height, 0.01), fills, strokes);
        _modifiers = [.. ModifiersOf(e)];
        foreach (var q in e.ChildrenNamed("draw:equation"))
            if (q["draw:name"] is { } name) _formulas.TryAdd(name, q["draw:formula"] ?? "0");
        (_x, _y, _viewWidth, _viewHeight) = OdfPaths.ViewBox(e["svg:viewBox"]) ?? (0, 0, 21600, 21600);
        // a view without a size counts in hundredths of a millimeter
        if (_viewWidth <= 0) _viewWidth = Logic(_width);
        if (_viewHeight <= 0) _viewHeight = Logic(_height);
        (_wide, _tall) = (_viewWidth, _viewHeight);
        (_scaleX, _scaleY) = (_width / _viewWidth, _height / _viewHeight);
        double? sx = OdfUnits.Number(e["draw:path-stretchpoint-x"]), sy = OdfUnits.Number(e["draw:path-stretchpoint-y"]);
        (_stretchX, _stretchY) = (sx ?? 0, sy ?? 0);
        // a long shape gets a longer view instead of a stretched one, so that its corners stay round
        if (_scaleX > _scaleY && _stretchX != 0)
        {
            _wide = _width / _scaleY;
            _scaleX = _scaleY;
        }
        else if (_scaleY > _scaleX && _stretchY != 0)
        {
            _tall = _height / _scaleX;
            _scaleY = _scaleX;
        }
    }

    private static double Logic(double points) => points * 2540 / 72;

    public static List<double> ModifiersOf(XElem geometry) => OdfPaths.Numbers(geometry["draw:modifiers"]);

    public static OdfOutline Compute(XElem geometry, double width, double height, bool fills = true, bool strokes = true) => new OdfGeometry(geometry, width, height, fills, strokes).Run();

    // ───────────── formulas ─────────────

    private double Named(string name)
    {
        if (_known.TryGetValue(name, out var v)) return v ?? 0; // null: it is being counted, somebody wrote a circle
        if (!_formulas.TryGetValue(name, out var formula)) return 0;
        _known[name] = null;
        var result = _depth > 400 ? 0 : Formula(formula);
        _known[name] = result;
        return result;
    }

    private double Formula(string s)
    {
        _depth++;
        var at = 0;
        var v = Sum(s, ref at, 0);
        _depth--;
        return double.IsFinite(v) ? v : 0;
    }

    private static char Peek(string s, ref int at)
    {
        while (at < s.Length && char.IsWhiteSpace(s[at])) at++;
        return at < s.Length ? s[at] : '\0';
    }

    private double Sum(string s, ref int at, int depth)
    {
        var v = Product(s, ref at, depth);
        while (Peek(s, ref at) is ('+' or '-') and var sign)
        {
            at++;
            var next = Product(s, ref at, depth);
            v = sign == '+' ? v + next : v - next;
        }
        return v;
    }

    private double Product(string s, ref int at, int depth)
    {
        var v = One(s, ref at, depth);
        while (Peek(s, ref at) is ('*' or '/') and var sign)
        {
            at++;
            var next = One(s, ref at, depth);
            v = sign == '*' ? v * next : next == 0 ? 0 : v / next;
        }
        return v;
    }

    private double One(string s, ref int at, int depth)
    {
        var c = Peek(s, ref at);
        if (depth > 200) return 0;
        switch (c)
        {
            case '-': at++; return -One(s, ref at, depth + 1);
            case '+': at++; return One(s, ref at, depth + 1);
            case '(':
            {
                at++;
                var v = Sum(s, ref at, depth + 1);
                if (Peek(s, ref at) == ')') at++;
                return v;
            }
            case '$':
            {
                at++;
                var from = at;
                while (at < s.Length && char.IsAsciiDigit(s[at])) at++;
                return int.TryParse(s.AsSpan(from, at - from), NumberStyles.None, CultureInfo.InvariantCulture, out var i) && i < _modifiers.Length ? _modifiers[i] : 0;
            }
            case '?':
            {
                at++;
                return Named(Word(s, ref at));
            }
        }
        if (char.IsAsciiDigit(c) || c == '.')
        {
            var from = at;
            while (at < s.Length && (char.IsAsciiDigit(s[at]) || s[at] == '.' || (s[at] is 'e' or 'E' && at + 1 < s.Length && (char.IsAsciiDigit(s[at + 1]) || (s[at + 1] is '-' or '+' && at + 2 < s.Length && char.IsAsciiDigit(s[at + 2])))) || (s[at] is '-' or '+' && s[at - 1] is 'e' or 'E'))) at++;
            return double.TryParse(s.AsSpan(from, at - from), NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? n : 0;
        }
        if (!char.IsAsciiLetter(c))
        {
            at = s.Length;
            return 0;
        }
        var word = Word(s, ref at);
        if (Peek(s, ref at) != '(') return Constant(word);
        at++;
        var args = new List<double>();
        while (at < s.Length && Peek(s, ref at) != ')')
        {
            args.Add(Sum(s, ref at, depth + 1));
            if (Peek(s, ref at) == ',') at++;
            else if (Peek(s, ref at) != ')') break;
        }
        if (Peek(s, ref at) == ')') at++;
        double A(int i) => i < args.Count ? args[i] : 0;
        return word switch
        {
            "abs" => Math.Abs(A(0)), "sqrt" => Math.Sqrt(Math.Max(0, A(0))), "sin" => Math.Sin(A(0)), "cos" => Math.Cos(A(0)), "tan" => Math.Tan(A(0)), "atan" => Math.Atan(A(0)), "atan2" => Math.Atan2(A(0), A(1)),
            "min" => Math.Min(A(0), A(1)), "max" => Math.Max(A(0), A(1)), "if" => A(0) > 0 ? A(1) : A(2), _ => 0,
        };
    }

    private static string Word(string s, ref int at)
    {
        var from = at;
        while (at < s.Length && (char.IsAsciiLetterOrDigit(s[at]) || s[at] is '_' or '-' && at > from && s[at - 1] == '_')) at++;
        return s[from..at];
    }

    private double Constant(string name) => name switch
    {
        "left" => _x, "top" => _y, "right" => _x + _wide, "bottom" => _y + _tall, "width" => _wide, "height" => _tall, "xstretch" => _stretchX, "ystretch" => _stretchY,
        "logwidth" => Logic(_width), "logheight" => Logic(_height), "hasstroke" => _strokes ? 1 : 0, "hasfill" => _fills ? 1 : 0, "pi" => Math.PI, _ => 0,
    };

    // ───────────── the path ─────────────

    private (double X, double Y) Place(double x, double y) => ((x - _x) * _scaleX, (y - _y) * _scaleY);

    private OdfOutline Run()
    {
        var paths = new List<OutlinePath>();
        // LibreOffice writes the path with arcs of its own beside the one all programs know
        var path = _element["drawooo:enhanced-path"] ?? _element["draw:enhanced-path"] ?? "";
        Draw(path, paths);
        var text = new BoxD(0, 0, _width, _height);
        if (Values(_element["draw:text-areas"]) is { Count: >= 4 } t)
        {
            var ((l, top), (r, b)) = (Place(t[0], t[1]), Place(t[2], t[3]));
            if (r > l && b > top) text = new BoxD(l, top, r, b);
        }
        var glue = new List<(double, double)>();
        var g = Values(_element["drawooo:glue-points"] ?? _element["draw:glue-points"]);
        for (var i = 0; i + 1 < g.Count && glue.Count < 1000; i += 2) glue.Add(Place(g[i], g[i + 1]));
        return new OdfOutline(paths, text, glue);
    }

    /// <summary>A list of numbers, formulas and modifiers.</summary>
    private List<double> Values(string? s)
    {
        var list = new List<double>();
        for (var at = 0; s is not null && Value(s, ref at, list.Count % 2 == 0) is { } v;) list.Add(v);
        return list;
    }

    /// <param name="across">It is a place from left to right: the far edge written as a plain number moves with a longer view.</param>
    private double? Value(string s, ref int at, bool across)
    {
        while (at < s.Length && (char.IsWhiteSpace(s[at]) || s[at] is ',' or ';')) at++;
        if (at >= s.Length) return null;
        if (char.IsAsciiDigit(s[at]))
        {
            var plain = One(s, ref at, 0);
            return across && plain == _viewWidth ? _wide : !across && plain == _viewHeight ? _tall : plain;
        }
        if (s[at] is '?' or '$' or '-' or '+' or '.' or '(') return One(s, ref at, 0);
        if (!char.IsAsciiLetterLower(s[at])) return null;
        return Constant(Word(s, ref at));
    }

    private void Draw(string path, List<OutlinePath> into)
    {
        var pen = new PathPen(1, 1);
        var shade = PathShade.Normal;
        var stroke = true;
        var at = 0;
        var steps = 0;
        while (at < path.Length && steps < 200_000)
        {
            while (at < path.Length && (char.IsWhiteSpace(path[at]) || path[at] == ',')) at++;
            if (at >= path.Length) break;
            var kind = path[at++];
            switch (kind)
            {
                case 'N': End(); continue;
                case 'F': shade = PathShade.None; continue;
                case 'S': stroke = false; continue;
                case 'H': shade = PathShade.Darken; continue;
                case 'I': shade = PathShade.DarkenLess; continue;
                case 'J': shade = PathShade.Lighten; continue;
                case 'K': shade = PathShade.LightenLess; continue;
                case 'Z': if (pen.Steps.Count > 0) pen.Close(); continue;
            }
            var need = kind switch { 'M' or 'L' or 'X' or 'Y' => 2, 'C' => 6, 'Q' or 'G' => 4, 'T' or 'U' => 6, 'A' or 'B' or 'W' or 'V' => 8, _ => 0 };
            if (need == 0) continue;
            var across = kind == 'X';
            for (var a = new double[8]; steps < 200_000; steps++)
            {
                var got = 0;
                while (got < need && Value(path, ref at, got % 2 == 0) is { } v) a[got++] = v;
                if (got < need) break;
                switch (kind)
                {
                    case 'M':
                        pen.Move(a[0], a[1]);
                        kind = 'L';
                        break;
                    case 'L': pen.Line(a[0], a[1]); break;
                    case 'C': pen.Cubic(a[0], a[1], a[2], a[3], a[4], a[5]); break;
                    case 'Q': pen.Quad(a[0], a[1], a[2], a[3]); break;
                    case 'X' or 'Y':
                    {
                        const double k = 0.5522847498;
                        var (x, y) = pen.At;
                        if (across) pen.Cubic(x + (a[0] - x) * k, y, a[0], a[1] - (a[1] - y) * k, a[0], a[1]);
                        else pen.Cubic(x, y + (a[1] - y) * k, a[0] - (a[0] - x) * k, a[1], a[0], a[1]);
                        across = !across;
                        break;
                    }
                    case 'T' or 'U':
                    {
                        double from = a[4] * Math.PI / 180, sweep = (a[5] - a[4]) * Math.PI / 180;
                        // a whole turn too much means the same place
                        if (Math.Abs(sweep) > 2 * Math.PI) sweep = Math.CopySign(2 * Math.PI, sweep);
                        else if (sweep < 0) sweep += 2 * Math.PI;
                        Go(kind == 'U', a[0] + a[2] * Math.Cos(from), a[1] + a[3] * Math.Sin(from));
                        pen.ArcAround(a[0], a[1], a[2], a[3], from, sweep);
                        break;
                    }
                    case 'A' or 'B' or 'W' or 'V':
                    {
                        double cx = (a[0] + a[2]) / 2, cy = (a[1] + a[3]) / 2, rx = Math.Abs(a[2] - a[0]) / 2, ry = Math.Abs(a[3] - a[1]) / 2;
                        if (rx == 0 || ry == 0)
                        {
                            Go(kind is 'B' or 'V', a[4], a[5]);
                            pen.Line(a[6], a[7]);
                            break;
                        }
                        double from = Math.Atan2((a[5] - cy) / ry, (a[4] - cx) / rx), to = Math.Atan2((a[7] - cy) / ry, (a[6] - cx) / rx), sweep = to - from;
                        var clockwise = kind is 'W' or 'V';
                        if (clockwise && sweep <= 1e-9) sweep += 2 * Math.PI;
                        if (!clockwise && sweep >= -1e-9) sweep -= 2 * Math.PI;
                        Go(kind is 'B' or 'V', cx + rx * Math.Cos(from), cy + ry * Math.Sin(from));
                        pen.ArcAround(cx, cy, rx, ry, from, sweep);
                        break;
                    }
                    case 'G': pen.Arc(a[0], a[1], a[2] * 60000, a[3] * 60000); break;
                }
            }
        }
        End();

        void Go(bool move, double x, double y)
        {
            if (move || pen.Steps.Count == 0) pen.Move(x, y);
            else if (Math.Abs(pen.At.X - x) + Math.Abs(pen.At.Y - y) > 0.5) pen.Line(x, y);
        }

        void End()
        {
            if (pen.Steps.Count > 0) into.Add(new OutlinePath(shade, stroke, OdfPaths.Map(pen.Steps, Place)));
            pen = new PathPen(1, 1);
            (shade, stroke) = (PathShade.Normal, true);
        }
    }
}
