using System.Globalization;

namespace BetterNotepad.Office.Drawing;

/// <summary>
/// The older drawing language of Office (VML: watermarks, text boxes and pictures of old documents, previews of embedded
/// objects): its values, formulas and path letters.
/// </summary>
public static class Vml
{
    /// <summary>A CSS-like style attribute as name → value.</summary>
    public static Dictionary<string, string> Style(string? style)
    {
        var d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in (style ?? "").Split(';'))
            if (part.IndexOf(':') is > 0 and var i) d[part[..i].Trim()] = part[(i + 1)..].Trim();
        return d;
    }

    /// <summary>"12pt", "1in", "3cm", "5mm", "20px" in points; a bare number means <paramref name="unit"/> points each (EMU without it).</summary>
    public static double? Length(string? s, double unit = 1 / Units.EmuPerPoint)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();
        var n = s.Length;
        while (n > 0 && !char.IsAsciiDigit(s[n - 1]) && s[n - 1] != '.') n--;
        if (!double.TryParse(s.AsSpan(0, n), NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) return null;
        return s[n..].Trim().ToLowerInvariant() switch { "pt" => v, "in" => v * 72, "cm" => v * 72 / 2.54, "mm" => v * 72 / 25.4, "px" => v * 0.75, "pc" or "pi" => v * 12, "emu" => v / Units.EmuPerPoint, _ => v * unit };
    }

    /// <summary>"0.5", "50%", "32768f" (65536ths) as a fraction.</summary>
    public static double? Fraction(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();
        var (text, by) = s[^1] switch { 'f' => (s[..^1], 1 / 65536.0), '%' => (s[..^1], 0.01), _ => (s, 1.0) };
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v * by : null;
    }

    /// <summary>Degrees: "45", or "2949120fd" (65536ths of a degree).</summary>
    public static double Angle(string? s)
    {
        if (s is null) return 0;
        var fine = s.EndsWith("fd", StringComparison.Ordinal);
        return double.TryParse(fine ? s[..^2] : s.Replace("deg", "", StringComparison.Ordinal), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? fine ? v / 65536 : v : 0;
    }

    /// <summary>"#4472c4 [3204]", "#abc", "red", "fill darken(118)" (relative to <paramref name="fill"/>); null for "none" and unknown names.</summary>
    public static Rgba? Color(string? s, Rgba? fill = null)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();
        if (s.StartsWith("fill ", StringComparison.OrdinalIgnoreCase))
        {
            if (fill is not { } f) return null;
            int open = s.IndexOf('('), close = s.IndexOf(')');
            if (open < 0 || close < open || !double.TryParse(s.AsSpan(open + 1, close - open - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out var n)) return f;
            var k = Math.Clamp(n / 255, 0, 1);
            return s.Contains("darken", StringComparison.OrdinalIgnoreCase) ? Rgba.From(f.R / 255.0 * k, f.G / 255.0 * k, f.B / 255.0 * k)
                : s.Contains("lighten", StringComparison.OrdinalIgnoreCase) ? Rgba.From(1 - (1 - f.R / 255.0) * k, 1 - (1 - f.G / 255.0) * k, 1 - (1 - f.B / 255.0) * k) : f;
        }
        var word = s.Split(' ')[0];
        if (word.StartsWith('#') && word.Length == 4) word = $"#{word[1]}{word[1]}{word[2]}{word[2]}{word[3]}{word[3]}";
        if (Rgba.Parse(word) is { } c) return c;
        return word.ToLowerInvariant() switch
        {
            "none" => null, "window" or "buttonhighlight" or "infobackground" => Rgba.White, "windowtext" or "menutext" or "captiontext" or "buttontext" => Rgba.Black, "buttonface" => new Rgba(0xFFF0F0F0),
            "buttonshadow" => new Rgba(0xFFA0A0A0), "highlight" => new Rgba(0xFF0078D7), _ => PresetColors.Get(word),
        };
    }

    /// <summary>The DrawingML name of a VML shape type number (o:spt), for shapes whose v:shapetype the file does not repeat.</summary>
    public static string? PresetOf(int type) => type switch
    {
        1 or 75 or 202 or 136 => "rect", 2 => "roundRect", 3 => "ellipse", 4 => "diamond", 5 => "triangle", 6 => "rtTriangle", 7 => "parallelogram", 8 => "trapezoid", 9 => "hexagon", 10 => "octagon", 11 => "plus", 12 => "star5",
        13 => "rightArrow", 15 => "homePlate", 16 => "cube", 19 => "arc", 20 => "line", 21 => "plaque", 22 => "can", 23 => "donut", 32 => "straightConnector1", 33 => "bentConnector2", 34 => "bentConnector3", 35 => "bentConnector4",
        36 => "bentConnector5", 37 => "curvedConnector2", 38 => "curvedConnector3", 39 => "curvedConnector4", 40 => "curvedConnector5", 55 => "chevron", 56 => "pentagon", 57 => "noSmoking", 58 => "star8", 59 => "star16", 60 => "star32",
        61 => "wedgeRectCallout", 62 => "wedgeRoundRectCallout", 63 => "wedgeEllipseCallout", 64 => "wave", 65 => "foldedCorner", 66 => "leftArrow", 67 => "downArrow", 68 => "upArrow", 69 => "leftRightArrow", 70 => "upDownArrow",
        71 => "irregularSeal1", 72 => "irregularSeal2", 73 => "lightningBolt", 74 => "heart", 76 => "quadArrow", 77 => "leftArrowCallout", 78 => "rightArrowCallout", 79 => "upArrowCallout", 80 => "downArrowCallout",
        81 => "leftRightArrowCallout", 82 => "upDownArrowCallout", 83 => "quadArrowCallout", 84 => "bevel", 85 => "leftBracket", 86 => "rightBracket", 87 => "leftBrace", 88 => "rightBrace", 89 => "leftUpArrow", 90 => "bentUpArrow",
        91 => "bentArrow", 92 => "star24", 93 => "stripedRightArrow", 94 => "notchedRightArrow", 95 => "blockArc", 96 => "smileyFace", 97 => "verticalScroll", 98 => "horizontalScroll", 99 => "circularArrow", 101 => "uturnArrow",
        102 => "curvedRightArrow", 103 => "curvedLeftArrow", 104 => "curvedUpArrow", 105 => "curvedDownArrow", 106 => "cloudCallout", 107 => "ellipseRibbon", 108 => "ellipseRibbon2", 109 => "flowChartProcess", 110 => "flowChartDecision",
        111 => "flowChartInputOutput", 112 => "flowChartPredefinedProcess", 113 => "flowChartInternalStorage", 114 => "flowChartDocument", 115 => "flowChartMultidocument", 116 => "flowChartTerminator", 117 => "flowChartPreparation",
        118 => "flowChartManualInput", 119 => "flowChartManualOperation", 120 => "flowChartConnector", 121 => "flowChartPunchedCard", 122 => "flowChartPunchedTape", 123 => "flowChartSummingJunction", 124 => "flowChartOr",
        125 => "flowChartCollate", 126 => "flowChartSort", 127 => "flowChartExtract", 128 => "flowChartMerge", 129 => "flowChartOfflineStorage", 130 => "flowChartOnlineStorage", 131 => "flowChartMagneticTape", 132 => "flowChartMagneticDisk",
        133 => "flowChartMagneticDrum", 134 => "flowChartDisplay", 135 => "flowChartDelay", 176 => "flowChartAlternateProcess", 177 => "flowChartOffpageConnector", 182 => "leftRightUpArrow", 183 => "sun", 184 => "moon",
        185 => "bracketPair", 186 => "bracePair", 187 => "star4", 188 => "doubleWave", _ => null,
    };

    // ───────────── formulas and paths ─────────────

    /// <summary>
    /// The outline of a VML path for a size in points. <paramref name="formulas"/>: the eqn of every v:f in order;
    /// <paramref name="adjusts"/>: the adj values (missing ones are 0).
    /// </summary>
    public static ShapeOutline Outline(string path, IReadOnlyList<string> formulas, IReadOnlyList<double> adjusts, (double W, double H) coordSize, (double X, double Y) coordOrigin, double width, double height, string? textRect = null)
    {
        double cw = coordSize.W > 0 ? coordSize.W : 1000, ch = coordSize.H > 0 ? coordSize.H : 1000;
        var f = new double[formulas.Count];
        for (var i = 0; i < f.Length; i++) f[i] = Evaluate(formulas[i], f, adjusts, cw, ch);

        var paths = new List<OutlinePath>();
        var pen = NewPen();
        bool filled = true, stroked = true;
        var p = new List<double>();
        var at = 0;
        while (at < path.Length)
        {
            var c = path[at];
            if (!char.IsAsciiLetter(c)) { at++; continue; }
            // nf ns ae al at ar wa wr qx qy qb ha… have two letters, the others stand alone
            var command = c is 'n' or 'a' or 'w' or 'q' or 'h' && at + 1 < path.Length ? path.Substring(at, 2) : c.ToString();
            at += command.Length;
            Parameters();
            Run(command);
        }
        Flush();

        var text = new BoxD(0, 0, width, height);
        if (textRect is not null)
        {
            var r = textRect.Split(';')[0].Split(',').Select(v => Value(v, f, adjusts, cw, ch)).ToArray();
            if (r.Length == 4) text = new BoxD((r[0] - coordOrigin.X) / cw * width, (r[1] - coordOrigin.Y) / ch * height, (r[2] - coordOrigin.X) / cw * width, (r[3] - coordOrigin.Y) / ch * height);
        }
        return new ShapeOutline(paths, text);

        PathPen NewPen() => new(width / cw, height / ch);

        void Flush()
        {
            if (pen.Steps.Count > 0) paths.Add(new OutlinePath(filled ? PathShade.Normal : PathShade.None, stroked, pen.Steps));
            pen = NewPen();
            (filled, stroked) = (true, true);
        }

        // "0,21600", "0 21600", ",21600" and "@0,," — commas separate, an empty place is 0
        void Parameters()
        {
            p.Clear();
            bool valueOpen = false, commaLast = false;
            while (at < path.Length)
            {
                var c = path[at];
                if (c == ',')
                {
                    if (!valueOpen) p.Add(0);
                    (valueOpen, commaLast) = (false, true);
                    at++;
                }
                else if (c is '@' or '#' or '-' or '.' or '+' || char.IsAsciiDigit(c))
                {
                    var from = at++;
                    while (at < path.Length && (char.IsAsciiDigit(path[at]) || path[at] == '.')) at++;
                    p.Add(Value(path[from..at], f, adjusts, cw, ch));
                    (valueOpen, commaLast) = (true, false);
                }
                else if (char.IsWhiteSpace(c)) at++;
                else break;
            }
            if (commaLast) p.Add(0);
        }

        void Run(string command)
        {
            double X(int i) => (i < p.Count ? p[i] : 0) - coordOrigin.X;
            double Y(int i) => (i < p.Count ? p[i] : 0) - coordOrigin.Y;
            double D(int i) => i < p.Count ? p[i] : 0;
            var (px, py) = pen.At;
            switch (command)
            {
                case "m": pen.Move(X(0), Y(1)); break;
                case "t": pen.Move(px + D(0), py + D(1)); break;
                case "l": for (var i = 0; i + 1 < p.Count; i += 2) pen.Line(X(i), Y(i + 1)); break;
                case "r":
                    for (var i = 0; i + 1 < p.Count; i += 2) { var (x, y) = pen.At; pen.Line(x + D(i), y + D(i + 1)); }
                    break;
                case "c": for (var i = 0; i + 5 < p.Count; i += 6) pen.Cubic(X(i), Y(i + 1), X(i + 2), Y(i + 3), X(i + 4), Y(i + 5)); break;
                case "v":
                    for (var i = 0; i + 5 < p.Count; i += 6) { var (x, y) = pen.At; pen.Cubic(x + D(i), y + D(i + 1), x + D(i + 2), y + D(i + 3), x + D(i + 4), y + D(i + 5)); }
                    break;
                case "x": pen.Close(); break;
                case "e": Flush(); break;
                case "nf": filled = false; break;
                case "ns": stroked = false; break;
                case "qx" or "qy":
                {
                    // quarters of an ellipse, leaving along x and along y in turns
                    var alongX = command == "qx";
                    for (var i = 0; i + 1 < p.Count; i += 2, alongX = !alongX)
                    {
                        const double k = 0.5522847498;
                        var (x0, y0) = pen.At;
                        double x = X(i), y = Y(i + 1);
                        if (alongX) pen.Cubic(x0 + (x - x0) * k, y0, x, y - (y - y0) * k, x, y);
                        else pen.Cubic(x0, y0 + (y - y0) * k, x - (x - x0) * k, y, x, y);
                    }
                    break;
                }
                case "qb":
                    for (var i = 0; i + 3 < p.Count; i += 2)
                    {
                        // several control points in a row: the curve passes the middle between two of them
                        var last = i + 5 >= p.Count;
                        double cx = X(i), cy = Y(i + 1), nx = X(i + 2), ny = Y(i + 3);
                        pen.Quad(cx, cy, last ? nx : (cx + nx) / 2, last ? ny : (cy + ny) / 2);
                        if (last) break;
                    }
                    break;
                case "ae" or "al":
                    for (var i = 0; i + 5 < p.Count; i += 6)
                    {
                        double a = -D(i + 4) / 65536 * Math.PI / 180, sweep = -D(i + 5) / 65536 * Math.PI / 180, x = X(i) + D(i + 2) * Math.Cos(a), y = Y(i + 1) + D(i + 3) * Math.Sin(a);
                        if (command == "al" || pen.Steps.Count == 0) pen.Move(x, y);
                        else pen.Line(x, y);
                        pen.ArcAround(X(i), Y(i + 1), D(i + 2), D(i + 3), a, sweep);
                    }
                    break;
                case "at" or "ar" or "wa" or "wr":
                    for (var i = 0; i + 7 < p.Count; i += 8)
                    {
                        double cx = (X(i) + X(i + 2)) / 2, cy = (Y(i + 1) + Y(i + 3)) / 2, rx = Math.Abs(X(i + 2) - X(i)) / 2, ry = Math.Abs(Y(i + 3) - Y(i + 1)) / 2;
                        if (rx == 0 || ry == 0) continue;
                        double a = Math.Atan2((Y(i + 5) - cy) / ry, (X(i + 4) - cx) / rx), b = Math.Atan2((Y(i + 7) - cy) / ry, (X(i + 6) - cx) / rx), sweep = b - a;
                        var clockwise = command[0] == 'w';
                        if (clockwise && sweep <= 1e-9) sweep += 2 * Math.PI;
                        if (!clockwise && sweep >= -1e-9) sweep -= 2 * Math.PI;
                        double x = cx + rx * Math.Cos(a), y = cy + ry * Math.Sin(a);
                        if (command[1] == 'r' || pen.Steps.Count == 0) pen.Move(x, y);
                        else pen.Line(x, y);
                        pen.ArcAround(cx, cy, rx, ry, a, sweep);
                    }
                    break;
            }
        }
    }

    private static double Value(string s, double[] f, IReadOnlyList<double> adjusts, double w, double h)
    {
        s = s.Trim();
        if (s.Length == 0) return 0;
        if (s[0] is '@' or '#')
        {
            if (!int.TryParse(s.AsSpan(1), NumberStyles.None, CultureInfo.InvariantCulture, out var i)) return 0;
            return s[0] == '@' ? i < f.Length ? f[i] : 0 : i < adjusts.Count ? adjusts[i] : 0;
        }
        return s switch
        {
            "width" => w, "height" => h, "xcenter" => w / 2, "ycenter" => h / 2, "xlimo" or "ylimo" => 0, "lineDrawn" or "hasstroke" or "hasfill" => 1, "pixelLineWidth" => 1, "pixelWidth" => w, "pixelHeight" => h,
            _ => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : 0,
        };
    }

    private static double Evaluate(string eqn, double[] f, IReadOnlyList<double> adjusts, double w, double h)
    {
        var t = eqn.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (t.Length == 0) return 0;
        double a = V(1), b = V(2), c = V(3);
        var r = t[0] switch
        {
            "val" => a, "sum" => a + b - c, "sub" => a - b, "prod" or "product" => c == 0 ? t.Length > 3 ? 0 : a * b : a * b / c, "mid" => (a + b) / 2, "abs" => Math.Abs(a), "min" => Math.Min(a, b), "max" => Math.Max(a, b), "if" => a > 0 ? b : c,
            "mod" => Math.Sqrt(a * a + b * b + c * c), "atan2" => Math.Atan2(b, a) * 180 / Math.PI * 65536, "sin" => a * Math.Sin(Rad(b)), "cos" => a * Math.Cos(Rad(b)), "tan" => a * Math.Tan(Rad(b)),
            "cosatan2" => a * Math.Cos(Math.Atan2(c, b)), "sinatan2" => a * Math.Sin(Math.Atan2(c, b)), "sqrt" => Math.Sqrt(Math.Max(a, 0)), "sumangle" => a + b * 65536 - c * 65536, "ellipse" => b == 0 ? 0 : c * Math.Sqrt(Math.Max(0, 1 - a / b * (a / b))), _ => 0,
        };
        return double.IsFinite(r) ? r : 0;

        double V(int i) => i < t.Length ? Value(t[i], f, adjusts, w, h) : 0;

        static double Rad(double fd) => fd / 65536 * Math.PI / 180;
    }

    /// <summary>"21600,10800" as a pair; what is missing keeps the given values.</summary>
    public static (double, double) Pair(string? s, double first, double second)
    {
        var p = (s ?? "").Split(',');
        return (Of(0, first), Of(1, second));

        double Of(int i, double otherwise) => i < p.Length && double.TryParse(p[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : otherwise;
    }
}
