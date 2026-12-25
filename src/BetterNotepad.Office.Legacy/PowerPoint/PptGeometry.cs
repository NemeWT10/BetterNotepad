using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>The outline of a shape: a preset with its handles, or a path of its own.</summary>
internal static class PptGeometry
{
    private const double Unit = 21600;

    private static readonly string[] Buttons = ["Blank", "Home", "Help", "Information", "ForwardNext", "BackPrevious", "End", "Beginning", "Return", "Document", "Sound", "Movie"];

    private static readonly string[] Warps =
    [
        "textPlain", "textStop", "textTriangle", "textTriangleInverted", "textChevron", "textChevronInverted", "textRingInside", "textRingOutside", "textArchUp", "textArchDown", "textCircle", "textButton",
        "textArchUpPour", "textArchDownPour", "textCirclePour", "textButtonPour", "textCurveUp", "textCurveDown", "textCascadeUp", "textCascadeDown", "textWave1", "textWave2", "textDoubleWave1", "textWave4",
        "textInflate", "textDeflate", "textInflateBottom", "textDeflateBottom", "textInflateTop", "textDeflateTop", "textDeflateInflate", "textDeflateInflateDeflate", "textFadeRight", "textFadeLeft",
        "textFadeUp", "textFadeDown", "textSlantUp", "textSlantDown", "textCanUp", "textCanDown",
    ];

    /// <summary>The form letters of WordArt are bent into; null for ordinary shapes.</summary>
    public static string? Warp(int type) => type is >= 136 and <= 175 ? Warps[type - 136] : null;

    /// <summary>The old trapezoid stands on its short side.</summary>
    public static bool IsUpsideDown(int type) => type == 8;

    public static string Write(int type, EscherOptions o, long width, long height)
    {
        if (type is 0 or 100 && Path(o, width, height) is { } own) return own;
        if (Warp(type) is not null || type is 75 or 201 or 202) return Preset("rect", "");
        if (type is >= 189 and <= 200) return Preset("actionButton" + Buttons[type - 189], "");
        if (type is >= 178 and <= 181) type = 47;
        var name = ShapeXml.Preset(type);
        return Preset(name, Handles(name, o, Math.Max(1, width), Math.Max(1, height)));
    }

    private static string Preset(string name, string handles) => $"<a:prstGeom prst=\"{name}\"><a:avLst>{handles}</a:avLst></a:prstGeom>".Replace("<a:avLst></a:avLst>", "<a:avLst/>", StringComparison.Ordinal);

    /// <summary>
    /// The handles: the old ones are places on a square of 21600, the new ones mostly parts of the shorter side. Nothing is
    /// written for shapes that have none or keep their usual form.
    /// </summary>
    private static string Handles(string name, EscherOptions o, double width, double height)
    {
        double shorter = Math.Min(width, height), w = width / shorter, h = height / shorter;
        double A(int number, double usual) => o.Has(0x146 + number) ? o.Get(0x146 + number) : usual;
        static string One(string name, double v) => $"<a:gd name=\"{name}\" fmla=\"val {((long)Math.Round(Math.Clamp(v, -20000, 20000) * 100000)).S()}\"/>";
        static string All(params double[] v) => string.Concat(v.Select((x, i) => One("adj" + (i + 1).S(), x)));
        static string Angle(string name, double degrees) => $"<a:gd name=\"{name}\" fmla=\"val {(((long)Math.Round(degrees * 60000) % 21600000 + 21600000) % 21600000).S()}\"/>";
        // from the left or top edge, from the right or bottom edge, and the width of a middle part
        double L(int number, double usual) => A(number, usual) / Unit;
        double R(int number, double usual) => (Unit - A(number, usual)) / Unit;
        double M(int number, double usual) => (Unit / 2 - A(number, usual)) * 2 / Unit;
        double C(int number, double usual) => (Unit / 2 - A(number, usual)) / Unit;
        switch (name)
        {
            case "roundRect" or "plaque" or "bracketPair": return One("adj", L(1, 3600));
            case "plus" or "cube" or "can" or "sun": return One("adj", L(1, 5400));
            case "octagon": return One("adj", L(1, 6326));
            case "bevel" or "verticalScroll" or "horizontalScroll" or "noSmoking": return One("adj", L(1, 2700));
            case "bracePair": return One("adj", L(1, 1800));
            case "donut": return One("adj", L(1, 5400));
            case "moon": return One("adj", L(1, 10800));
            case "triangle": return One("adj", L(1, 10800));
            case "foldedCorner": return One("adj", R(1, 18900));
            case "parallelogram" or "trapezoid": return One("adj", L(1, 5400) * w);
            case "hexagon": return One("adj", L(1, 5400) * w) + "<a:gd name=\"vf\" fmla=\"val 115470\"/>";
            case "homePlate" or "chevron": return One("adj", R(1, 16200) * w);
            case "star4": return One("adj", C(1, 8100));
            case "star8" or "star16" or "star24" or "star32": return One("adj", C(1, 2700));
            case "rightArrow" or "notchedRightArrow" or "stripedRightArrow": return All(M(2, 5400), R(1, 16200) * w);
            case "leftArrow": return All(M(2, 5400), L(1, 5400) * w);
            case "downArrow": return All(M(2, 5400), R(1, 16200) * h);
            case "upArrow": return All(M(2, 5400), L(1, 5400) * h);
            case "leftRightArrow": return All(M(2, 5400), L(1, 4320) * w);
            case "upDownArrow": return All(M(1, 5400), L(2, 4320) * h);
            case "wedgeRectCallout" or "wedgeEllipseCallout" or "cloudCallout": return All(-C(1, 1350), -C(2, 25920));
            case "wedgeRoundRectCallout": return All(-C(1, 1350), -C(2, 25920), 0.16667);
            case "wave": return All(L(1, 2809), -C(2, 10800));
            case "doubleWave": return All(L(1, 1404), -C(2, 10800));
            case "callout1" or "accentCallout1" or "borderCallout1" or "accentBorderCallout1": return All(L(4, 4050), L(3, -1800), L(2, 24300), L(1, -8280));
            case "callout2" or "accentCallout2" or "borderCallout2" or "accentBorderCallout2": return All(L(6, 4050), L(5, -1800), L(4, 4050), L(3, -3600), L(2, 24300), L(1, -10080));
            case "callout3" or "accentCallout3" or "borderCallout3" or "accentBorderCallout3":
                return All(L(8, 4050), L(7, 23400), L(6, 4050), L(5, 25200), L(4, 21600), L(3, 25200), L(2, 24400), L(1, 23400));
            case "ribbon": return All(L(2, 2700), M(1, 5400));
            case "ribbon2": return All(R(2, 18900), M(1, 5400));
            case "ellipseRibbon": return All(L(2, 5400), M(1, 5400), R(3, 18900));
            case "ellipseRibbon2": return All(R(2, 16200), M(1, 5400), L(3, 2700));
            case "leftArrowCallout": return All(M(4, 8100) * h, C(2, 5400) * h, L(3, 3600) * w, R(1, 7200));
            case "rightArrowCallout": return All(M(4, 8100) * h, C(2, 5400) * h, R(3, 18000) * w, L(1, 14400));
            case "upArrowCallout": return All(M(4, 8100) * w, C(2, 5400) * w, L(3, 3600) * h, R(1, 7200));
            case "downArrowCallout": return All(M(4, 8100) * w, C(2, 5400) * w, R(3, 18000) * h, L(1, 14400));
            case "leftRightArrowCallout": return All(M(4, 8100) * h, C(2, 5400) * h, L(3, 2700) * w, M(1, 5400));
            case "upDownArrowCallout": return All(M(4, 8100) * w, C(1 + 1, 5400) * w, L(3, 2700) * h, M(1, 5400));
            case "quadArrowCallout": return All(M(4, 9450), C(2, 8100), L(3, 2700), M(1, 5400));
            case "quadArrow": return All(M(2, 8640), C(1, 6480), L(3, 4320));
            case "leftBracket" or "rightBracket": return One("adj", L(1, 1800) * h);
            case "leftBrace" or "rightBrace": return All(L(1, 1800) * h, L(2, 10800));
            case "smileyFace": return One("adj", (A(1, 17520) - 16515) / Unit);
            case "curvedRightArrow": return All(Stem(h), R(1, 12960) * h, R(3, 14400) * w);
            case "curvedLeftArrow": return All(Stem(h), R(1, 12960) * h, L(3, 7200) * w);
            case "curvedUpArrow": return All(Stem(w), R(1, 12960) * w, L(3, 7200) * h);
            case "curvedDownArrow": return All(Stem(w), R(1, 12960) * w, R(3, 14400) * h);
            case "leftUpArrow": return All((2 * A(2, 18514) - A(1, 9257) - Unit) / Unit, R(1, 9257) / 2, L(3, 6171));
            case "bentUpArrow": return All((2 * A(2, 18514) - A(1, 9257) - Unit) / Unit * w, R(1, 9257) / 2 * w, L(3, 7200) * h);
            case "bentArrow": return All((6079 - A(2, 2912)) * 2 / Unit * h, 6079 / Unit * h, R(1, 15126) * w, 0.4375);
            case "arc":
                double from = A(1, -90 * 65536) / 65536, to = A(2, 0) / 65536;
                return Angle("adj1", from) + Angle("adj2", to);
            case "blockArc":
                var start = A(1, 180 * 65536) / 65536;
                return Angle("adj1", start) + Angle("adj2", 180 - start) + One("adj3", C(2, 5400));
            case "bentConnector3" or "curvedConnector3": return One("adj1", L(1, 10800));
            case "bentConnector4" or "curvedConnector4": return All(L(1, 10800), L(2, 10800));
            case "bentConnector5" or "curvedConnector5": return All(L(1, 10800), L(2, 10800), L(3, 10800));
            default: return "";
        }

        double Stem(double side) => (2 * A(2, 19440) - A(1, 12960) - Unit) / Unit * side;
    }

    // ───────────── own paths ─────────────

    /// <summary>A shape drawn by hand: its points and how they are joined. Null when it has none.</summary>
    private static string? Path(EscherOptions o, long wide, long high)
    {
        long left = o.Get(0x140), top = o.Get(0x141), width = o.Get(0x142, 21600) - left, height = o.Get(0x143, 21600) - top;
        // a line drawn by hand may have no height
        if (width < 0 || height < 0 || width > int.MaxValue || height > int.MaxValue) return null;
        var points = Points(o, left, top, width, height);
        if (points.Count < 2) return null;
        (long X, long Y) P(int i) => ((long)Math.Round(points[i].X - left), (long)Math.Round(points[i].Y - top));
        string Point(int i) => $"<a:pt x=\"{P(i).X.S()}\" y=\"{P(i).Y.S()}\"/>";

        StringBuilder all = new(), path = new();
        bool filled = true, drawn = true, open = false;
        void Finish()
        {
            if (path.Length > 0)
                all.Append($"<a:path w=\"{width.S()}\" h=\"{height.S()}\"{(filled ? "" : " fill=\"none\"")}{(drawn ? "" : " stroke=\"0\"")}>{path}</a:path>");
            path.Clear();
            (filled, drawn, open) = (true, true, false);
        }
        void Begin(int i)
        {
            if (!open) path.Append($"<a:moveTo>{Point(i)}</a:moveTo>");
            open = true;
        }

        var joins = o.Data(0x146).Span;
        var count = joins.Length < 6 ? 0 : Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(joins), (joins.Length - 6) / 2);
        var at = 0;
        if (count == 0)
        {
            // the simple kinds: lines or curves, closed or not
            var kind = o.Get(0x144, 1);
            Begin(at++);
            if (kind is 2 or 3) for (; at + 2 < points.Count; at += 3) path.Append($"<a:cubicBezTo>{Point(at)}{Point(at + 1)}{Point(at + 2)}</a:cubicBezTo>");
            else while (at < points.Count) path.Append($"<a:lnTo>{Point(at++)}</a:lnTo>");
            if (kind is 1 or 3) path.Append("<a:close/>");
        }
        for (var i = 0; i < count; i++)
        {
            int join = BinaryPrimitives.ReadUInt16LittleEndian(joins[(6 + i * 2)..]), times = join & 0x1FFF;
            switch (join >> 13)
            {
                case 0:
                    for (times = Math.Max(1, times); times > 0 && at < points.Count; times--, at++)
                    {
                        if (open) path.Append($"<a:lnTo>{Point(at)}</a:lnTo>");
                        else Begin(at);
                    }
                    break;
                case 1:
                    for (times = Math.Max(1, times); times > 0 && at + 2 < points.Count; times--, at += 3)
                    {
                        Begin(at);
                        path.Append($"<a:cubicBezTo>{Point(at)}{Point(at + 1)}{Point(at + 2)}</a:cubicBezTo>");
                    }
                    break;
                case 2 when at < points.Count:
                    path.Append($"<a:moveTo>{Point(at++)}</a:moveTo>");
                    open = true;
                    break;
                case 3:
                    if (open) path.Append("<a:close/>");
                    open = false;
                    break;
                case 4: Finish(); break;
                case 5: Special(join >> 8 & 31, Math.Max(1, join & 0xFF)); break;
            }
        }
        Finish();
        return all.Length == 0 ? null : $"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst>{all}</a:pathLst></a:custGeom>";

        void Special(int kind, int used)
        {
            switch (kind)
            {
                case 1 or 2: // part of an ellipse: middle, radii, angles
                    for (; used >= 3 && at + 2 < points.Count; used -= 3, at += 3)
                    {
                        var (cx, cy) = (points[at].X - left, points[at].Y - top);
                        var (rx, ry) = points[at + 1];
                        double from = points[at + 2].X / 65536, sweep = points[at + 2].Y / 65536;
                        Arc(cx, cy, Math.Abs(rx), Math.Abs(ry), from, Math.Clamp(sweep, -360, 360), kind == 1);
                    }
                    break;
                case 3 or 4 or 5 or 6: // part of the ellipse in a box, from the ray through one point to that through another
                    for (; used >= 4 && at + 3 < points.Count; used -= 4, at += 4)
                    {
                        double l = points[at].X - left, t = points[at].Y - top, r = points[at + 1].X - left, b = points[at + 1].Y - top;
                        double cx = (l + r) / 2, cy = (t + b) / 2, rx = Math.Abs(r - l) / 2, ry = Math.Abs(b - t) / 2;
                        if (rx == 0 || ry == 0) continue;
                        double Of(int i) => Math.Atan2((points[i].Y - top - cy) / ry, (points[i].X - left - cx) / rx) * 180 / Math.PI;
                        double from = Of(at + 2), sweep = Of(at + 3) - from;
                        if (kind >= 5 && sweep <= 0) sweep += 360;
                        if (kind < 5 && sweep >= 0) sweep -= 360;
                        Arc(cx, cy, rx, ry, from, sweep, kind is 3 or 5);
                    }
                    break;
                case 7 or 8: // quarters of ellipses, leaving level and upright by turns
                    var level = kind == 7;
                    for (; used > 0 && at < points.Count && at > 0; used--, at++, level = !level)
                    {
                        var (a, b) = (P(at - 1), P(at));
                        const double round = 0.5522847;
                        var (x1, y1) = level ? (a.X + (b.X - a.X) * round, (double)a.Y) : (a.X, a.Y + (b.Y - a.Y) * round);
                        var (x2, y2) = level ? (b.X, b.Y - (b.Y - a.Y) * round) : (b.X - (b.X - a.X) * round, (double)b.Y);
                        Curve(x1, y1, x2, y2, b.X, b.Y);
                    }
                    break;
                case 9:
                    for (; used >= 2 && at + 1 < points.Count; used -= 2, at += 2)
                    {
                        Begin(at);
                        path.Append($"<a:quadBezTo>{Point(at)}{Point(at + 1)}</a:quadBezTo>");
                    }
                    break;
                case 10: filled = false; break;
                case 11: drawn = false; break;
            }
        }

        void Curve(double x1, double y1, double x2, double y2, double x, double y)
        {
            static string Pt(double x, double y) => $"<a:pt x=\"{((long)Math.Round(x)).S()}\" y=\"{((long)Math.Round(y)).S()}\"/>";
            if (!open) path.Append($"<a:moveTo>{Pt(x1, y1)}</a:moveTo>");
            open = true;
            path.Append($"<a:cubicBezTo>{Pt(x1, y1)}{Pt(x2, y2)}{Pt(x, y)}</a:cubicBezTo>");
        }

        void Arc(double cx, double cy, double rx, double ry, double from, double sweep, bool joined)
        {
            var parts = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweep) / 90));
            double step = sweep / parts * Math.PI / 180, a = from * Math.PI / 180, k = 4.0 / 3 * Math.Tan(step / 4);
            var (x, y) = (cx + rx * Math.Cos(a), cy + ry * Math.Sin(a));
            path.Append(open && joined ? "<a:lnTo>" : "<a:moveTo>").Append($"<a:pt x=\"{((long)Math.Round(x)).S()}\" y=\"{((long)Math.Round(y)).S()}\"/>").Append(open && joined ? "</a:lnTo>" : "</a:moveTo>");
            open = true;
            for (var i = 0; i < parts; i++)
            {
                double b = a + step, ex = cx + rx * Math.Cos(b), ey = cy + ry * Math.Sin(b);
                Curve(x - rx * k * Math.Sin(a), y + ry * k * Math.Cos(a), ex + rx * k * Math.Sin(b), ey - ry * k * Math.Cos(b), ex, ey);
                (a, x, y) = (b, ex, ey);
            }
        }
    }

    private static List<(double X, double Y)> Points(EscherOptions o, long left, long top, long width, long height)
    {
        var d = o.Data(0x145).Span;
        var list = new List<(double, double)>();
        if (d.Length < 6) return list;
        int count = BinaryPrimitives.ReadUInt16LittleEndian(d), size = BinaryPrimitives.ReadUInt16LittleEndian(d[4..]) is 0xFFF0 or 4 ? 4 : 8;
        double[]? guides = null;
        for (var i = 0; i < count && 6 + (i + 1) * size <= d.Length; i++)
        {
            var p = d.Slice(6 + i * size, size);
            var (x, y) = size == 4 ? (BinaryPrimitives.ReadInt16LittleEndian(p), BinaryPrimitives.ReadInt16LittleEndian(p[2..])) : (BinaryPrimitives.ReadInt32LittleEndian(p), BinaryPrimitives.ReadInt32LittleEndian(p[4..]));
            double Of(int v)
            {
                if (size == 4 || (uint)v is < 0x80000000 or > 0x8000FFFF) return v;
                guides ??= Guides(o, left, top, width, height);
                return (v & 0xFFFF) < guides.Length ? guides[v & 0xFFFF] : 0;
            }
            list.Add((Of(x), Of(y)));
        }
        return list;
    }

    /// <summary>Values that are worked out by formulas from the handles and from each other.</summary>
    private static double[] Guides(EscherOptions o, long left, long top, long width, long height)
    {
        var d = o.Data(0x156).Span;
        if (d.Length < 6) return [];
        var values = new double[Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(d), (d.Length - 6) / 8)];
        for (var i = 0; i < values.Length; i++)
        {
            var g = d.Slice(6 + i * 8, 8);
            int kind = BinaryPrimitives.ReadUInt16LittleEndian(g);
            double Of(ReadOnlySpan<byte> from, bool named)
            {
                int raw = BinaryPrimitives.ReadUInt16LittleEndian(from);
                if (!named) return (short)raw;
                return raw switch
                {
                    0x140 => left, 0x141 => top, 0x142 => left + width, 0x143 => top + height, >= 0x147 and <= 0x14E => o.Get(raw), >= 0x400 when raw - 0x400 < i => values[raw - 0x400],
                    0x153 or 0x154 => o.Get(raw), 508 => o.Flag(0x1FF, 8, true) ? 1 : 0, 0x4F7 => width, 0x4F8 => height, 0x4FC => width, 0x4FD => height, _ => 0,
                };
            }
            double a = Of(g[2..], (kind & 0x2000) != 0), b = Of(g[4..], (kind & 0x4000) != 0), c = Of(g[6..], (kind & 0x8000) != 0);
            const double turn = 65536 * 180 / Math.PI;
            var v = (kind & 0x1FFF) switch
            {
                0 => a + b - c, 1 => c == 0 ? 0 : a * b / c, 2 => (a + b) / 2, 3 => Math.Abs(a), 4 => Math.Min(a, b), 5 => Math.Max(a, b), 6 => a > 0 ? b : c, 7 => Math.Sqrt(a * a + b * b + c * c),
                8 => Math.Atan2(b, a) * turn, 9 => a * Math.Sin(b / turn), 10 => a * Math.Cos(b / turn), 11 => a * Math.Cos(Math.Atan2(c, b)), 12 => a * Math.Sin(Math.Atan2(c, b)), 13 => Math.Sqrt(Math.Max(0, a)),
                14 => a + b * 65536 - c * 65536, 15 => b == 0 ? 0 : c * Math.Sqrt(Math.Max(0, 1 - a / b * (a / b))), 16 => a * Math.Tan(b / turn), _ => 0,
            };
            values[i] = double.IsFinite(v) ? Math.Clamp(v, -1e12, 1e12) : 0;
        }
        return values;
    }
}
