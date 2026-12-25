using System.Collections.Concurrent;

namespace BetterNotepad.Office.Drawing;

/// <summary>A yellow handle of a shape; points from the corner of the shape's box (not turned, not mirrored).</summary>
public readonly record struct ShapeHandle(double X, double Y);

/// <summary>
/// The yellow handles that change the proportions inside a shape: the size of an arrow's head, the roundness of corners, the tip of a
/// speech bubble. Where one stands follows from the adjust values; for the way back the value is looked for that brings the handle
/// closest to a point, so only the way there has to be written down.
/// </summary>
public static class ShapeHandles
{
    /// <summary>An adjust value a handle changes and between which values; without limits both are null.</summary>
    private readonly record struct Adjust(string Name, string? Min, string? Max);

    private sealed record Handle(Adjust[] Adjusts, string X, string Y);

    private sealed record Definition(IReadOnlyList<ShapeGeometry.Guide> Guides, Handle[] Handles);

    private const int Samples = 48;

    private static readonly ConcurrentDictionary<string, Definition> Parsed = new(StringComparer.Ordinal);

    /// <summary>The handles of a preset at a size in points; empty for shapes without any.</summary>
    public static IReadOnlyList<ShapeHandle> Of(string? preset, double width, double height, IReadOnlyDictionary<string, double>? adjusts = null)
    {
        if (preset is null || PresetShapes.Get(preset) is not { } g) return [];
        var d = DefinitionOf(preset);
        if (d.Handles.Length == 0) return [];
        var v = Values(g, d, width, height, adjusts);
        return [.. d.Handles.Select(h => Place(g, v, h, width, height)).Select(static p => new ShapeHandle(p.X, p.Y))];
    }

    /// <summary>The adjust values that bring a handle as close as possible to a point; only the ones that handle changes.</summary>
    public static IReadOnlyDictionary<string, double> Move(string preset, int handle, double x, double y, double width, double height, IReadOnlyDictionary<string, double>? adjusts = null)
    {
        var result = new Dictionary<string, double>(StringComparer.Ordinal);
        if (PresetShapes.Get(preset) is not { } g || DefinitionOf(preset) is not { } d || handle < 0 || handle >= d.Handles.Length || width <= 0 || height <= 0) return result;
        var h = d.Handles[handle];
        var now = new Dictionary<string, double>(StringComparer.Ordinal);
        foreach (var (name, value) in adjusts ?? new Dictionary<string, double>()) now[name] = value;
        var start = Values(g, d, width, height, adjusts);
        foreach (var a in h.Adjusts) now.TryAdd(a.Name, start[a.Name]);
        // of two values one mostly moves the handle across and the other up and down: a few turns settle both
        for (var turn = 0; turn < (h.Adjusts.Length > 1 ? 3 : 1); turn++)
            foreach (var a in h.Adjusts) now[a.Name] = a.Min is null ? Straight(a) : Closest(a);
        foreach (var a in h.Adjusts) result[a.Name] = Math.Round(now[a.Name]);
        return result;

        double Away(string name, double value)
        {
            now[name] = value;
            var p = Place(g, Values(g, d, width, height, now), h, width, height);
            return (p.X - x) * (p.X - x) + (p.Y - y) * (p.Y - y);
        }

        // the handle moves evenly with the value
        double Straight(Adjust a)
        {
            const double step = 10000;
            var from = now[a.Name];
            var p = Place(g, Values(g, d, width, height, now), h, width, height);
            now[a.Name] = from + step;
            var q = Place(g, Values(g, d, width, height, now), h, width, height);
            double dx = q.X - p.X, dy = q.Y - p.Y, length = dx * dx + dy * dy;
            return length < 1e-9 ? from : from + step * ((x - p.X) * dx + (y - p.Y) * dy) / length;
        }

        double Closest(Adjust a)
        {
            var v = Values(g, d, width, height, now);
            double min = v[a.Min!], max = v[a.Max!];
            if (max <= min) return min;
            double best = min, least = double.MaxValue, step = (max - min) / Samples;
            for (var i = 0; i <= Samples; i++)
                if (Away(a.Name, min + step * i) is var away && away < least) (best, least) = (min + step * i, away);
            double lo = Math.Max(min, best - step), hi = Math.Min(max, best + step);
            for (var i = 0; i < 40 && hi - lo > 0.5; i++)
            {
                double a1 = lo + (hi - lo) * 0.382, a2 = lo + (hi - lo) * 0.618;
                if (Away(a.Name, a1) <= Away(a.Name, a2)) hi = a2;
                else lo = a1;
            }
            var found = (lo + hi) / 2;
            return Away(a.Name, found) <= least ? found : best;
        }
    }

    private static Definition DefinitionOf(string preset) => Parsed.GetOrAdd(preset, static p => Parse(TextOf(p)));

    private static GuideValues Values(ShapeGeometry g, Definition d, double width, double height, IReadOnlyDictionary<string, double>? adjusts)
    {
        var v = g.Evaluate(width, height, adjusts);
        foreach (var x in d.Guides) v.Set(x.Name, GuideValues.Apply(x.Op, v[x.A], v[x.B], v[x.C]));
        return v;
    }

    private static (double X, double Y) Place(ShapeGeometry g, GuideValues v, Handle h, double width, double height) => g.Placed(v[h.X] / Units.EmuPerPoint, v[h.Y] / Units.EmuPerPoint, width, height);

    /// <summary>
    /// "name=op a b c;" formulas on top of the geometry's own, then handles with a comma between them: "adj min max @ x y"; two values
    /// of one handle stand behind each other, "* *" = without limits.
    /// </summary>
    private static Definition Parse(string text)
    {
        if (text.Length == 0) return new Definition([], []);
        var guides = new List<ShapeGeometry.Guide>();
        var at = text.LastIndexOf(';');
        if (at >= 0)
            foreach (var s in text[..at].Split(';'))
            {
                var eq = s.IndexOf('=');
                var f = s[(eq + 1)..].Split(' ', StringSplitOptions.RemoveEmptyEntries);
                guides.Add(new ShapeGeometry.Guide(s[..eq].Trim(), f[0], f[1], f.Length > 2 ? f[2] : "0", f.Length > 3 ? f[3] : "0"));
            }
        return new Definition(guides, [.. text[(at + 1)..].Split(',').Select(static s =>
        {
            var sides = s.Split('@');
            string[] a = sides[0].Split(' ', StringSplitOptions.RemoveEmptyEntries), p = sides[1].Split(' ', StringSplitOptions.RemoveEmptyEntries);
            return new Handle([.. a.Chunk(3).Select(static x => new Adjust(x[0], x[1] == "*" ? null : x[1], x[2] == "*" ? null : x[2]))], p[0], p[1]);
        })]);
    }

    private const string
        Corner = "adj 0 50000 @ x1 t",
        ArcEnd = "wte=sin wd2 enAng;hte=cos hd2 enAng;dxe=cat2 wd2 hte wte;dye=sat2 hd2 hte wte;xe=+- hc dxe 0;ye=+- vc dye 0;",
        ArcHandles = ArcEnd + "adj1 0 21599999 @ x1 y1,adj2 0 21599999 @ xe ye",
        Tip = "adj1 * * adj2 * * @ xPos yPos";

    private static string TextOf(string preset) => preset switch
    {
        // connectors: the parts between the ends
        "bentConnector3" => "adj1 * * @ x1 vc",
        "bentConnector4" => "hx=+/ x1 r 2;hy=*/ y2 1 2;adj1 * * @ x1 hy,adj2 * * @ hx y2",
        "bentConnector5" => "hx=+/ x1 x3 2;hy=*/ y2 1 2;ky=+/ y2 b 2;adj1 * * @ x1 hy,adj2 * * @ hx y2,adj3 * * @ x3 ky",
        "curvedConnector3" => "adj1 * * @ x2 vc",
        "curvedConnector4" => "adj1 * * @ x2 y1,adj2 * * @ x3 y4",
        "curvedConnector5" => "adj1 * * @ x3 y1,adj2 * * @ x1 y4,adj3 * * @ x6 y5",

        // basic shapes
        "triangle" => "adj 0 100000 @ x2 t",
        "parallelogram" or "trapezoid" => "adj 0 maxAdj @ x2 t",
        "nonIsoscelesTrapezoid" => "adj1 0 maxAdj @ x2 t,adj2 0 maxAdj @ x3 t",
        "hexagon" => "adj 0 maxAdj @ x1 t",
        "octagon" or "roundRect" or "plaque" or "plus" or "bevel" or "snip1Rect" or "round1Rect" => Corner,
        "teardrop" => "adj 0 200000 @ x1 t",
        "pie" or "chord" or "arc" => ArcHandles,
        "blockArc" => "adj1 0 21599999 @ x1 y1,adj2 0 21599999 adj3 0 50000 @ x2 y2",
        "donut" or "noSmoking" => "adj 0 50000 @ dr vc",
        "round2SameRect" or "snip2SameRect" => "adj1 0 50000 @ tx2 t,adj2 0 50000 @ bx1 b",
        "round2DiagRect" or "snipRoundRect" => "adj1 0 50000 @ x1 t,adj2 0 50000 @ x2 t",
        "snip2DiagRect" => "adj1 0 50000 @ lx1 t,adj2 0 50000 @ rx2 t",
        "cube" => "adj 0 100000 @ l y1",
        "can" => "adj 0 maxAdj @ hc y2",
        "frame" => "adj1 0 50000 @ x1 t",
        "halfFrame" or "corner" => "adj1 0 maxAdj1 @ l y1,adj2 0 maxAdj2 @ x1 t",
        "diagStripe" => "adj 0 100000 @ l y2",
        "foldedCorner" => "adj 0 50000 @ x1 b",
        "sun" => "adj 12500 46875 @ x19 vc",
        "moon" => "adj 0 87500 @ g0w vc",
        "smileyFace" => "adj -4653 4653 @ hc y4",

        // brackets
        "leftBracket" => "adj 0 maxAdj @ l y1",
        "rightBracket" => "adj 0 maxAdj @ r y1",
        "leftBrace" => "adj1 0 maxAdj1 @ hc y1,adj2 0 100000 @ l y3",
        "rightBrace" => "adj1 0 maxAdj1 @ hc y1,adj2 0 100000 @ r y3",
        "bracketPair" => "adj 0 50000 @ l x1",
        "bracePair" => "adj 0 25000 @ l x1",

        // arrows
        "rightArrow" => "adj1 0 100000 @ l y1,adj2 0 maxAdj2 @ x1 t",
        "notchedRightArrow" => "adj1 0 100000 @ l y1,adj2 0 maxAdj2 @ x2 t",
        "stripedRightArrow" => "adj1 0 100000 @ l y1,adj2 0 maxAdj2 @ x5 t",
        "leftArrow" => "adj1 0 100000 @ r y1,adj2 0 maxAdj2 @ x2 t",
        "upArrow" => "adj1 0 100000 @ x1 b,adj2 0 maxAdj2 @ l y2",
        "downArrow" => "adj1 0 100000 @ x1 t,adj2 0 maxAdj2 @ l y1",
        "leftRightArrow" => "adj1 0 100000 @ x3 y1,adj2 0 maxAdj2 @ x2 t",
        "upDownArrow" => "adj1 0 100000 @ x1 y3,adj2 0 maxAdj2 @ l y2",
        "quadArrow" or "leftRightUpArrow" => "adj1 0 maxAdj1 @ x3 x1,adj2 0 50000 @ x2 t,adj3 0 maxAdj3 @ r x1",
        "leftUpArrow" => "adj1 0 maxAdj1 @ x3 y3,adj2 0 50000 @ x2 t,adj3 0 maxAdj3 @ x3 x1",
        "bentUpArrow" => "adj1 0 50000 @ l y2,adj2 0 50000 @ x1 t,adj3 0 50000 @ x2 y1",
        "bentArrow" => "adj1 0 maxAdj1 @ th b,adj2 0 50000 @ r y4,adj3 0 50000 @ x4 t,adj4 0 maxAdj4 @ bd t",
        "uturnArrow" => "adj1 0 maxAdj1 @ th b,adj2 0 25000 @ x6 b,adj3 0 maxAdj3 @ x6 y4,adj4 0 maxAdj4 @ bd t,adj5 minAdj5 100000 @ r y5",
        "circularArrow" or "leftCircularArrow" or "leftRightCircularArrow" => "adj4 0 21599999 @ pxS pyS,adj3 0 21599999 @ sxE syE",
        "swooshArrow" => "adj1 1 75000 @ xF yF,adj2 0 maxAdj2 @ xB yB",
        "curvedRightArrow" or "curvedLeftArrow" or "curvedUpArrow" or "curvedDownArrow" => "adj1 0 a2 @ x1 y7,adj2 0 maxAdj2 @ r y6,adj3 0 maxAdj3 @ x1 b",
        "homePlate" => "adj 0 maxAdj @ x1 t",
        "chevron" => "adj 0 maxAdj @ x2 t",
        "rightArrowCallout" => "adj1 0 maxAdj1 @ x3 y2,adj2 0 maxAdj2 @ r y1,adj3 0 maxAdj3 @ x3 t,adj4 0 maxAdj4 @ x2 b",
        "leftArrowCallout" => "adj1 0 maxAdj1 @ x1 y2,adj2 0 maxAdj2 @ l y1,adj3 0 maxAdj3 @ x1 t,adj4 0 maxAdj4 @ x2 b",
        "upArrowCallout" => "adj1 0 maxAdj1 @ x2 y1,adj2 0 maxAdj2 @ x1 t,adj3 0 maxAdj3 @ r y1,adj4 0 maxAdj4 @ l y2",
        "downArrowCallout" => "adj1 0 maxAdj1 @ x2 y3,adj2 0 maxAdj2 @ x1 b,adj3 0 maxAdj3 @ r y3,adj4 0 maxAdj4 @ l y2",
        "leftRightArrowCallout" => "adj1 0 maxAdj1 @ x1 y2,adj2 0 maxAdj2 @ l y1,adj3 0 maxAdj3 @ x1 t,adj4 0 maxAdj4 @ x3 b",
        "upDownArrowCallout" => "adj1 0 maxAdj1 @ x2 y1,adj2 0 maxAdj2 @ x1 t,adj3 0 maxAdj3 @ r y1,adj4 0 maxAdj4 @ l y3",
        "quadArrowCallout" => "adj1 0 maxAdj1 @ x4 ah,adj2 0 50000 @ x3 t,adj3 0 maxAdj3 @ r ah,adj4 a1 maxAdj4 @ l y2",

        // stars and banners
        "star4" => "top=+- vc 0 ihd2;adj 0 50000 @ hc top",
        "star5" or "star7" => "top=+- svc 0 ihd2;adj 0 50000 @ hc top",
        "star6" or "star8" or "star10" or "star12" or "star16" or "star24" or "star32" => "top=+- vc 0 ihd2;adj 0 50000 @ hc top",
        "ribbon" or "ribbon2" => "adj1 0 33333 @ hc y2,adj2 25000 75000 @ x2 b",
        "ellipseRibbon" or "ellipseRibbon2" => "adj1 0 100000 @ hc qq,adj2 25000 75000 @ x2 b,adj3 minAdj3 a1 @ l dy1",
        "leftRightRibbon" => "adj1 0 maxAdj1 @ x4 ry2,adj2 0 maxAdj2 @ x1 t,adj3 0 33333 @ x3 ry2",
        "verticalScroll" or "horizontalScroll" => "adj 0 25000 @ l ch",
        "wave" => "sx=+- hc of2 0;adj1 0 20000 @ l y1,adj2 -10000 10000 @ sx b",
        "doubleWave" => "sx=+- hc of2 0;adj1 0 12500 @ l y1,adj2 -10000 10000 @ sx b",

        // callouts
        "wedgeRectCallout" or "wedgeRoundRectCallout" or "wedgeEllipseCallout" or "cloudCallout" => Tip,
        "callout1" or "borderCallout1" or "accentCallout1" or "accentBorderCallout1" => "adj1 * * adj2 * * @ x1 y1,adj3 * * adj4 * * @ x2 y2",
        "callout2" or "borderCallout2" or "accentCallout2" or "accentBorderCallout2" => "adj1 * * adj2 * * @ x1 y1,adj3 * * adj4 * * @ x2 y2,adj5 * * adj6 * * @ x3 y3",
        "callout3" or "borderCallout3" or "accentCallout3" or "accentBorderCallout3" => "adj1 * * adj2 * * @ x1 y1,adj3 * * adj4 * * @ x2 y2,adj5 * * adj6 * * @ x3 y3,adj7 * * adj8 * * @ x4 y4",

        // equation shapes
        "mathPlus" => "adj1 0 73490 @ l y2",
        "mathMinus" => "adj1 0 100000 @ l y1",
        "mathMultiply" => "adj1 0 51965 @ xA yA",
        "mathDivide" => "adj1 1000 36745 @ l y3,adj2 0 maxAdj2 @ hc y2",
        "mathEqual" => "adj1 0 36745 @ l y1,adj2 0 mAdj2 @ r y2",
        "mathNotEqual" => "adj1 0 50000 @ l y1,adj3 0 maxAdj3 @ r y2",
        _ => "",
    };
}
