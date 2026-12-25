using System.Collections.Concurrent;

namespace BetterNotepad.Office.Drawing;

/// <summary>A place on a shape's outline a connector can stick to; points from the corner of the shape's box (not turned, not mirrored).</summary>
/// <param name="Angle">The direction a connector leaves in, degrees clockwise: 0 = right, 90 = down, 180 = left, 270 = up.</param>
public readonly record struct ShapeSite(double X, double Y, double Angle);

/// <summary>
/// The connection points of shapes, in the order Office numbers them (a:stCxn idx): mostly top, left, bottom, right, but many shapes have
/// an order of their own. A connector keeps only the number, so its end can be found again after the shape was moved, resized or bent
/// with its yellow handles. Compared with PowerPoint shape by shape.
/// </summary>
public static class ShapeSites
{
    private sealed record Definition(IReadOnlyList<ShapeGeometry.Guide> Guides, IReadOnlyList<(string X, string Y, string Angle)> Sites);

    private static readonly ConcurrentDictionary<string, Definition> Parsed = new(StringComparer.Ordinal);

    /// <summary>The sites of a shape of this size in points.</summary>
    /// <param name="preset">Null for a freeform: it names its own in the file.</param>
    public static IReadOnlyList<ShapeSite> Of(ShapeGeometry geometry, string? preset, double width, double height, IReadOnlyDictionary<string, double>? adjusts = null)
    {
        const double emu = Units.EmuPerPoint;
        var g = geometry.Evaluate(width, height, adjusts);
        IReadOnlyList<(string X, string Y, string Angle)> list;
        if (preset is null) list = geometry.OwnSites;
        else
        {
            var d = Parsed.GetOrAdd(preset, static p => Parse(TextOf(p)));
            foreach (var x in d.Guides) g.Set(x.Name, GuideValues.Apply(x.Op, g[x.A], g[x.B], g[x.C]));
            list = d.Sites;
        }
        var sites = new ShapeSite[list.Count];
        for (var i = 0; i < sites.Length; i++)
        {
            var (x, y) = geometry.Placed(g[list[i].X] / emu, g[list[i].Y] / emu, width, height);
            sites[i] = new ShapeSite(x, y, Turned(geometry, g[list[i].Angle] / 60000));
        }
        return sites;
    }

    /// <summary>The same for a preset by its name; without sites for a name nobody knows.</summary>
    public static IReadOnlyList<ShapeSite> Of(string preset, double width, double height, IReadOnlyDictionary<string, double>? adjusts = null) =>
        PresetShapes.Get(preset) is { } g ? Of(g, preset, width, height, adjusts) : [];

    private static double Turned(ShapeGeometry g, double angle)
    {
        if (g.Transposed) angle = 90 - angle;
        if (g.FlipH) angle = 180 - angle;
        if (g.FlipV) angle = -angle;
        return (angle % 360 + 360) % 360;
    }

    /// <summary>"name=op a b c;" formulas on top of the geometry's own, then sites "x y angle" with a comma between them.</summary>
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
        return new Definition(guides, [.. text[(at + 1)..].Split(',').Select(static s => s.Split(' ', StringSplitOptions.RemoveEmptyEntries)).Select(static s => (s[0], s[1], s[2] switch { "up" => "3cd4", "left" => "cd2", "down" => "cd4", "right" => "0", var a => a }))]);
    }

    private const string
        Four = "hc t up,l vc left,hc b down,r vc right",
        FromRight = "r vc right,hc b down,l vc left,hc t up",
        Round = "hc t up,il it left,l vc left,il ib down,hc b down,ir ib right,r vc right,ir it up",
        Arc = "wte=sin wd2 enAng;hte=cos hd2 enAng;dxe=cat2 wd2 hte wte;dye=sat2 hd2 hte wte;xe=+- hc dxe 0;ye=+- vc dye 0;";

    private static string TextOf(string preset) => preset switch
    {
        // lines
        "line" => "l t down,r b up",
        "lineInv" => "l b down,r t up",
        // nothing sticks to a connector, nor to these
        _ when PresetShapes.IsLine(preset) => "",
        "funnel" or "chartX" or "chartStar" or "chartPlus" => "",

        // basic shapes
        "triangle" => "x2 t up,x1 vc left,l b down,x2 b down,r b down,x3 vc right",
        "rtTriangle" => "l t up,l vc left,l b down,hc b down,r b right,hc vc right",
        "parallelogram" => "sx1=*/ ss a 200000;sx6=+- r 0 sx1;sx3=*/ x5 1 2;sx4=+- r 0 sx3;q3=*/ h hc x2;sy1=pin 0 q3 h;sy2=+- b 0 sy1;hc sy2 up,sx4 t up,sx6 vc right,sx3 b down,hc sy1 down,sx1 vc left",
        "trapezoid" => "sx1=*/ x2 1 2;sx4=+- r 0 sx1;hc t up,sx1 vc left,hc b down,sx4 vc right",
        "nonIsoscelesTrapezoid" => "sx1=*/ x2 1 2;sx4=+/ x3 r 2;sx4 vc right,hc b down,sx1 vc left,hc t up",
        "pentagon" => "hc t up,x1 y1 left,x2 y2 down,hc b down,x3 y2 down,x4 y1 right",
        "hexagon" => "r vc right,x2 y2 down,x1 y2 down,l vc left,x1 y1 up,x2 y1 up",
        "heptagon" => "x5 y1 right,x6 y2 right,x4 y3 down,x3 y3 down,x1 y2 left,x2 y1 left,hc t up",
        "octagon" => "r x1 right,r y2 right,x2 b down,x1 b down,l y2 left,l x1 left,x1 t up,x2 t up",
        "decagon" => "x4 y2 right,r vc right,x4 y3 right,x3 y4 down,x2 y4 down,x1 y3 left,l vc left,x1 y2 left,x2 y1 up,x3 y1 up",
        "dodecagon" => "x4 y1 right,r y2 right,r y3 right,x4 y4 right,x3 b down,x2 b down,x1 y4 left,l y3 left,l y2 left,x1 y1 left,x2 t up,x3 t up",
        "ellipse" or "donut" or "noSmoking" or "smileyFace" or "flowChartConnector" or "flowChartSummingJunction" or "flowChartOr" => Round,
        "teardrop" => "r vc right,ir ib down,hc b down,il ib left,l vc left,il it up,hc t up,x1 y1 up",
        "pie" => FromRight,
        "pieWedge" => "r vc right,hc b down",
        // the middles of both ends, and the middle of the circle
        "blockArc" => Arc + "wts=sin iwd2 stAng;hts=cos ihd2 stAng;dxs=cat2 iwd2 hts wts;dys=sat2 ihd2 hts wts;xs=+- hc dxs 0;ys=+- vc dys 0;sx=+/ x1 xs 2;sy=+/ y1 ys 2;tx=+/ xe x2 2;ty=+/ ye y2 2;sx sy down,tx ty down,hc vc down",
        "arc" => Arc + "x1 y1 stAng,hc vc down,xe ye enAng",
        "chord" => Arc + "xm=+/ x1 xe 2;ym=+/ y1 ye 2;x1 y1 stAng,xe ye enAng,xm ym right",
        "round2SameRect" or "round2DiagRect" or "snipRoundRect" or "snip1Rect" or "snip2SameRect" or "snip2DiagRect" => FromRight,
        "cube" => "sx3=+/ y1 r 2;sx2=*/ x4 1 2;sy3=+/ y1 b 2;sy2=*/ y4 1 2;sx3 t up,sx2 y1 up,l sy3 left,sx2 b down,x4 sy3 right,r sy2 right",
        "can" => "hc y2 up,hc t up,l vc left,hc b down,r vc right",
        "bevel" => "r vc right,x2 vc right,hc b down,hc y2 down,l vc left,x1 vc left,hc t up,hc x1 up",
        "halfFrame" => "sx=+/ x2 r 2;sy=*/ y1 1 2;sx3=*/ x1 1 2;sy3=+/ y2 b 2;sx sy right,sx3 sy3 down,l vc left,hc t up",
        "corner" => "sy=+/ y1 b 2;sx=*/ x1 1 2;r sy right,hc b down,l vc left,sx t up",
        "diagStripe" => "sy=+/ y2 b 2;sx=*/ x2 1 2;ty=*/ y2 1 2;hc vc right,l sy left,sx ty left,x3 t up",
        "lightningBolt" => "ax=*/ w 8472 21600;by=*/ h 3890 21600;cx=*/ w 5022 21600;cy=*/ h 9705 21600;dx=*/ w 10012 21600;dy=*/ h 14915 21600;ex=*/ w 16577 21600;ey=*/ h 12007 21600;fx=*/ w 12860 21600;fy=*/ h 6080 21600;"
            + "ax t up,l by left,cx cy left,dx dy left,r b down,ex ey right,fx fy right",
        "heart" => "hc hd4 up,hc b down",
        "moon" => "r t up,l vc left,r b down,g0w vc right",
        "cloud" => "sl=*/ w 134 43200;sb=*/ h 43106 43200;sr=*/ w 43155 43200;st=*/ h 2471 43200;sr vc right,hc sb down,sl vc left,hc st up",
        "irregularSeal1" => "ax=*/ w 14522 21600;by=*/ h 8615 21600;cx=*/ w 8485 21600;dy=*/ h 13290 21600;ax t up,l by left,cx b down,r dy right",
        "irregularSeal2" => "ax=*/ w 9722 21600;ay=*/ h 1887 21600;by=*/ h 12877 21600;cx=*/ w 11612 21600;cy=*/ h 18842 21600;dy=*/ h 6645 21600;ax ay up,l by left,cx cy down,r dy right",

        // brackets
        "leftBracket" => "r t down,l vc left,r b up",
        "rightBracket" => "l t down,l b up,r vc right",
        "leftBrace" => "r t down,l y3 left,r b up",
        "rightBrace" => "l t down,r y3 right,l b up",

        // arrows
        "rightArrow" => "x1 t up,l vc left,x1 b down,r vc right",
        "leftArrow" => "x2 t up,l vc left,x2 b down,r vc right",
        "upArrow" => "hc t up,l y2 left,hc b down,r y2 right",
        "downArrow" => "hc t up,l y1 left,hc b down,r y1 right",
        "stripedRightArrow" => "x5 t up,l vc left,x5 b down,r vc right",
        "notchedRightArrow" => "x2 t up,x1 vc left,x2 b down,r vc right",
        "leftRightArrow" => "x3 t up,hc y1 up,x2 t up,l vc left,x2 b down,hc y2 down,x3 b down,r vc right",
        "upDownArrow" => "hc t up,l y2 left,x1 vc left,l y3 left,hc b down,r y3 right,x2 vc right,r y2 right",
        "leftUpArrow" => "sx=+/ x1 x5 2;sy=+/ x1 y5 2;x4 t up,x2 x1 left,x1 y2 up,l y4 left,x1 b down,sx y5 down,x5 sy right,r x1 right",
        "leftRightUpArrow" => "hc t up,l y4 left,hc y5 down,r y4 right",
        "bentUpArrow" => "sx=*/ x4 1 2;sy=+/ y2 b 2;ty=+/ y1 b 2;x3 t up,x1 y1 left,l sy left,sx b down,x4 ty right,r y1 right",
        "bentArrow" => "sx=*/ th 1 2;x4 t up,x4 y4 down,sx b down,r aw2 right",
        "uturnArrow" => "sx=*/ th 1 2;sm=*/ x9 1 2;x6 y4 left,x8 y5 down,r y4 right,sm t up,sx b down",
        "homePlate" => "sx=*/ x1 1 2;sx t up,l vc left,sx b down,r vc right",
        "chevron" => "sx=*/ x2 1 2;sx t up,x1 vc left,sx b down,r vc right",
        "rightArrowCallout" => "sx=*/ x2 1 2;sx t up,l vc left,sx b down,r vc right",
        "leftArrowCallout" => "sx=+/ x2 r 2;sx t up,l vc left,sx b down,r vc right",
        "upArrowCallout" => "hc t up,l y2 left,hc b down,r y2 right",
        "downArrowCallout" => "sy=*/ y2 1 2;hc t up,l sy left,hc b down,r sy right",

        // round arrows: the tail, then the head from its outer corner over the tip to the inner one
        "circularArrow" or "leftCircularArrow" => "mx=+/ pxS qxS 2;my=+/ pyS qyS 2;mx my down,uxE uyE right,sxE syE down,vxE vyE left",
        "leftRightCircularArrow" => "sxS syS down,uxS uyS left,uxE uyE right,sxE syE down,vxE vyE left,vxS vyS right",
        "swooshArrow" => "l b down,xC t up,r yE right,xF yD down",
        "curvedRightArrow" => "sy=*/ th 1 2;ly=+/ hR y3 2;l ly left,x1 y8 down,r y6 right,x1 y4 up,r sy right",
        // drawn as the one above turned over
        "curvedLeftArrow" => "sy=*/ th 1 2;ly=+/ hR y3 2;r sy right,x1 y4 up,r y6 right,x1 y8 down,l ly left",
        "curvedUpArrow" => "sy=*/ th 1 2;ly=+/ hR y3 2;r y6 right,x1 y4 up,r sy right,l ly left,x1 y8 down",
        "curvedDownArrow" => "sy=*/ th 1 2;ly=+/ hR y3 2;l ly left,r sy right,x1 y4 up,r y6 right,x1 y8 down",

        // stars and banners
        "star5" => "hc t up,x1 y1 left,x2 y2 down,x3 y2 down,x4 y1 right",
        "star10" => Points(4, 20), "star12" => Points(4, 24), "star16" => Points(4, 32),
        "gear6" => Shares("902 215 right,902 785 right,500 988 down,0 785 left,0 215 left,500 12 up"),
        "gear9" => Shares("804 105 right,986 398 right,917 773 right,660 970 down,0 970 down,0 773 left,0 398 left,0 105 left,500 4 up"),
        "star6" => "x2 hd4 right,x2 y2 right,hc b down,x1 y2 left,x1 hd4 left,hc t up",
        "star7" => "x5 y1 right,x6 y2 right,x4 y3 down,x3 y3 down,x1 y2 left,x2 y1 left,hc t up",
        "star8" => "x4 y4 right,x6 y6 right,x8 y8 down,x10 y10 left,x12 y12 left,x14 y14 left,x0 y0 up,x2 y2 right",
        "ribbon" => "hc y2 up,wd8 y3 left,hc b down,x10 y3 right",
        "ellipseRibbon" => "hc qq up,wd8 y2 left,hc b down,x6 y2 right",
        // these two are drawn as the ones above upside down
        "ribbon2" => "hc b down,wd8 y3 left,hc y2 up,x10 y3 right",
        "ellipseRibbon2" => "hc b down,wd8 y2 left,hc qq up,x6 y2 right",
        "leftRightRibbon" => "r ry3 right,x4 b down,x1 ly4 down,l ly2 left,x1 t up,x4 ry1 up",
        "verticalScroll" => "hc t up,ch vc left,hc b down,x6 vc right",
        // drawn as the vertical one with x and y exchanged
        "horizontalScroll" => "ch vc left,hc t up,x6 vc right,hc b down",
        "wave" => "sx=+/ x2 x5 2;sl=+/ x2 x6 2;bx=+/ x6 x10 2;sr=+/ x5 x10 2;sx y1 up,sl vc left,bx y4 down,sr vc right",
        "doubleWave" => "sl=+/ x2 x9 2;sr=+/ x8 x15 2;x5 y1 up,sl vc left,x12 y4 down,sr vc right",

        // callouts: the tip is the last site
        "wedgeRectCallout" or "wedgeRoundRectCallout" => Four + ",xPos yPos down",
        "wedgeEllipseCallout" => Round + ",xPos yPos down",
        "cloudCallout" => "sl=*/ w 134 43200;sb=*/ h 43106 43200;sr=*/ w 43155 43200;st=*/ h 2471 43200;sl vc left,hc sb down,sr vc right,hc st up,xPos yPos down",
        _ when preset.Contains("allout", StringComparison.Ordinal) && preset[^1] is >= '1' and <= '3' => FromRight,

        // flowchart
        "flowChartInputOutput" => "sx4=*/ w 3 5;sx3=*/ w 2 5;sx6=*/ w 9 10;sx4 t up,hc t up,wd10 vc left,sx3 b down,hc b down,sx6 vc right",
        "flowChartDocument" => "sy=*/ h 20172 21600;hc t up,l vc left,hc sy down,r vc right",
        "flowChartMultidocument" => "sx=*/ w 12286 21600;bx=*/ w 9298 21600;sy=*/ h 20782 21600;sx t up,l vc left,bx sy down,r vc right",
        "flowChartManualInput" => "hc hd10 up,l vc left,hc b down,r vc right",
        "flowChartManualOperation" => "sx=*/ w 9 10;hc t up,wd10 vc left,hc b down,sx vc right",
        "flowChartPunchedTape" => "sy=*/ h 9 10;hc hd10 up,l vc left,hc sy down,r vc right",
        "flowChartCollate" => "hc t up,hc vc right,hc b down",
        "flowChartExtract" => "sx=*/ w 3 4;hc t up,wd4 vc left,hc b down,sx vc right",
        "flowChartMerge" => "sx=*/ w 3 4;hc t up,wd4 vc left,hc b down,sx vc right",
        "flowChartOfflineStorage" => "sx=*/ w 3 4;sx vc right,hc b down,wd4 vc left,hc t up",
        "flowChartOnlineStorage" => "sx=*/ w 5 6;hc t up,l vc left,hc b down,sx vc right",
        "flowChartMagneticDisk" => "hc hd3 up,hc t up,l vc left,hc b down,r vc right",
        "flowChartMagneticDrum" => "sx=*/ w 2 3;hc t up,l vc left,hc b down,sx vc right,r vc right",

        // equation shapes
        "mathPlus" => "x4 vc right,hc y4 down,x1 vc left,hc y1 up",
        "mathMinus" => "x2 vc right,hc y2 down,x1 vc left,hc y1 up",
        "mathEqual" => "sy=+/ y1 y2 2;ty=+/ y3 y4 2;x2 sy right,x2 ty right,hc y4 down,x1 sy left,x1 ty left,hc y1 up",
        "mathDivide" => "x3 vc right,hc y5 down,x1 vc left,hc y1 up",
        "mathMultiply" => "sx=+- r 0 xM;sy=+- b 0 yM;xM yM up,sx yM up,sx sy down,xM sy down",
        "mathNotEqual" => "sy=+/ y1 y2 2;ty=+/ y3 y4 2;ax=+/ tlx trx 2;ay=+/ tly try 2;bx=+/ blx brx 2;by=+/ bly bry 2;x8 sy right,x8 ty right,bx by down,x1 sy left,x1 ty left,ax ay up",

        // buttons and marks; the one that is mirrored has its sides exchanged
        "actionButtonBackPrevious" or "actionButtonBeginning" => "l vc left,hc b down,r vc right,hc t up",
        _ when preset.StartsWith("actionButton", StringComparison.Ordinal) => FromRight,
        "cornerTabs" or "plaqueTabs" => "l t left,l dx left,l y1 left,l b left,dx t up,x1 t up,dx b down,x1 b down,r t right,r dx right,r y1 right,r b right",
        // (the sixth lies outside of the shape in PowerPoint too)
        "squareTabs" => "l t left,l dx left,l y1 left,l b left,dx dx right,dx x1 right,dx t up,x1 t up,dx b down,x1 b down,r t right,r dx right,r y1 right,r b right,x1 dx left,x1 y1 left",
        _ => Four,
    };

    /// <summary>The outer points of a star, clockwise from a certain one; every second point is an inner one.</summary>
    private static string Points(int first, int count) => string.Join(',', Enumerable.Range(0, count / 2).Select(i => (first + 2 * i) % count).Select(i => $"x{i} y{i} {Side(i * 360.0 / count)}"));

    private static string Side(double fromTop) => fromTop is < 45 or >= 315 ? "up" : fromTop < 135 ? "right" : fromTop < 225 ? "down" : "left";

    /// <summary>Places given as thousandths of width and height.</summary>
    private static string Shares(string sites)
    {
        var list = sites.Split(',').Select(static s => s.Split(' ')).ToList();
        return string.Concat(list.Select(static (s, i) => $"sx{i}=*/ w {s[0]} 1000;sy{i}=*/ h {s[1]} 1000;")) + string.Join(',', list.Select(static (s, i) => $"sx{i} sy{i} {s[2]}"));
    }
}
