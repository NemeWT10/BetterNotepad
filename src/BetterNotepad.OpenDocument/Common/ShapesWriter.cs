using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>A shape of an Office package on its way into an OpenDocument file: what it is and where it stands.</summary>
public sealed record OdfDrawing
{
    public required OdfBox Box { get; init; }

    public required ShapeGeometry Geometry { get; init; }

    public IReadOnlyDictionary<string, double> Adjusts { get; init; } = new Dictionary<string, double>();

    /// <summary>"roundRect"; null for a path of its own.</summary>
    public string? Preset { get; init; }

    public string Name { get; init; } = "";
    public string Title { get; init; } = "";
    public string Description { get; init; } = "";

    /// <summary>What connectors and animations call it; "" when nobody does.</summary>
    public string Id { get; init; } = "";

    /// <summary>Attributes that name its styles, its layer and its anchor, each with a blank in front.</summary>
    public string Attributes { get; init; } = "";

    /// <summary>Its paragraphs; "" without text.</summary>
    public string Text { get; init; } = "";

    /// <summary>The text is turned against the shape, degrees clockwise.</summary>
    public double TextTurn { get; init; }

    /// <summary>Where the text stands, in points from the corner of the shape; null = where the outline has it.</summary>
    public BoxD? Area { get; init; }

    /// <summary>"textArchUp": the letters follow a path.</summary>
    public string? Warp { get; init; }

    /// <summary>Elements that stand before the outline: event listeners.</summary>
    public string Before { get; init; } = "";

    public bool IsLine => PresetShapes.IsLine(Preset);
}

/// <summary>Children of a group with a scale, a turn or a mirror of its own, put where they stand on the page: groups of OpenDocument have none.</summary>
/// <param name="Outer">The box of the group.</param>
/// <param name="Inner">The box its children are counted in (a:chOff, a:chExt).</param>
public readonly record struct OdfGroupMap(OdfBox Outer, OdfBox Inner)
{
    public OdfBox Map(OdfBox child)
    {
        double sx = Inner.Width > 0 ? (double)Outer.Width / Inner.Width : 1, sy = Inner.Height > 0 ? (double)Outer.Height / Inner.Height : 1;
        // a shape lying across is stretched the other way round
        var across = (child.Rotation % 180 + 180) % 180 is >= 45 and < 135;
        double w = child.Width * (across ? sy : sx), h = child.Height * (across ? sx : sy);
        double cx = Outer.X + (child.X + child.Width / 2.0 - Inner.X) * sx, cy = Outer.Y + (child.Y + child.Height / 2.0 - Inner.Y) * sy;
        double mx = Outer.X + Outer.Width / 2.0, my = Outer.Y + Outer.Height / 2.0, turn = child.Rotation;
        var (flipH, flipV) = (child.FlipH, child.FlipV);
        if (Outer.FlipH) (cx, flipH, turn) = (2 * mx - cx, !flipH, -turn);
        if (Outer.FlipV) (cy, flipV, turn) = (2 * my - cy, !flipV, -turn);
        if (Outer.Rotation != 0)
        {
            double a = Outer.Rotation * Math.PI / 180, dx = cx - mx, dy = cy - my;
            (cx, cy) = (mx + dx * Math.Cos(a) - dy * Math.Sin(a), my + dx * Math.Sin(a) + dy * Math.Cos(a));
            turn += Outer.Rotation;
        }
        return new OdfBox((long)Math.Round(cx - w / 2), (long)Math.Round(cy - h / 2), (long)Math.Round(w), (long)Math.Round(h), (turn % 360 + 360) % 360, flipH, flipV);
    }
}

/// <summary>Writes shapes as draw:custom-shape, draw:line, draw:connector and frames.</summary>
public static class OdfShapeWriter
{
    /// <summary>A thousandth of a millimeter: fine enough for the smallest icon, and whole numbers.</summary>
    private const double Unit = 72 / 25400.0;

    private static string Cm(double emu) => OdfUnits.EmuToCm(emu);

    /// <summary>svg:x… or draw:transform of a box; mirrors are said elsewhere.</summary>
    public static string Place(OdfBox b)
    {
        var size = $" svg:width=\"{Cm(b.Width)}\" svg:height=\"{Cm(b.Height)}\"";
        if (b.Rotation % 360 == 0) return $"{size} svg:x=\"{Cm(b.X)}\" svg:y=\"{Cm(b.Y)}\"";
        double a = b.Rotation * Math.PI / 180, cos = Math.Cos(a), sin = Math.Sin(a), w = b.Width / 2.0, h = b.Height / 2.0;
        double x = b.X + w - (w * cos - h * sin), y = b.Y + h - (w * sin + h * cos);
        var turn = -(a > Math.PI ? a - 2 * Math.PI : a);
        return $"{size} draw:transform=\"rotate ({turn.ToString("0.###############", CultureInfo.InvariantCulture)}) translate ({Cm(x)} {Cm(y)})\"";
    }

    public static string Names(string name, string id) => (name.Length == 0 ? "" : $" draw:name=\"{XmlText.Attr(name)}\"") + (id.Length == 0 ? "" : $" xml:id=\"{XmlText.Attr(id)}\" draw:id=\"{XmlText.Attr(id)}\"");

    public static string Titles(string title, string description) => (title.Length == 0 ? "" : $"<svg:title>{XmlText.Content(title)}</svg:title>") + (description.Length == 0 ? "" : $"<svg:desc>{XmlText.Content(description)}</svg:desc>");

    /// <summary>How the text stands in a shape: insets, anchor, breaking, growing, columns, writing direction.</summary>
    /// <param name="frame">A text box, which is as wide as its text when lines are not broken.</param>
    public static OdfInk.Look Body(BodyLook b, bool frame)
    {
        var sb = new StringBuilder($" fo:padding-top=\"{OdfUnits.Pt(b.Top)}\" fo:padding-bottom=\"{OdfUnits.Pt(b.Bottom)}\" fo:padding-left=\"{OdfUnits.Pt(b.Left)}\" fo:padding-right=\"{OdfUnits.Pt(b.Right)}\"");
        // the anchor is where the first line stands: for writing from top to bottom that is one of the sides
        var lines = b.Direction switch { "vert" or "eaVert" or "wordArtVertRtl" => ("right", "left"), "vert270" or "mongolianVert" or "wordArtVert" => ("left", "right"), _ => default((string First, string Last)?) };
        var (down, across) = lines is { } l ? (b.AnchorCenter ? "middle" : "top", b.Anchor switch { "ctr" => "center", "b" => l.Last, _ => l.First }) : (b.Anchor switch { "ctr" => "middle", "b" => "bottom", _ => "top" }, b.AnchorCenter ? "center" : "justify");
        sb.Append($" draw:textarea-vertical-align=\"{down}\" draw:textarea-horizontal-align=\"{across}\" fo:wrap-option=\"{(b.Wrap ? "wrap" : "no-wrap")}\"");
        sb.Append($" draw:auto-grow-height=\"{(b.Autofit == AutofitKind.Grow ? "true" : "false")}\" draw:auto-grow-width=\"{(frame && !b.Wrap ? "true" : "false")}\"");
        // shrunk letters have the size one sees: PowerPoint does not shrink them again, and for the others they fit as they are
        if (b.Autofit == AutofitKind.Shrink) sb.Append(" draw:fit-to-size=\"shrink-to-fit\" style:shrink-to-fit=\"true\"").Append(" loext:font-scale=\"100%\"");
        else sb.Append(" draw:fit-to-size=\"false\" style:shrink-to-fit=\"false\"");
        if (b.Direction switch { "vert" or "wordArtVert" => "tb-rl90", "vert270" => "bt-lr", "eaVert" or "wordArtVertRtl" => "tb-rl", "mongolianVert" => "tb-lr", _ => null } is { } way) sb.Append($" loext:writing-mode=\"{way}\"").Append(way == "tb-rl" ? " style:writing-mode=\"tb-rl\"" : "");
        // PowerPoint looks for the direction at the paragraphs, and has names of its own
        var turned = b.Direction switch { "vert" or "wordArtVert" => " style:writing-mode=\"sideways-rl\"", "vert270" => " style:writing-mode=\"sideways-lr\"", "eaVert" or "wordArtVertRtl" => " style:writing-mode=\"tb-rl\"", "mongolianVert" => " style:writing-mode=\"tb-lr\"", _ => "" };
        return new OdfInk.Look(sb.ToString(), b.Columns > 1 ? $"<style:columns fo:column-count=\"{b.Columns}\" fo:column-gap=\"{OdfUnits.Pt(b.ColumnGap)}\"/>" : "", turned);
    }

    /// <summary>The element of a shape.</summary>
    /// <param name="start">What a line hangs on: attributes like " draw:start-shape=\"id1\" draw:start-glue-point=\"4\"".</param>
    public static string Write(OdfDrawing d, string start = "", string end = "")
    {
        if (d.IsLine) return Line(d, start, end);
        return $"<draw:custom-shape{d.Attributes}{Names(d.Name, d.Id)}{Place(d.Box)}>{Titles(d.Title, d.Description)}{d.Before}{d.Text}{Geometry(d)}</draw:custom-shape>";
    }

    /// <summary>A point of the shape as it lies on the page, in points.</summary>
    private static (double X, double Y) OnPage(OdfBox b, double x, double y)
    {
        double w = b.WidthPt, h = b.HeightPt, a = b.Rotation * Math.PI / 180;
        if (b.FlipH) x = w - x;
        if (b.FlipV) y = h - y;
        double dx = x - w / 2, dy = y - h / 2;
        return (Units.EmuToPt(b.X) + w / 2 + dx * Math.Cos(a) - dy * Math.Sin(a), Units.EmuToPt(b.Y) + h / 2 + dx * Math.Sin(a) + dy * Math.Cos(a));
    }

    private static string Line(OdfDrawing d, string start, string end)
    {
        double w = d.Box.WidthPt, h = d.Box.HeightPt;
        var steps = OdfPaths.Map(d.Geometry.Compute(w, h, d.Adjusts).Paths.SelectMany(p => p.Steps), (x, y) => OnPage(d.Box, x, y));
        if (steps.Count == 0) return "";
        var ((x1, y1), (x2, y2)) = (steps[0].End, steps.Last(s => s.Kind != 'Z').End);
        var ends = $" svg:x1=\"{Cm(x1 * 12700)}\" svg:y1=\"{Cm(y1 * 12700)}\" svg:x2=\"{Cm(x2 * 12700)}\" svg:y2=\"{Cm(y2 * 12700)}\"";
        var inside = Titles(d.Title, d.Description) + d.Before + d.Text;
        var straight = d.Preset is "line" or "lineInv" or "straightConnector1";
        if (straight && start.Length + end.Length == 0) return $"<draw:line{d.Attributes}{Names(d.Name, d.Id)}{ends}{(inside.Length == 0 ? "/>" : $">{inside}</draw:line>")}";
        var type = straight ? " draw:type=\"line\"" : d.Preset!.StartsWith("curved", StringComparison.Ordinal) ? " draw:type=\"curve\"" : "";
        // the way in hundredths of a millimeter, as LibreOffice has it
        const double hundredth = 2540 / 72.0;
        var b = OdfPaths.Bounds(steps)!.Value;
        var way = $" svg:d=\"{OdfPaths.Write(steps, hundredth)}\" svg:viewBox=\"0 0 {(long)((b.Right - b.Left) * hundredth) + 1} {(long)((b.Bottom - b.Top) * hundredth) + 1}\"";
        return $"<draw:connector{d.Attributes}{Names(d.Name, d.Id)}{type}{ends}{start}{end}{way}{(inside.Length == 0 ? "/>" : $">{inside}</draw:connector>")}";
    }

    /// <summary>The attributes that hang one end of a connector on a shape; "" when that has no such point.</summary>
    /// <param name="which">"start" or "end".</param>
    /// <param name="site">The number Office gives the point.</param>
    public static string Glue(string which, OdfDrawing to, int site)
    {
        double w = to.Box.WidthPt, h = to.Box.HeightPt;
        var sites = ShapeSites.Of(to.Geometry, to.Preset, w, h, to.Adjusts);
        if (to.Id.Length == 0 || site < 0 || site >= sites.Count) return "";
        var (x, y) = (sites[site].X, sites[site].Y);
        // the four middles of the sides have numbers of their own
        bool At(double px, double py) => Math.Abs(x - px) < 0.2 && Math.Abs(y - py) < 0.2;
        var glue = At(w / 2, 0) ? 0 : At(w, h / 2) ? 1 : At(w / 2, h) ? 2 : At(0, h / 2) ? 3 : site + 4;
        return $" draw:{which}-shape=\"{XmlText.Attr(to.Id)}\" draw:{which}-glue-point=\"{glue.ToString(CultureInfo.InvariantCulture)}\"";
    }

    // ───────────── the outline ─────────────

    private const string Round = "<draw:equation draw:name=\"f0\" draw:formula=\"$0 *sin(45*(pi/180))\"/><draw:equation draw:name=\"f1\" draw:formula=\"$0 -?f0\"/><draw:equation draw:name=\"f2\" draw:formula=\"right-?f1\"/><draw:equation draw:name=\"f3\" draw:formula=\"bottom-?f1\"/>"
        + "<draw:equation draw:name=\"f4\" draw:formula=\"right-$0\"/><draw:equation draw:name=\"f5\" draw:formula=\"bottom-$0\"/><draw:handle draw:handle-position=\"$0 top\" draw:handle-switched=\"true\" draw:handle-range-x-minimum=\"0\" draw:handle-range-x-maximum=\"10800\"/>";

    /// <summary>
    /// draw:enhanced-geometry. The simplest shapes are written the way all programs name them; the others with the outline they have at this size and the
    /// name and numbers of Office, by which LibreOffice and this program find the preset again.
    /// </summary>
    public static string Geometry(OdfDrawing d)
    {
        // turned and mirrored: the standard mirrors first, PowerPoint last. With the mirror in the outline itself there is nothing to disagree about
        var baked = d.Box.Rotation % 360 != 0 && (d.Box.FlipH || d.Box.FlipV) && d.Warp is null;
        var mirror = baked ? "" : (d.Box.FlipH ? " draw:mirror-horizontal=\"true\"" : "") + (d.Box.FlipV ? " draw:mirror-vertical=\"true\"" : "");
        // Office turns the text over with a shape mirrored upside down
        var turn = ((-d.TextTurn - (d.Box.FlipV ? 180 : 0)) % 360 + 360) % 360;
        if (turn != 0 && d.Text.Length > 0) mirror += $" draw:text-rotate-angle=\"{OdfUnits.N(turn)}\"";
        double w = Math.Max(d.Box.WidthPt, 0.01), h = Math.Max(d.Box.HeightPt, 0.01);
        if (d.Warp is { } warp)
            return $"<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"{WarpNames.GetValueOrDefault(warp, "fontwork-plain-text")}\"{mirror} draw:text-areas=\"0 0 21600 21600\" draw:text-path=\"true\" draw:text-path-mode=\"shape\" draw:text-path-scale=\"path\" draw:enhanced-path=\"{WarpPath(warp, w, h)}\"/>";
        const string open = "<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\"", sides = " draw:glue-points=\"10800 0 0 10800 10800 21600 21600 10800\"";
        switch (d.Area is null && !(baked && d.Text.Length > 0 && d.Box.FlipV) ? d.Preset : null)
        {
            case "rect": return $"{open} draw:type=\"rectangle\"{mirror}{sides} draw:text-areas=\"0 0 21600 21600\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/>";
            case "ellipse":
                return $"{open} draw:type=\"ellipse\"{mirror} draw:glue-points=\"10800 0 3163 3163 0 10800 3163 18437 10800 21600 18437 18437 21600 10800 18437 3163\" draw:text-areas=\"3163 3163 18437 18437\" draw:enhanced-path=\"U 10800 10800 10800 10800 0 360 Z N\"/>";
            case "roundRect":
                var corner = Math.Round(Math.Clamp(d.Adjusts.GetValueOrDefault("adj", 16667), 0, 50000) * 0.216);
                return $"{open} draw:path-stretchpoint-x=\"10800\" draw:path-stretchpoint-y=\"10800\" draw:type=\"round-rectangle\" draw:modifiers=\"{OdfUnits.N(corner)}\"{mirror}{sides} draw:text-areas=\"?f1 ?f1 ?f2 ?f3\" draw:enhanced-path=\"M $0 0 X 0 $0 L 0 ?f5 Y $0 21600 L ?f4 21600 X 21600 ?f5 L 21600 $0 Y ?f4 0 Z N\">{Round}</draw:enhanced-geometry>";
        }
        var outline = d.Geometry.Compute(w, h, d.Adjusts);
        string Number(double points) => ((long)Math.Round(points / Unit)).ToString(CultureInfo.InvariantCulture);
        double Across(double x) => baked && d.Box.FlipH ? w - x : x;
        double Down(double y) => baked && d.Box.FlipV ? h - y : y;
        StringBuilder plain = new(), more = new();
        var shaded = false;
        foreach (var p in outline.Paths)
        {
            if (p.Steps.Count == 0) continue;
            var path = Path(baked ? p.Steps.Select(s => s with { X1 = Across(s.X1), X2 = Across(s.X2), X3 = Across(s.X3), Y1 = Down(s.Y1), Y2 = Down(s.Y2), Y3 = Down(s.Y3) }) : p.Steps);
            var flags = (p.Shade == PathShade.None ? "F " : "") + (p.Stroke ? "" : "S ");
            plain.Append(path).Append(flags).Append("N ");
            var shade = p.Shade switch { PathShade.Darken => "H ", PathShade.DarkenLess => "I ", PathShade.Lighten => "J ", PathShade.LightenLess => "K ", _ => "" };
            shaded |= shade.Length > 0;
            more.Append(path).Append(shade).Append(flags).Append("N ");
        }
        var area = d.Area ?? outline.Text;
        if (baked) area = new BoxD(Math.Min(Across(area.Left), Across(area.Right)), Math.Min(Down(area.Top), Down(area.Bottom)), Math.Max(Across(area.Left), Across(area.Right)), Math.Max(Down(area.Top), Down(area.Bottom)));
        var sites = ShapeSites.Of(d.Geometry, d.Preset, w, h, d.Adjusts);
        var glue = sites.Count is 0 or > 200 ? "" : $" draw:glue-points=\"{string.Join(' ', sites.Select(s => $"{Number(Across(s.X))} {Number(Down(s.Y))}"))}\"";
        var named = baked ? null : d.Preset;
        var values = named is null ? "" : string.Join(' ', d.Geometry.AdjustNames.Select(n => OdfUnits.N(d.Adjusts.TryGetValue(n, out var v) ? v : Default(d.Geometry, n))));
        return $"<draw:enhanced-geometry svg:viewBox=\"0 0 {Number(w)} {Number(h)}\" draw:type=\"{(named is null ? "non-primitive" : "ooxml-" + named)}\"{(values.Length == 0 ? "" : $" draw:modifiers=\"{values}\"")}{mirror}{glue} draw:text-areas=\"{Number(area.Left)} {Number(area.Top)} {Number(area.Right)} {Number(area.Bottom)}\""
            + $" draw:enhanced-path=\"{plain.ToString().TrimEnd()}\"{(shaded ? $" drawooo:enhanced-path=\"{more.ToString().TrimEnd()}\"" : "")}/>";
    }

    private static double Default(ShapeGeometry g, string name) => g.Evaluate(100, 100, null)[name];

    private static string Path(IEnumerable<PathStep> steps)
    {
        var sb = new StringBuilder();
        var before = ' ';
        void Put(double x, double y) => sb.Append(CultureInfo.InvariantCulture, $"{(long)Math.Round(x / Unit)} {(long)Math.Round(y / Unit)} ");
        foreach (var s in steps)
        {
            if (s.Kind != before || s.Kind is 'M' or 'Z') sb.Append(s.Kind).Append(' ');
            before = s.Kind;
            if (s.Kind == 'Z') continue;
            Put(s.X1, s.Y1);
            if (s.Kind != 'C') continue;
            Put(s.X2, s.Y2);
            Put(s.X3, s.Y3);
        }
        return sb.ToString();
    }

    // ───────────── letters along a path ─────────────

    private static readonly Dictionary<string, string> WarpNames = new(StringComparer.Ordinal)
    {
        ["textPlain"] = "fontwork-plain-text", ["textWave1"] = "fontwork-wave", ["textInflate"] = "fontwork-inflate", ["textStop"] = "fontwork-stop", ["textCurveUp"] = "fontwork-curve-up", ["textCurveDown"] = "fontwork-curve-down",
        ["textTriangle"] = "fontwork-triangle-up", ["textTriangleInverted"] = "fontwork-triangle-down", ["textFadeRight"] = "fontwork-fade-right", ["textFadeLeft"] = "fontwork-fade-left", ["textFadeUp"] = "fontwork-fade-up",
        ["textFadeDown"] = "fontwork-fade-down", ["textSlantUp"] = "fontwork-slant-up", ["textSlantDown"] = "fontwork-slant-down", ["textCascadeUp"] = "fontwork-fade-up-and-right", ["textCascadeDown"] = "fontwork-fade-up-and-left",
        ["textChevron"] = "fontwork-chevron-up", ["textChevronInverted"] = "fontwork-chevron-down", ["textArchUp"] = "fontwork-arch-up-curve", ["textArchDown"] = "fontwork-arch-down-curve", ["textCircle"] = "fontwork-circle-curve",
        ["textButton"] = "fontwork-open-circle-curve", ["textArchUpPour"] = "fontwork-arch-up-pour", ["textArchDownPour"] = "fontwork-arch-down-pour", ["textCirclePour"] = "fontwork-circle-pour", ["textButtonPour"] = "fontwork-open-circle-pour",
        ["textRingInside"] = "mso-spt142", ["textRingOutside"] = "mso-spt143", ["textWave2"] = "mso-spt157", ["textDoubleWave1"] = "mso-spt158", ["textWave4"] = "mso-spt159", ["textDeflate"] = "mso-spt161", ["textInflateBottom"] = "mso-spt162",
        ["textDeflateBottom"] = "mso-spt163", ["textInflateTop"] = "mso-spt164", ["textDeflateTop"] = "mso-spt165", ["textDeflateInflate"] = "mso-spt166", ["textDeflateInflateDeflate"] = "mso-spt167", ["textCanUp"] = "mso-spt174", ["textCanDown"] = "mso-spt175",
    };

    /// <summary>The two lines (or the one) the letters stand between, on a square of 21600.</summary>
    private static string WarpPath(string warp, double w, double h)
    {
        if (TextWarps.Get(warp) is not { } g) return "M 0 0 L 21600 0 N M 0 21600 L 21600 21600 N";
        var sb = new StringBuilder();
        foreach (var p in g.Compute(w, h).Paths)
        {
            foreach (var s in p.Steps)
            {
                sb.Append(s.Kind).Append(' ');
                void Put(double x, double y) => sb.Append(CultureInfo.InvariantCulture, $"{Math.Round(x / w * 21600)} {Math.Round(y / h * 21600)} ");
                if (s.Kind == 'Z') continue;
                Put(s.X1, s.Y1);
                if (s.Kind != 'C') continue;
                Put(s.X2, s.Y2);
                Put(s.X3, s.Y3);
            }
            sb.Append("N ");
        }
        return sb.ToString().TrimEnd();
    }
}
