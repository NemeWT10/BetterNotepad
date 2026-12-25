using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Everything a graphic style says about a shape: attributes of style:graphic-properties with what they inherit. Shapes of slides have styles of
/// the family "presentation", which end in the default of "graphic" too.
/// </summary>
public sealed class OdfGraphics(OdfStyles styles, OdfStyle? style)
{
    private const string Group = "style:graphic-properties";

    public OdfStyle? Style => style;
    public OdfStyles Styles => styles;

    public string? this[string attribute] => styles.Get(style, Group, attribute, false) ?? styles.Default("graphic")?.Element.Child(Group)?[attribute];

    /// <summary>What the style or one it comes from says, without the default of all shapes.</summary>
    public string? Said(string attribute) => styles.Get(style, Group, attribute, false);

    public XElem? Child(string name) => styles.GetChild(style, Group, name, false);

    public double Points(string attribute, double missing = 0) => OdfUnits.Points(this[attribute]) ?? missing;

    public bool? Bool(string attribute) => XElem.ParseBool(this[attribute]);

    /// <summary>Several attributes that belong together: from the nearest style that has the first one.</summary>
    public string? Paragraph(string attribute) => styles.Get(style, "style:paragraph-properties", attribute, false) ?? styles.Default("graphic")?.Element.Child("style:paragraph-properties")?[attribute];
}

/// <summary>Fills, lines, shadows and the rest of the look of shapes: from graphic styles into DrawingML.</summary>
/// <param name="pictures">Null where no picture can be stored: picture fills are left out then.</param>
public sealed class OdfPaint(OdfStyles styles, OdfPictures? pictures = null)
{
    /// <summary>The package has the colors of the theme the file names (loext:theme): colors that come from it stay tied to it.</summary>
    public bool ThemeColors { get; set; }

    /// <summary>Written by Word, Excel or PowerPoint, which read and write some things their own way.</summary>
    public bool IsOffice { get; } = styles.Document.Package.Document.MetaRoot.Child("office:meta")?.Child("meta:generator")?.Text.StartsWith("MicrosoftOffice", StringComparison.Ordinal) == true;

    // ───────────── colors ─────────────

    /// <summary>A DrawingML color; <paramref name="alpha"/> 0 to 1.</summary>
    /// <param name="complex">loext:fill-complex-color and the like.</param>
    public string Color(Rgba color, double alpha = 1, XElem? complex = null)
    {
        var see = alpha >= 0.9995 ? "" : string.Create(CultureInfo.InvariantCulture, $"<a:alpha val=\"{Math.Round(Math.Clamp(alpha, 0, 1) * 100000)}\"/>");
        if (ThemeColors && complex?["loext:color-type"] is null or "theme" && Slot(complex?["loext:theme-type"]) is { } slot)
        {
            var changes = string.Concat(complex!.ChildrenNamed("loext:transformation").Select(t => t["loext:type"] switch
            {
                "tint" => "tint", "shade" => "shade", "lummod" => "lumMod", "lumoff" => "lumOff", "satmod" => "satMod", "satoff" => "satOff", _ => null,
            } is { } name && t.Int("loext:value") is { } v ? $"<a:{name} val=\"{(v * 10).ToString(CultureInfo.InvariantCulture)}\"/>" : ""));
            return changes.Length + see.Length == 0 ? $"<a:schemeClr val=\"{slot}\"/>" : $"<a:schemeClr val=\"{slot}\">{changes}{see}</a:schemeClr>";
        }
        return see.Length == 0 ? $"<a:srgbClr val=\"{color.Hex}\"/>" : $"<a:srgbClr val=\"{color.Hex}\">{see}</a:srgbClr>";
    }

    private static string? Slot(string? type) => type switch
    {
        "dark1" => "dk1", "light1" => "lt1", "dark2" => "dk2", "light2" => "lt2", "hyperlink" => "hlink", "followed-hyperlink" => "folHlink", { Length: 7 } a when a.StartsWith("accent", StringComparison.Ordinal) && a[6] is >= '1' and <= '6' => a, _ => null,
    };

    public string Solid(Rgba color, double alpha = 1, XElem? complex = null) => $"<a:solidFill>{Color(color, alpha, complex)}</a:solidFill>";

    // ───────────── fills ─────────────

    /// <summary>The fill of a shape of this size (points); "" when the style says nothing at all.</summary>
    /// <param name="part">The part the fill goes into: pictures are linked from there.</param>
    public string Fill(OdfGraphics g, string part, double width, double height, bool forPage = false)
    {
        var kind = g.Said("draw:fill") ?? (g.Said("draw:fill-color") is not null ? "solid" : null);
        if (kind is null)
        {
            // text boxes of Office and of Writer have the background of a paragraph
            if (g.Said("fo:background-color") is { } back) return OdfUnits.Color(back) is { } b ? Solid(b, Opacity(g)) : "<a:noFill/>";
            kind = g["draw:fill"] ?? (g["draw:fill-color"] is not null ? "solid" : null);
        }
        var alpha = Opacity(g);
        switch (kind)
        {
            case null: return "";
            case "solid":
            {
                var color = OdfUnits.Color(g["draw:fill-color"]) ?? new Rgba(0xFF729FCF);
                if (styles.FindFill("draw:opacity", g["draw:opacity-name"]) is { } veil) return Gradient(veil, null, color, veil, 1, g.Child("loext:fill-complex-color"));
                return Solid(color, alpha, g.Child("loext:fill-complex-color"));
            }
            case "gradient" when styles.FindFill("draw:gradient", g["draw:fill-gradient-name"]) is { } gradient:
                return Gradient(gradient, gradient, null, styles.FindFill("draw:opacity", g["draw:opacity-name"]), alpha);
            case "hatch" when styles.FindFill("draw:hatch", g["draw:fill-hatch-name"]) is { } hatch:
            {
                var under = g.Bool("draw:fill-hatch-solid") == true ? OdfUnits.Color(g["draw:fill-color"]) : null;
                return $"<a:pattFill prst=\"{Hatch(hatch)}\"><a:fgClr>{Color(OdfUnits.Color(hatch["draw:color"]) ?? Rgba.Black, alpha)}</a:fgClr><a:bgClr>{(under is { } u ? Color(u, alpha) : Color(Rgba.White, 0))}</a:bgClr></a:pattFill>";
            }
            case "bitmap" when PatternOf(styles.FindFill("draw:fill-image", g["draw:fill-image-name"])) is var (pattern, ink, ground):
            {
                string Own(Rgba c) => Color(Rgba.From(255, c.R, c.G, c.B), c.A / 255.0 * alpha);
                return $"<a:pattFill prst=\"{pattern}\"><a:fgClr>{Own(ink)}</a:fgClr><a:bgClr>{Own(ground)}</a:bgClr></a:pattFill>";
            }
            case "bitmap" when pictures is not null && styles.FindFill("draw:fill-image", g["draw:fill-image-name"]) is { } image && OdfPicture.From(styles.Document.DataOf(image)) is { } picture:
                return Picture(g, picture, pictures.Link(part, picture), width, height, alpha, forPage);
            default: return "<a:noFill/>";
        }
    }

    /// <summary>The pattern of Office a tile was made from: this program gives it a name that says so.</summary>
    private static (string Name, Rgba Ink, Rgba Ground)? PatternOf(XElem? image)
    {
        if (image is null) return null;
        var parts = (image["draw:display-name"] ?? "").Split(' ');
        if (parts.Length != 3 || parts[0].Length is 0 or > 20 || !parts[0].All(char.IsAsciiLetterOrDigit)) return null;
        static uint? Number(string s) => s.Length == 9 && s[0] == '#' && uint.TryParse(s.AsSpan(1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var v) ? v : null;
        return Number(parts[1]) is { } ink && Number(parts[2]) is { } ground ? (parts[0], new Rgba(ink), new Rgba(ground)) : null;
    }

    private static double Opacity(OdfGraphics g) => OdfUnits.Percent(g["draw:opacity"]) ?? 1;

    private static Rgba Weaker(Rgba c, string? intensity) => OdfUnits.Percent(intensity) is { } i and < 1 and >= 0 ? Rgba.From(c.A, (byte)(c.R * i), (byte)(c.G * i), (byte)(c.B * i)) : c;

    /// <summary>
    /// Colors that change, and with them how much one sees through: draw:gradient and draw:opacity have the same forms. 0 is the first color:
    /// at the top of a line, at the edge of a circle.
    /// </summary>
    /// <param name="shape">Which of the two says the kind and direction.</param>
    private string Gradient(XElem shape, XElem? colors, Rgba? one, XElem? veil, double alpha, XElem? complex = null)
    {
        List<(double At, Rgba Color)> Colors()
        {
            if (colors is null) return [(0, one!.Value), (1, one.Value)];
            Rgba from = OdfUnits.Color(colors["draw:start-color"]) ?? Rgba.Black, to = OdfUnits.Color(colors["draw:end-color"]) ?? Rgba.White;
            var many = Stops(colors, "gradient-stop").Select(s => (s.At, Color: OdfUnits.Color(s.Element["loext:color-value"] ?? s.Element["svg:stop-color"]))).Where(s => s.Color is not null).Select(s => (s.At, s.Color!.Value)).ToList();
            var list = many.Count >= 2 ? many : [(0, from), (1, to)];
            // Office says there how much is seen of a color, not how bright it is
            if (IsOffice) return [.. list.Select(static c => (c.Item1, c.Item2))];
            return [.. list.Select((c, i) => (c.Item1, Weaker(c.Item2, i == 0 ? colors["draw:start-intensity"] : i == list.Count - 1 ? colors["draw:end-intensity"] : null)))];
        }
        List<(double At, double Alpha)> Alphas()
        {
            if (veil is null) return IsOffice ? [(0, alpha * (OdfUnits.Percent(colors?["draw:start-intensity"]) ?? 1)), (1, alpha * (OdfUnits.Percent(colors?["draw:end-intensity"]) ?? 1))] : [(0, alpha), (1, alpha)];
            var many = Stops(veil, "opacity-stop").Select(s => (s.At, Alpha: OdfUnits.Number(s.Element["svg:stop-opacity"]) ?? OdfUnits.Percent(s.Element["svg:stop-opacity"]) ?? 1)).ToList();
            return many.Count >= 2 ? many : [(0, OdfUnits.Percent(veil["draw:start"]) ?? 1), (1, OdfUnits.Percent(veil["draw:end"]) ?? 1)];
        }
        var c = Border(Colors(), OdfUnits.Percent(colors?["draw:border"]) ?? 0);
        var a = Border(Alphas(), OdfUnits.Percent(veil?["draw:border"]) ?? 0);
        // both lists get a stop wherever one of them has one
        var places = c.Select(s => s.At).Concat(a.Select(s => s.At)).Distinct().Order().ToList();
        var stops = new List<(double At, Rgba Color, double Alpha)>();
        foreach (var at in places)
        {
            // two stops at one place are a hard edge
            var both = c.Where(s => s.At == at).ToList();
            if (both.Count > 1) foreach (var s in both) stops.Add((at, s.Value, Between(a, at)));
            else stops.Add((at, Mixed(c, at), Between(a, at)));
        }

        var style = shape["draw:style"] ?? "linear";
        if (style is "linear") return Xml(stops, Line(shape));
        if (style is "axial")
        {
            // from the edges to the middle and back; the second color is outside
            var there = stops.Select(s => (At: (1 - s.At) / 2, s.Color, s.Alpha)).Reverse().ToList();
            var back = stops.Select(s => (At: 0.5 + s.At / 2, s.Color, s.Alpha));
            return Xml([.. there, .. back], Line(shape));
        }
        double cx = OdfUnits.Percent(shape["draw:cx"]) ?? 0.5, cy = OdfUnits.Percent(shape["draw:cy"]) ?? 0.5;
        // Office counts from the right, when it reads as well as when it writes
        if (IsOffice) cx = 1 - cx;
        static string Share(double v) => Math.Round(Math.Clamp(v, 0, 1) * 100000).ToString(CultureInfo.InvariantCulture);
        // Office counts from the middle outwards
        return Xml([.. stops.Select(s => (1 - s.At, s.Color, s.Alpha)).Reverse()],
            $"<a:path path=\"{(style is "radial" or "ellipsoid" ? "circle" : "rect")}\"><a:fillToRect l=\"{Share(cx)}\" t=\"{Share(cy)}\" r=\"{Share(1 - cx)}\" b=\"{Share(1 - cy)}\"/></a:path>");

        string Xml(IEnumerable<(double At, Rgba Color, double Alpha)> list, string direction) => "<a:gradFill rotWithShape=\"1\"><a:gsLst>"
            + string.Concat(list.Select(s => $"<a:gs pos=\"{Share(s.At)}\">{Color(s.Color, s.Alpha, complex)}</a:gs>")) + $"</a:gsLst>{direction}</a:gradFill>";

        static string Line(XElem e)
        {
            var angle = OdfUnits.Degrees(e["draw:angle"], true) ?? 0;
            return $"<a:lin ang=\"{((long)Math.Round(((90 - angle) % 360 + 360) % 360 * 60000)).ToString(CultureInfo.InvariantCulture)}\" scaled=\"0\"/>";
        }

        // the first color holds on for the share of the border
        static List<(double At, T Value)> Border<T>(List<(double At, T Value)> list, double border)
        {
            if (border <= 0) return list;
            border = Math.Min(border, 0.999);
            return [(0, list[0].Value), .. list.Select(s => (border + s.At * (1 - border), s.Value))];
        }

        static double Between(List<(double At, double Value)> list, double at)
        {
            var i = list.FindLastIndex(s => s.At <= at);
            if (i < 0) return list[0].Value;
            if (i == list.Count - 1 || list[i + 1].At <= list[i].At) return list[i].Value;
            return list[i].Value + (list[i + 1].Value - list[i].Value) * (at - list[i].At) / (list[i + 1].At - list[i].At);
        }

        static Rgba Mixed(List<(double At, Rgba Color)> list, double at)
        {
            byte Channel(Func<Rgba, byte> of) => (byte)Math.Round(Between([.. list.Select(s => (s.At, (double)of(s.Color)))], at));
            return Rgba.From(255, Channel(c => c.R), Channel(c => c.G), Channel(c => c.B));
        }
    }

    private static List<(double At, XElem Element)> Stops(XElem e, string name) =>
        [.. e.Children.Where(c => c.Local == name && c.Prefix is "loext" or "svg" or "draw").Select(c => (Math.Clamp(OdfUnits.Number(c["svg:offset"]) ?? OdfUnits.Percent(c["svg:offset"]) ?? 0, 0, 1), c)).OrderBy(c => c.Item1).Take(100)];

    /// <summary>The pattern of Office that comes nearest to lines at a distance.</summary>
    private static string Hatch(XElem e)
    {
        var angle = ((OdfUnits.Degrees(e["draw:rotation"], true) ?? 0) % 180 + 180) % 180;
        var distance = OdfUnits.Points(e["draw:distance"]) ?? 3;
        var slanted = angle is > 22 and < 68 or > 112 and < 158;
        if (e["draw:style"] is "double") return slanted ? distance > 4 ? "openDmnd" : "diagCross" : distance > 4 ? "lgGrid" : "smGrid";
        if (e["draw:style"] is "triple") return "trellis";
        if (slanted) return (distance > 4.5 ? "wd" : distance < 2 ? "dk" : "lt") + (angle < 90 ? "UpDiag" : "DnDiag");
        var way = angle is >= 68 and <= 112 ? "Vert" : "Horz";
        return distance > 4.5 ? way.ToLowerInvariant() : distance < 2 ? "nar" + way : "lt" + way;
    }

    private static string Picture(OdfGraphics g, OdfPicture picture, string link, double width, double height, double alpha, bool forPage)
    {
        var see = alpha >= 0.9995 ? "/>" : string.Create(CultureInfo.InvariantCulture, $"><a:alphaModFix amt=\"{Math.Round(alpha * 100000)}\"/></a:blip>");
        var head = $"<a:blipFill dpi=\"0\" rotWithShape=\"1\"><a:blip xmlns:r=\"{Namespaces.R}\" r:embed=\"{link}\"{see}<a:srcRect/>";
        var repeat = g["style:repeat"] ?? "repeat";
        var (own, tall) = picture.Size is (> 0, > 0) ? picture.Size : (width, height);
        double Size(string attribute, double all, double missing) => Part(g[attribute], all) is { } v and > 0 ? v : missing;
        double w = Size("draw:fill-image-width", width, own), h = Size("draw:fill-image-height", height, tall);
        if (repeat == "stretch" || (forPage && repeat != "repeat" && w <= 0)) return head + "<a:stretch><a:fillRect/></a:stretch></a:blipFill>";
        var point = g["draw:fill-image-ref-point"] ?? (repeat == "no-repeat" ? "center" : "top-left");
        if (repeat == "no-repeat")
        {
            double left = point.Contains("left", StringComparison.Ordinal) ? 0 : point.Contains("right", StringComparison.Ordinal) ? width - w : (width - w) / 2;
            double top = point.Contains("top", StringComparison.Ordinal) ? 0 : point.Contains("bottom", StringComparison.Ordinal) ? height - h : (height - h) / 2;
            string Side(string name, double v, double all) => all <= 0 || Math.Abs(v) < 0.01 ? "" : string.Create(CultureInfo.InvariantCulture, $" {name}=\"{Math.Round(v / all * 100000)}\"");
            return $"{head}<a:stretch><a:fillRect{Side("l", left, width)}{Side("t", top, height)}{Side("r", width - w - left, width)}{Side("b", height - h - top, height)}/></a:stretch></a:blipFill>";
        }
        var align = point switch { "top-left" => "tl", "top" => "t", "top-right" => "tr", "left" => "l", "right" => "r", "bottom-left" => "bl", "bottom" => "b", "bottom-right" => "br", _ => "ctr" };
        double dx = (OdfUnits.Percent(g["draw:fill-image-ref-point-x"]) ?? 0) * w, dy = (OdfUnits.Percent(g["draw:fill-image-ref-point-y"]) ?? 0) * h;
        return string.Create(CultureInfo.InvariantCulture, $"{head}<a:tile tx=\"{Units.PtToEmu(dx)}\" ty=\"{Units.PtToEmu(dy)}\" sx=\"{Math.Round(w / Math.Max(own, 0.01) * 100000)}\" sy=\"{Math.Round(h / Math.Max(tall, 0.01) * 100000)}\" flip=\"none\" algn=\"{align}\"/></a:blipFill>");

        static double? Part(string? s, double all) => OdfUnits.Percent(s) is { } share ? share * all : OdfUnits.Points(s);
    }

    // ───────────── lines ─────────────

    /// <summary>An a:ln, or "" when the style says nothing.</summary>
    /// <param name="ends">Lines and open paths have arrow heads.</param>
    public string Line(OdfGraphics g, bool ends = false, string element = "a:ln")
    {
        var kind = g.Said("draw:stroke") ?? (g.Said("svg:stroke-color") ?? g.Said("svg:stroke-width")) switch { null => null, _ => g["draw:stroke"] ?? "solid" };
        if (kind is null)
        {
            if (g.Said("fo:border") is { } border) return Border(border);
            kind = g["draw:stroke"];
        }
        if (kind is null) return "";
        if (kind == "none") return $"<{element}><a:noFill/></{element}>";
        var width = g.Points("svg:stroke-width");
        var sb = new StringBuilder(string.Create(CultureInfo.InvariantCulture, $"<{element} w=\"{Math.Clamp(Units.PtToEmu(width), 0, 20116800)}\"{g["svg:stroke-linecap"] switch { "round" => " cap=\"rnd\"", "square" => " cap=\"sq\"", _ => "" }}>"));
        sb.Append(Solid(OdfUnits.Color(g["svg:stroke-color"]) ?? Rgba.Black, OdfUnits.Percent(g["svg:stroke-opacity"]) ?? OdfUnits.Number(g["svg:stroke-opacity"]) ?? 1, g.Child("loext:stroke-complex-color")));
        if (kind == "dash" && styles.FindFill("draw:stroke-dash", g["draw:stroke-dash"]) is { } dash) sb.Append(Dash(dash, width));
        sb.Append(g["draw:stroke-linejoin"] switch { "miter" or "none" => "<a:miter lim=\"800000\"/>", "bevel" => "<a:bevel/>", _ => "<a:round/>" });
        if (ends) sb.Append(Head("headEnd", "start")).Append(Head("tailEnd", "end"));
        return sb.Append($"</{element}>").ToString();

        string Head(string name, string side)
        {
            if (styles.FindFill("draw:marker", g["draw:marker-" + side]) is not { } marker) return "";
            var type = HeadType(marker);
            // small, medium and large are 2, 3 and 5 times the line, which counts at least two points
            var times = (OdfUnits.Points(g[$"draw:marker-{side}-width"]) ?? 0) / Math.Max(width, 1.98);
            var (_, _, vw, vh) = OdfPaths.ViewBox(marker["svg:viewBox"]) ?? (0, 0, 1, 1);
            static string Size(double t) => t <= 0 ? "med" : t < 2.5 ? "sm" : t < 4 ? "med" : "lg";
            return $"<a:{name} type=\"{type}\" w=\"{Size(times)}\" len=\"{Size(vw > 0 && type is "triangle" ? times * Math.Clamp(vh / vw, 0.5, 2) : times)}\"/>";
        }
    }

    /// <summary>"0.5pt solid #000000"; also of tables.</summary>
    public string Border(string? border, string element = "a:ln")
    {
        var (width, style, color) = BorderOf(border);
        if (style is "none" or "hidden" || width <= 0) return $"<{element}><a:noFill/></{element}>";
        return string.Create(CultureInfo.InvariantCulture, $"<{element} w=\"{Units.PtToEmu(width)}\" cap=\"flat\" cmpd=\"{(style is "double" or "double-thin" ? "dbl" : "sng")}\" algn=\"ctr\">")
            + $"{Solid(color)}<a:prstDash val=\"{style switch { "dotted" => "sysDot", "dashed" or "fine-dashed" => "sysDash", "dash-dot" => "dashDot", "dash-dot-dot" => "lgDashDotDot", _ => "solid" }}\"/></{element}>";
    }

    public static (double Width, string Style, Rgba Color) BorderOf(string? border)
    {
        double width = 0;
        var style = "none";
        var color = Rgba.Black;
        foreach (var word in (border ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            if (OdfUnits.Points(word) is { } w) width = w;
            else if (OdfUnits.Color(word) is { } c) color = c;
            else if (word is "thin" or "medium" or "thick") width = word switch { "thin" => 0.75, "medium" => 1.5, _ => 2.25 };
            else style = word;
        return (width, style, color);
    }

    private static string Dash(XElem e, double line)
    {
        var width = Math.Max(line, 0.5);
        double Part(string name, double missing) => OdfUnits.Percent(e[name]) ?? (OdfUnits.Points(e[name]) is { } p ? p / width : missing);
        // a length of nothing is a dot
        double Dot(string name) => Part(name, 0) is > 0 and var v ? v : 1;
        int one = Math.Clamp(e.Int("draw:dots1") ?? 1, 0, 20), two = Math.Clamp(e.Int("draw:dots2") ?? 0, 0, 20);
        double gap = Part("draw:distance", 1), first = Dot("draw:dots1-length"), second = Dot("draw:dots2-length");
        var all = new List<double>();
        for (var i = 0; i < one; i++) all.AddRange([first, gap]);
        for (var i = 0; i < two; i++) all.AddRange([second, gap]);
        if (all.Count == 0) return "";
        foreach (var name in new[] { "sysDot", "dot", "sysDash", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot", "sysDashDot", "sysDashDotDot" })
        {
            var p = ShapeLook.PresetDash(name);
            if (p.Count == all.Count && p.Zip(all).All(x => Math.Abs(x.First - x.Second) <= 0.2 * Math.Max(1, x.First))) return $"<a:prstDash val=\"{name}\"/>";
            // the dots may come first
            if (p.Count == all.Count && p.Count > 2 && p.Zip([.. all[^2..], .. all[..^2]]).All(x => Math.Abs(x.First - x.Second) <= 0.2 * Math.Max(1, x.First))) return $"<a:prstDash val=\"{name}\"/>";
        }
        static string Share(double v) => Math.Round(Math.Clamp(v, 0.01, 1000) * 100000).ToString(CultureInfo.InvariantCulture);
        return $"<a:custDash>{string.Concat(all.Chunk(2).Select(p => $"<a:ds d=\"{Share(p[0])}\" sp=\"{Share(p[1])}\"/>"))}</a:custDash>";
    }

    /// <summary>What kind of arrow a marker draws.</summary>
    private static string HeadType(XElem marker)
    {
        var name = (marker["draw:display-name"] ?? marker["draw:name"] ?? "").ToLowerInvariant();
        foreach (var (word, type) in new[] { ("oval", "oval"), ("circle", "oval"), ("stealth", "stealth"), ("concave", "stealth"), ("diamond", "diamond"), ("square 45", "diamond"), ("square_20_45", "diamond"), ("open", "arrow"), ("line arrow", "arrow"), ("line_20_arrow", "arrow") })
            if (name.Contains(word, StringComparison.Ordinal)) return type;
        var steps = OdfPaths.Parse(marker["svg:d"]);
        if (OdfPaths.Bounds(steps) is not { } b) return "triangle";
        if (steps.Count(s => s.Kind == 'C') >= 3) return "oval";
        var points = steps.Where(s => s.Kind is 'M' or 'L').Select(s => (X: (s.X1 - b.Left) / Math.Max(1e-9, b.Right - b.Left), Y: (s.Y1 - b.Top) / Math.Max(1e-9, b.Bottom - b.Top))).Distinct().ToList();
        if (points.Count == 4)
        {
            // three corners of an arrow and a fourth on its axis: outside it is a diamond, inside the back is hollow
            var side = points.Where(p => p.X is < 0.1 or > 0.9).Select(p => p.Y).DefaultIfEmpty(1).Average();
            return side < 0.75 ? "diamond" : "stealth";
        }
        return points.Count > 5 ? "arrow" : "triangle";
    }

    // ───────────── effects ─────────────

    /// <summary>An a:effectLst with shadow, glow and soft edges; "" without any.</summary>
    public string Effects(OdfGraphics g)
    {
        var sb = new StringBuilder();
        if (g.Points("loext:glow-radius") is > 0 and var glow)
            sb.Append(CultureInfo.InvariantCulture, $"<a:glow rad=\"{Units.PtToEmu(glow)}\">{Color(OdfUnits.Color(g["loext:glow-color"]) ?? Rgba.Black, 1 - (OdfUnits.Percent(g["loext:glow-transparency"]) ?? 0))}</a:glow>");
        if (g["draw:shadow"] == "visible")
        {
            double dx = g.Points("draw:shadow-offset-x"), dy = g.Points("draw:shadow-offset-y"), angle = (Math.Atan2(dy, dx) * 180 / Math.PI + 360) % 360;
            sb.Append(CultureInfo.InvariantCulture, $"<a:outerShdw blurRad=\"{Units.PtToEmu(g.Points("loext:shadow-blur"))}\" dist=\"{Units.PtToEmu(Math.Sqrt(dx * dx + dy * dy))}\" dir=\"{Math.Round(angle * 60000)}\" algn=\"ctr\" rotWithShape=\"0\">")
                .Append(Color(OdfUnits.Color(g["draw:shadow-color"]) ?? new Rgba(0xFF808080), OdfUnits.Percent(g["draw:shadow-opacity"]) ?? 1)).Append("</a:outerShdw>");
        }
        if (g.Points("loext:softedge-radius") is > 0 and var soft) sb.Append(CultureInfo.InvariantCulture, $"<a:softEdge rad=\"{Units.PtToEmu(soft)}\"/>");
        return sb.Length == 0 ? "" : $"<a:effectLst>{sb}</a:effectLst>";
    }
}
