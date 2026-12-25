using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>What a shape's inside or line is painted with.</summary>
public abstract record Fill
{
    public static readonly Fill None = new NoFill();
}

public sealed record NoFill : Fill;

public sealed record SolidFill(Rgba Color) : Fill;

public enum GradientKind : byte { Linear, Circle, Rectangle }

/// <summary>Colors changing along a direction (degrees, clockwise from left-to-right) or outwards from a focus rectangle (fractions of the box).</summary>
public sealed record GradientFill(IReadOnlyList<(double Position, Rgba Color)> Stops, GradientKind Kind, double Angle, bool Scaled, BoxD Focus) : Fill
{
    /// <summary>The colors run outwards along the shape's own outline (<see cref="Kind"/> says the closest simple form).</summary>
    public bool FollowsShape { get; init; }
    /// <summary>False: the colors keep their direction on the page when the shape is turned.</summary>
    public bool TurnsWithShape { get; init; } = true;
    /// <summary>The part of the box the colors run over (fractions, a:tileRect); the empty box = all of it.</summary>
    public BoxD Tile { get; init; }
    /// <summary>What lies outside of <see cref="Tile"/>: "none" (repeated), "x", "y", "xy" (mirrored).</summary>
    public string Flip { get; init; } = "none";
}

/// <summary>An 8 × 8 pixel pattern by its DrawingML name ("pct25", "ltUpDiag").</summary>
public sealed record PatternFill(string Name, Rgba Foreground, Rgba Background) : Fill;

/// <summary>A picture; the element holds a:blip, a:srcRect and a:stretch or a:tile.</summary>
public sealed record PictureFill(XElem Element) : Fill;

public enum LineCap : byte { Flat, Round, Square }

public enum LineJoin : byte { Round, Bevel, Miter }

public enum ArrowKind : byte { None, Triangle, Stealth, Diamond, Oval, Open }

/// <summary>An arrow head; width and length are 0 small, 1 medium, 2 large.</summary>
public readonly record struct ArrowHead(ArrowKind Kind, int Width, int Length);

/// <summary>An outline. Width in points; dashes in line widths (on, off, on…), empty = solid.</summary>
public sealed record LineLook(Fill Fill, double Width)
{
    public IReadOnlyList<double> Dash { get; init; } = [];
    public LineCap Cap { get; init; }
    public LineJoin Join { get; init; }
    public ArrowHead Head { get; init; }
    public ArrowHead Tail { get; init; }

    /// <summary>"dbl", "thickThin", "thinThick", "tri"; null = one line.</summary>
    public string? Compound { get; init; }

    public static readonly LineLook None = new(Fill.None, 0);

    public bool Visible => Fill is not NoFill;
}

/// <summary>A soft shadow outside a shape: points and degrees (0 = right, 90 = down).</summary>
public sealed record ShadowLook(Rgba Color, double Blur, double Distance, double Angle, double ScaleX = 1, double ScaleY = 1);

/// <summary>
/// The look of a shape after its own properties (a:spPr) and its style (references into the theme's lists of fills, lines and
/// effects) are put together.
/// </summary>
public sealed record ShapeLook(Fill Fill, LineLook Line, ShadowLook? Shadow, Rgba? TextColor)
{
    /// <param name="spPr">The shape's own properties; they win.</param>
    /// <param name="style">wps:style / xdr:style: a:lnRef, a:fillRef, a:effectRef, a:fontRef.</param>
    /// <param name="groupFill">What a:grpFill means here.</param>
    public static ShapeLook Resolve(XElem? spPr, XElem? style, Theme theme, Fill? groupFill = null)
    {
        var scheme = theme.FormatScheme;
        XElem? fillRef = style?.Child("a:fillRef"), lineRef = style?.Child("a:lnRef"), effectRef = style?.Child("a:effectRef"), fontRef = style?.Child("a:fontRef");

        var fill = FillOf(spPr, theme, null, groupFill);
        if (fill is null && fillRef?.Int("idx") is > 0 and var fi)
        {
            var color = theme.ColorIn(fillRef);
            var list = fi > 1000 ? scheme?.Child("a:bgFillStyleLst") : scheme?.Child("a:fillStyleLst");
            fill = ByIndex(list, fi > 1000 ? fi - 1001 : fi - 1) is { } e ? ReadFill(e, theme, color, groupFill) : color is { } c ? new SolidFill(c) : null;
        }

        LineLook? themed = null;
        if (lineRef?.Int("idx") is > 0 and var li)
        {
            var color = theme.ColorIn(lineRef);
            themed = ByIndex(scheme?.Child("a:lnStyleLst"), li - 1) is { } e ? ReadLine(e, theme, color, null)
                : color is { } c ? new LineLook(new SolidFill(c), li switch { 1 => 0.5, 2 => 1, _ => 1.5 }) { Join = LineJoin.Miter } : null;
        }
        var line = spPr?.Child("a:ln") is { } ln ? ReadLine(ln, theme, null, themed) : themed ?? LineLook.None;

        var effects = spPr?.Child("a:effectLst");
        ShadowLook? shadow = null;
        if (effects is not null) shadow = ReadShadow(effects, theme, null);
        else if (effectRef?.Int("idx") is > 0 and var ei && ByIndex(scheme?.Child("a:effectStyleLst"), ei - 1) is { } es) shadow = ReadShadow(es.Child("a:effectLst"), theme, theme.ColorIn(effectRef));

        return new ShapeLook(fill ?? Fill.None, line, shadow, theme.ColorIn(fontRef));
    }

    private static XElem? ByIndex(XElem? list, int index) => list is not null && index >= 0 && index < list.Children.Count ? list.Children[index] : null;

    /// <summary>The fill among the children of an element (a:spPr, a:ln, a:rPr, a:tcPr); null when it names none.</summary>
    public static Fill? FillOf(XElem? parent, Theme theme, Rgba? placeholder = null, Fill? groupFill = null)
    {
        foreach (var c in parent?.Children ?? [])
            if (ReadFill(c, theme, placeholder, groupFill) is { } f) return f;
        return null;
    }

    /// <summary>One fill element; null when it is something else.</summary>
    public static Fill? ReadFill(XElem e, Theme theme, Rgba? placeholder = null, Fill? groupFill = null)
    {
        switch (e.Name)
        {
            case "a:noFill": return Fill.None;
            case "a:solidFill": return theme.ColorIn(e, placeholder) is { } c ? new SolidFill(c) : Fill.None;
            case "a:grpFill": return groupFill ?? Fill.None;
            case "a:blipFill": return new PictureFill(e);
            case "a:pattFill":
                return new PatternFill(e["prst"] ?? "pct50", theme.ColorIn(e.Child("a:fgClr"), placeholder) ?? Rgba.Black, theme.ColorIn(e.Child("a:bgClr"), placeholder) ?? Rgba.White);
            case "a:gradFill":
            {
                var stops = new List<(double, Rgba)>();
                foreach (var gs in e.Child("a:gsLst")?.ChildrenNamed("a:gs") ?? [])
                    if (theme.ColorIn(gs, placeholder) is { } color) stops.Add(((gs.Double("pos") ?? 0) / 100000, color));
                if (stops.Count == 0) return Fill.None;
                stops.Sort((a, b) => a.Item1.CompareTo(b.Item1));
                var turns = e.Bool("rotWithShape") ?? true;
                var tr = e.Child("a:tileRect");
                var tile = tr is null || tr.Attrs.Length == 0 ? default : new BoxD(Part(tr, "l"), Part(tr, "t"), 1 - Part(tr, "r"), 1 - Part(tr, "b"));
                if (e.Child("a:path") is { } path)
                {
                    var r = path.Child("a:fillToRect");
                    var focus = new BoxD(Part(r, "l"), Part(r, "t"), 1 - Part(r, "r"), 1 - Part(r, "b"));
                    return new GradientFill(stops, path["path"] == "circle" ? GradientKind.Circle : GradientKind.Rectangle, 0, false, focus) { FollowsShape = path["path"] == "shape", TurnsWithShape = turns, Tile = tile, Flip = e["flip"] ?? "none" };
                }
                var lin = e.Child("a:lin");
                return new GradientFill(stops, GradientKind.Linear, (lin?.Double("ang") ?? 0) / 60000, lin?.Bool("scaled") ?? false, default) { TurnsWithShape = turns, Tile = tile, Flip = e["flip"] ?? "none" };
            }
            default: return null;
        }

        static double Part(XElem? r, string side) => (r?.Double(side) ?? 0) / 100000;
    }

    /// <summary>An a:ln; what it leaves out comes from <paramref name="under"/> (the theme's line).</summary>
    public static LineLook ReadLine(XElem ln, Theme theme, Rgba? placeholder, LineLook? under)
    {
        var fill = FillOf(ln, theme, placeholder) ?? under?.Fill ?? Fill.None;
        var width = ln.Double("w") is { } w ? w / Units.EmuPerPoint : under?.Width ?? 0.75;
        return new LineLook(fill, width)
        {
            Dash = ReadDash(ln) ?? under?.Dash ?? [],
            Cap = ln["cap"] switch { "rnd" => LineCap.Round, "sq" => LineCap.Square, "flat" => LineCap.Flat, _ => under?.Cap ?? LineCap.Flat },
            Join = ln.Child("a:miter") is not null ? LineJoin.Miter : ln.Child("a:bevel") is not null ? LineJoin.Bevel : ln.Child("a:round") is not null ? LineJoin.Round : under?.Join ?? LineJoin.Round,
            Head = ln.Child("a:headEnd") is { } h ? ReadArrow(h) : under?.Head ?? default,
            Tail = ln.Child("a:tailEnd") is { } t ? ReadArrow(t) : under?.Tail ?? default,
            Compound = ln["cmpd"] is { } cm ? cm == "sng" ? null : cm : under?.Compound,
        };
    }

    private static ArrowHead ReadArrow(XElem e) => new(
        e["type"] switch { "triangle" => ArrowKind.Triangle, "stealth" => ArrowKind.Stealth, "diamond" => ArrowKind.Diamond, "oval" => ArrowKind.Oval, "arrow" => ArrowKind.Open, _ => ArrowKind.None },
        Size(e["w"]), Size(e["len"]));

    private static int Size(string? s) => s switch { "sm" => 0, "lg" => 2, _ => 1 };

    private static IReadOnlyList<double>? ReadDash(XElem ln)
    {
        if (ln.Child("a:custDash") is { } cust)
            return [.. cust.ChildrenNamed("a:ds").SelectMany(d => new[] { (d.Double("d") ?? 100000) / 100000, (d.Double("sp") ?? 100000) / 100000 })];
        return ln.Child("a:prstDash")?["val"] is { } name ? PresetDash(name) : null;
    }

    /// <summary>The dashes of a:prstDash in line widths.</summary>
    public static IReadOnlyList<double> PresetDash(string? name) => name switch
    {
        "dot" => [1, 3], "dash" => [4, 3], "lgDash" => [8, 3], "dashDot" => [4, 3, 1, 3], "lgDashDot" => [8, 3, 1, 3], "lgDashDotDot" => [8, 3, 1, 3, 1, 3],
        "sysDash" => [3, 1], "sysDot" => [1, 1], "sysDashDot" => [3, 1, 1, 1], "sysDashDotDot" => [3, 1, 1, 1, 1, 1], _ => [],
    };

    /// <summary>The outer shadow of an effect list; other effects are not drawn.</summary>
    public static ShadowLook? ReadShadow(XElem? effects, Theme theme, Rgba? placeholder)
    {
        if (effects?.Child("a:outerShdw") is not { } s || theme.ColorIn(s, placeholder) is not { } c || c.A == 0) return null;
        return new ShadowLook(c, (s.Double("blurRad") ?? 0) / Units.EmuPerPoint, (s.Double("dist") ?? 0) / Units.EmuPerPoint, (s.Double("dir") ?? 0) / 60000, (s.Double("sx") ?? 100000) / 100000, (s.Double("sy") ?? 100000) / 100000);
    }
}
