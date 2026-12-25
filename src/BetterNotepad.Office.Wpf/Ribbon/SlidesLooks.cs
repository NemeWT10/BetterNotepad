using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>Colors of a theme as "RRGGBB"; dark 1 and light 1 stay black and white. The value of "slides.colors.set".</summary>
public sealed record ColorSet(string Id, string Dark2, string Light2, string Accent1, string Accent2, string Accent3, string Accent4, string Accent5, string Accent6, string Link, string VisitedLink);

/// <summary>Heading and body font of a theme. The value of "slides.themefonts.set".</summary>
public sealed record FontSet(string Heading, string Body);

/// <summary>A picture style: the outline the picture is cut to and what lies around it. The value of "slides.picture.style" is its <see cref="Id"/>.</summary>
/// <param name="Preset">Name of the shape (a:prstGeom).</param>
/// <param name="LineWidth">Points; 0 = no line.</param>
/// <param name="SoftEdge">Points; 0 = sharp.</param>
public sealed record PictureFrame(string Id, string Preset, Rgba Line, double LineWidth, bool Shadow = false, double SoftEdge = 0, bool Reflection = false);

/// <summary>
/// The ready looks of a presentation: what their pictures in the ribbon show, and the DrawingML each of them stands for, so the picture and the
/// result cannot drift apart. All of it is ordinary PowerPoint content.
/// </summary>
public static class SlidesLooks
{
    // ── shapes ──

    /// <summary>"1.dk1" … "6.accent6": six kinds from an outline to the intense look, each in seven colors.</summary>
    public static IReadOnlyList<RibbonChoice> ShapeStyles(Theme theme, RibbonLabels labels)
    {
        var list = new List<RibbonChoice>(42);
        for (var row = 1; row <= 6; row++)
            foreach (var slot in new[] { "dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6" })
            {
                var value = string.Create(CultureInfo.InvariantCulture, $"{row}.{slot}");
                list.Add(new RibbonChoice(value, labels[string.Create(CultureInfo.InvariantCulture, $"shapestyle.{row}")] + " — " + labels["color." + slot], new ShapeStyleLook(ShapeLook.Resolve(null, Read(ShapeStyle(value)), theme))));
            }
        return list;
    }

    /// <summary>The p:style of a shape style.</summary>
    public static string ShapeStyle(string value)
    {
        string slot = value[2..], own = Slot(slot), dark = $"<a:schemeClr val=\"{slot}\"><a:shade val=\"15000\"/></a:schemeClr>";
        const string light = "<a:schemeClr val=\"lt1\"/>";
        return value[0] switch
        {
            '1' => Style(2, own, 1, light, 0, own, "dk1"),
            '2' => Style(2, dark, 1, own, 0, own, "lt1"),
            '3' => Style(3, light, 1, own, 1, own, "lt1"),
            '4' => Style(1, own, 2, own, 1, own, "dk1"),
            '5' => Style(1, own, 3, own, 2, own, "lt1"),
            _ => Style(0, own, 3, own, 3, own, "lt1"),
        };

        static string Style(int line, string lineColor, int fill, string fillColor, int effect, string effectColor, string font) => string.Create(CultureInfo.InvariantCulture,
            $"<p:style><a:lnRef idx=\"{line}\">{lineColor}</a:lnRef><a:fillRef idx=\"{fill}\">{fillColor}</a:fillRef><a:effectRef idx=\"{effect}\">{effectColor}</a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"{font}\"/></a:fontRef></p:style>");
    }

    /// <summary>"light.down", "dark.center"…: gradients of one color, for "slides.object.fill.gradient".</summary>
    public static IReadOnlyList<RibbonChoice> Gradients(Theme theme, RibbonLabels labels) =>
        [.. new[] { "light", "dark" }.SelectMany(static _ => new[] { "down", "right", "corner", "center" }, static (tone, way) => (tone, way)).Select(g =>
            new RibbonChoice(g.tone + "." + g.way, labels["gradient." + g.way], new FillLook(ShapeLook.ReadFill(Read(Gradient(g.tone + "." + g.way, Slot("accent1"))), theme) ?? Fill.None, 0)) { Heading = labels["gradient.heading." + g.tone] })];

    /// <summary>The a:gradFill of a gradient made from a color.</summary>
    /// <param name="color">The shape's color now: an a:schemeClr or a:srgbClr element.</param>
    public static string Gradient(string value, string color)
    {
        var light = value.StartsWith("light", StringComparison.Ordinal);
        var way = value[(value.IndexOf('.') + 1)..];
        var from = light ? With("<a:lumMod val=\"40000\"/><a:lumOff val=\"60000\"/>") : color;
        var to = light ? color : With("<a:lumMod val=\"50000\"/>");
        var direction = way == "center" ? "<a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path>" : $"<a:lin ang=\"{way switch { "right" => 0, "corner" => 2700000, _ => 5400000 }}\" scaled=\"{(way == "corner" ? 1 : 0)}\"/>";
        return $"<a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\">{from}</a:gs><a:gs pos=\"100000\">{to}</a:gs></a:gsLst>{direction}</a:gradFill>";

        string With(string change)
        {
            var name = color[1..color.IndexOf(' ')];
            return color.EndsWith("/>", StringComparison.Ordinal) ? $"{color[..^2]}>{change}</{name}>" : color.Insert(color.LastIndexOf("</", StringComparison.Ordinal), change);
        }
    }

    private static readonly string[] PatternNames = ["pct5", "pct25", "pct50", "ltHorz", "ltVert", "ltUpDiag", "wdUpDiag", "smGrid", "lgGrid", "smCheck", "trellis", "diagBrick"];

    /// <summary>Patterns by their DrawingML names, for "slides.object.fill.pattern".</summary>
    public static IReadOnlyList<RibbonChoice> Patterns(Theme theme, RibbonLabels labels) =>
        [.. PatternNames.Select((n, i) => new RibbonChoice(n, labels["pattern"] + " " + (i + 1).ToString(labels.Culture), new FillLook(new PatternFill(n, theme.Color("accent1") ?? Rgba.Black, theme.Color("lt1") ?? Rgba.White), 0)))];

    // ── effects ──

    /// <summary>The a:outerShdw of a shadow of the ribbon ("bottomRight", "center"…).</summary>
    public static string Shadow(string value)
    {
        const string color = "<a:prstClr val=\"black\"><a:alpha val=\"40000\"/></a:prstClr>";
        if (value == "center") return $"<a:outerShdw blurRad=\"63500\" sx=\"102000\" sy=\"102000\" algn=\"ctr\" rotWithShape=\"0\">{color}</a:outerShdw>";
        var (way, align) = value switch { "bottom" => (5400000, "t"), "bottomLeft" => (8100000, "tr"), "right" => (0, "l"), "left" => (10800000, "r"), "topRight" => (18900000, "bl"), "top" => (16200000, "b"), "topLeft" => (13500000, "br"), _ => (2700000, "tl") };
        return $"<a:outerShdw blurRad=\"50800\" dist=\"38100\" dir=\"{way}\" algn=\"{align}\" rotWithShape=\"0\">{color}</a:outerShdw>";
    }

    /// <summary>The a:reflection of "tight", "half" or "full".</summary>
    public static string Reflection(string value) =>
        $"<a:reflection blurRad=\"6350\" stA=\"{(value == "tight" ? 52000 : 50000)}\" endA=\"300\" endPos=\"{value switch { "tight" => 35000, "half" => 55000, _ => 90000 }}\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>";

    /// <summary>The a:glow of "accent1.5" … "accent6.18": color and reach in points.</summary>
    public static string Glow(string value)
    {
        var dot = value.IndexOf('.');
        return $"<a:glow rad=\"{Units.PtToEmu(double.Parse(value[(dot + 1)..], CultureInfo.InvariantCulture))}\"><a:schemeClr val=\"{value[..dot]}\"><a:satMod val=\"175000\"/><a:alpha val=\"40000\"/></a:schemeClr></a:glow>";
    }

    /// <summary>"accent1.5" … "accent6.18" for "slides.object.glow".</summary>
    public static IReadOnlyList<RibbonChoice> Glows(Theme theme, RibbonLabels labels) => [.. new[] { 5, 11, 18 }.SelectMany(static _ => Enumerable.Range(1, 6), static (size, n) => (size, slot: "accent" + n)).Select(g =>
        new RibbonChoice(string.Create(CultureInfo.InvariantCulture, $"{g.slot}.{g.size}"), string.Create(labels.Culture, $"{labels["color." + g.slot]}, {g.size} {labels["unit.pt"]}"), new GlowLook(theme.Color(g.slot) ?? Rgba.Black, g.size)))];

    /// <summary>The a:softEdge that fades over so many points.</summary>
    public static string SoftEdge(double points) => $"<a:softEdge rad=\"{Units.PtToEmu(points)}\"/>";

    // ── WordArt ──

    /// <summary>"solid.accent1", "outline.accent2", "gradient.accent6"…: six colors in three kinds; then "classic.0" … "classic.19", the looks PowerPoint has built in.</summary>
    public static IReadOnlyList<RibbonChoice> WordArt(Theme theme, RibbonLabels labels) =>
    [
        .. new[] { "solid", "outline", "gradient" }.SelectMany(static _ => Enumerable.Range(1, 6), static (kind, n) => (kind, slot: "accent" + n)).Select(w =>
            new RibbonChoice(w.kind + "." + w.slot, labels["wordart." + w.kind] + " — " + labels["color." + w.slot], LookOf(w.kind + "." + w.slot, theme)) { Heading = labels["wordart.heading.theme"] }),
        .. Enumerable.Range(0, ClassicWordArt.Length).Select(i => new RibbonChoice(string.Create(CultureInfo.InvariantCulture, $"classic.{i}"), labels["wordart.classic"] + " " + (i + 1).ToString(labels.Culture), LookOf(string.Create(CultureInfo.InvariantCulture, $"classic.{i}"), theme)) { Heading = labels["wordart.heading.classic"] }),
    ];

    private static WordArtLook LookOf(string value, Theme theme)
    {
        var run = Read("<a:rPr>" + WordArtProperties(value) + "</a:rPr>");
        return new WordArtLook(ShapeLook.FillOf(run, theme) ?? Fill.None, run.Child("a:ln") is { } ln ? ShapeLook.ReadLine(ln, theme, null, null) : LineLook.None, ShapeLook.ReadShadow(run.Child("a:effectLst"), theme, null));
    }

    /// <summary>What a WordArt look puts into a:rPr, in the order of the file format: a:ln, the fill, a:effectLst.</summary>
    public static string WordArtProperties(string value)
    {
        var dot = value.IndexOf('.');
        string kind = value[..dot], slot = value[(dot + 1)..];
        if (kind == "classic") return ClassicWordArt[int.Parse(slot, CultureInfo.InvariantCulture)] is var look ? look[look.IndexOf('<')..] : "";
        var line = kind == "outline" ? $"<a:ln w=\"12700\"><a:solidFill>{Slot(slot)}</a:solidFill></a:ln>" : "<a:ln><a:noFill/></a:ln>";
        return line + WordArtFill(kind, slot) + (kind == "gradient" ? "<a:effectLst/>" : $"<a:effectLst>{Shadow("bottomRight")}</a:effectLst>");
    }

    /// <summary>The attributes a look sets on a:rPr itself: capitals, and space between the letters in hundredths of a point.</summary>
    public static (bool Capitals, int Spacing) WordArtLetters(string value)
    {
        if (!value.StartsWith("classic.", StringComparison.Ordinal)) return (false, 0);
        var look = ClassicWordArt[int.Parse(value.AsSpan(8), CultureInfo.InvariantCulture)];
        var at = look.IndexOf("spc=", StringComparison.Ordinal);
        return (look.StartsWith("caps", StringComparison.Ordinal), at is < 0 or > 5 ? 0 : int.Parse(look.AsSpan(at + 4, look.IndexOf(' ', at) - at - 4), CultureInfo.InvariantCulture));
    }

    private static readonly string[] ClassicWordArt =
        """
            <a:ln w="12700"><a:solidFill><a:schemeClr val="tx2"><a:satMod val="155000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="bg2"><a:tint val="85000"/><a:satMod val="155000"/></a:schemeClr></a:solidFill><a:effectLst><a:outerShdw blurRad="41275" dist="20320" dir="1800000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="18000"><a:solidFill><a:schemeClr val="accent2"><a:satMod val="140000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:noFill/><a:effectLst><a:outerShdw blurRad="25500" dist="23000" dir="7020000" algn="tl"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="18415" cmpd="sng"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst><a:outerShdw blurRad="63500" dir="3600000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="70000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="10160"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst><a:outerShdw blurRad="38100" dist="32000" dir="5400000" algn="tl"><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="19050"><a:solidFill><a:schemeClr val="tx2"><a:tint val="1000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent3"/></a:solidFill><a:effectLst><a:outerShdw blurRad="50000" dist="50800" dir="7500000" algn="tl"><a:srgbClr val="000000"><a:shade val="5000"/><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst>
            spc=100 <a:ln w="18000"><a:solidFill><a:schemeClr val="accent1"><a:satMod val="200000"/><a:tint val="72000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent1"><a:satMod val="280000"/><a:tint val="100000"/><a:alpha val="5700"/></a:schemeClr></a:solidFill><a:effectLst><a:outerShdw blurRad="25000" dist="20000" dir="16020000" algn="tl"><a:schemeClr val="accent1"><a:satMod val="200000"/><a:shade val="1000"/><a:alpha val="60000"/></a:schemeClr></a:outerShdw></a:effectLst>
            spc=50 <a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="accent6"><a:satMod val="120000"/><a:shade val="80000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent6"><a:tint val="1000"/></a:schemeClr></a:solidFill><a:effectLst><a:glow rad="53100"><a:schemeClr val="accent6"><a:satMod val="180000"/><a:alpha val="30000"/></a:schemeClr></a:glow></a:effectLst>
            spc=50 <a:ln w="13500"><a:solidFill><a:schemeClr val="accent1"><a:shade val="2500"/><a:alpha val="6500"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent1"><a:tint val="3000"/><a:alpha val="95000"/></a:schemeClr></a:solidFill><a:effectLst><a:innerShdw blurRad="50900" dist="38500" dir="13500000"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:innerShdw></a:effectLst>
            <a:ln w="900" cmpd="sng"><a:solidFill><a:schemeClr val="accent1"><a:satMod val="190000"/><a:alpha val="55000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent1"><a:satMod val="200000"/><a:tint val="3000"/></a:schemeClr></a:solidFill><a:effectLst><a:innerShdw blurRad="101600" dist="76200" dir="5400000"><a:schemeClr val="accent1"><a:satMod val="190000"/><a:tint val="100000"/><a:alpha val="74000"/></a:schemeClr></a:innerShdw></a:effectLst>
            spc=200 <a:ln w="29210"><a:solidFill><a:schemeClr val="accent3"><a:tint val="10000"/></a:schemeClr></a:solidFill></a:ln><a:solidFill><a:schemeClr val="accent3"><a:satMod val="200000"/><a:alpha val="50000"/></a:schemeClr></a:solidFill><a:effectLst><a:innerShdw blurRad="50800" dist="50800" dir="8100000"><a:srgbClr val="7D7D7D"><a:alpha val="73000"/></a:srgbClr></a:innerShdw></a:effectLst>
            <a:ln w="31550" cmpd="sng"><a:gradFill><a:gsLst><a:gs pos="25000"><a:schemeClr val="accent1"><a:shade val="25000"/><a:satMod val="190000"/></a:schemeClr></a:gs><a:gs pos="80000"><a:schemeClr val="accent1"><a:tint val="75000"/><a:satMod val="190000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst><a:outerShdw blurRad="41275" dist="12700" dir="12000000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="31550" cmpd="sng"><a:gradFill><a:gsLst><a:gs pos="70000"><a:schemeClr val="accent6"><a:shade val="50000"/><a:satMod val="190000"/></a:schemeClr></a:gs><a:gs pos="0"><a:schemeClr val="accent6"><a:tint val="77000"/><a:satMod val="180000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:prstDash val="solid"/></a:ln><a:solidFill><a:schemeClr val="accent6"><a:tint val="15000"/><a:satMod val="200000"/></a:schemeClr></a:solidFill><a:effectLst><a:outerShdw blurRad="50800" dist="40000" dir="5400000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:shade val="5000"/><a:satMod val="120000"/><a:alpha val="33000"/></a:srgbClr></a:outerShdw></a:effectLst>
            <a:ln w="10541" cmpd="sng"><a:solidFill><a:srgbClr val="7D7D7D"><a:tint val="100000"/><a:shade val="100000"/><a:satMod val="110000"/></a:srgbClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"><a:tint val="40000"/><a:satMod val="250000"/></a:srgbClr></a:gs><a:gs pos="9000"><a:srgbClr val="FFFFFF"><a:tint val="52000"/><a:satMod val="300000"/></a:srgbClr></a:gs><a:gs pos="50000"><a:srgbClr val="FFFFFF"><a:shade val="20000"/><a:satMod val="300000"/></a:srgbClr></a:gs><a:gs pos="79000"><a:srgbClr val="FFFFFF"><a:tint val="52000"/><a:satMod val="300000"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"><a:tint val="40000"/><a:satMod val="250000"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst/>
            <a:ln w="10541" cmpd="sng"><a:solidFill><a:schemeClr val="accent1"><a:shade val="88000"/><a:satMod val="110000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:tint val="40000"/><a:satMod val="250000"/></a:schemeClr></a:gs><a:gs pos="9000"><a:schemeClr val="accent1"><a:tint val="52000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="accent1"><a:shade val="20000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="79000"><a:schemeClr val="accent1"><a:tint val="52000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent1"><a:tint val="40000"/><a:satMod val="250000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst/>
            <a:ln w="24500" cmpd="dbl"><a:solidFill><a:schemeClr val="accent2"><a:shade val="85000"/><a:satMod val="155000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:gradFill><a:gsLst><a:gs pos="10000"><a:schemeClr val="accent2"><a:tint val="10000"/><a:satMod val="155000"/></a:schemeClr></a:gs><a:gs pos="60000"><a:schemeClr val="accent2"><a:tint val="30000"/><a:satMod val="155000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"><a:tint val="73000"/><a:satMod val="155000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="7020000" algn="tl"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst>
            spc=300 <a:ln w="11430" cmpd="sng"><a:solidFill><a:schemeClr val="accent1"><a:tint val="10000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:gradFill><a:gsLst><a:gs pos="10000"><a:schemeClr val="accent1"><a:tint val="83000"/><a:shade val="100000"/><a:satMod val="200000"/></a:schemeClr></a:gs><a:gs pos="75000"><a:schemeClr val="accent1"><a:tint val="100000"/><a:shade val="50000"/><a:satMod val="150000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:glow rad="45500"><a:schemeClr val="accent1"><a:satMod val="220000"/><a:alpha val="35000"/></a:schemeClr></a:glow></a:effectLst>
            <a:ln w="1905"/><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent6"><a:shade val="20000"/><a:satMod val="200000"/></a:schemeClr></a:gs><a:gs pos="78000"><a:schemeClr val="accent6"><a:tint val="90000"/><a:shade val="89000"/><a:satMod val="220000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent6"><a:tint val="12000"/><a:satMod val="255000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:innerShdw blurRad="69850" dist="43180" dir="5400000"><a:srgbClr val="000000"><a:alpha val="65000"/></a:srgbClr></a:innerShdw></a:effectLst>
            <a:ln w="17780" cmpd="sng"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"><a:tint val="92000"/><a:shade val="100000"/><a:satMod val="150000"/></a:srgbClr></a:gs><a:gs pos="49000"><a:srgbClr val="000000"><a:tint val="89000"/><a:shade val="90000"/><a:satMod val="150000"/></a:srgbClr></a:gs><a:gs pos="50000"><a:srgbClr val="000000"><a:tint val="100000"/><a:shade val="75000"/><a:satMod val="150000"/></a:srgbClr></a:gs><a:gs pos="95000"><a:srgbClr val="000000"><a:shade val="47000"/><a:satMod val="150000"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="000000"><a:shade val="39000"/><a:satMod val="150000"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:outerShdw blurRad="50800" algn="tl" rotWithShape="0"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>
            <a:ln w="17780" cmpd="sng"><a:solidFill><a:schemeClr val="accent1"><a:tint val="3000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:gradFill><a:gsLst><a:gs pos="10000"><a:schemeClr val="accent1"><a:tint val="63000"/><a:sat val="105000"/></a:schemeClr></a:gs><a:gs pos="90000"><a:schemeClr val="accent1"><a:shade val="50000"/><a:satMod val="100000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:outerShdw blurRad="55000" dist="50800" dir="5400000" algn="tl"><a:srgbClr val="000000"><a:alpha val="33000"/></a:srgbClr></a:outerShdw></a:effectLst>
            caps <a:ln w="9000" cmpd="sng"><a:solidFill><a:schemeClr val="accent4"><a:shade val="50000"/><a:satMod val="120000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent4"><a:shade val="20000"/><a:satMod val="245000"/></a:schemeClr></a:gs><a:gs pos="43000"><a:schemeClr val="accent4"><a:satMod val="255000"/></a:schemeClr></a:gs><a:gs pos="48000"><a:schemeClr val="accent4"><a:shade val="85000"/><a:satMod val="255000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent4"><a:shade val="20000"/><a:satMod val="245000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:reflection blurRad="12700" stA="28000" endPos="45000" dist="1000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>
            """.Split('\n', StringSplitOptions.TrimEntries);

    private static string WordArtFill(string kind, string slot) => kind switch { "outline" => $"<a:solidFill>{Slot("lt1")}</a:solidFill>", "gradient" => Gradient("light.down", Slot(slot)), _ => $"<a:solidFill>{Slot(slot)}</a:solidFill>" };

    // ── pictures ──

    public static IReadOnlyList<PictureFrame> PictureFrames { get; } =
    [
        new("frame.white", "rect", Rgba.White, 7, Shadow: true), new("frame.black", "rect", Rgba.Black, 7), new("frame.thin", "rect", new Rgba(0xFF7F7F7F), 1), new("shadow", "rect", Rgba.White, 0, Shadow: true),
        new("rounded", "roundRect", Rgba.White, 0), new("rounded.reflection", "roundRect", Rgba.White, 0, Reflection: true), new("snip", "snip2DiagRect", Rgba.White, 7, Shadow: true), new("round2", "round2DiagRect", Rgba.White, 7, Shadow: true),
        new("oval", "ellipse", Rgba.White, 0), new("oval.black", "ellipse", Rgba.Black, 5), new("soft", "rect", Rgba.White, 0, SoftEdge: 9), new("oval.soft", "ellipse", Rgba.White, 0, SoftEdge: 9),
    ];

    public static IReadOnlyList<RibbonChoice> PictureStyles(RibbonLabels labels) => [.. PictureFrames.Select(f => new RibbonChoice(f.Id, labels["picturestyle." + f.Id], new PictureStyleLook(f)))];

    /// <summary>"none", "grayscale", "washout", "blackwhite", "accent1"… for "slides.picture.recolor".</summary>
    public static IReadOnlyList<RibbonChoice> Recolors(Theme theme, RibbonLabels labels) =>
    [
        .. new[] { "none", "grayscale", "washout", "blackwhite" }.Select(k => new RibbonChoice(k, labels["recolor." + k], new RecolorLook(k, null))),
        .. Enumerable.Range(1, 6).Select(i => new RibbonChoice("accent" + i, labels["color.accent" + i], new RecolorLook("tint", theme.Color("accent" + i)))),
    ];

    /// <summary>What a recolor choice puts into a:blip ("" for "none"); brightness and contrast go into an a:lum of their own.</summary>
    public static string Recolor(string value) => value switch
    {
        "none" => "", "grayscale" => "<a:grayscl/>", "washout" => "<a:lum bright=\"70000\" contrast=\"-70000\"/>", "blackwhite" => "<a:biLevel thresh=\"50000\"/>",
        _ => $"<a:duotone><a:prstClr val=\"black\"/><a:schemeClr val=\"{value}\"><a:tint val=\"45000\"/><a:satMod val=\"400000\"/></a:schemeClr></a:duotone>",
    };

    // ── themes ──

    /// <summary>Color sets under the names and with the values Office gives them.</summary>
    public static IReadOnlyList<ColorSet> ColorSets { get; } =
    [
        new("office", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"),
        new("office2013", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"),
        new("grayscale", "000000", "F8F8F8", "DDDDDD", "B2B2B2", "969696", "808080", "5F5F5F", "4D4D4D", "5F5F5F", "919191"),
        new("bluewarm", "242852", "ACCBF9", "4A66AC", "629DD1", "297FD5", "7F8FA9", "5AA2AE", "9D90A0", "9454C3", "3EBBF0"),
        new("blue", "17406D", "DBEFF9", "0F6FC6", "009DD9", "0BD0D9", "10CF9B", "7CCA62", "A5C249", "F49100", "85DFD0"),
        new("blue2", "335B74", "DFE3E5", "1CADE4", "2683C6", "27CED7", "42BA97", "3E8853", "62A39F", "6EAC1C", "B26B02"),
        new("bluegreen", "373545", "CEDBE6", "3494BA", "58B6C0", "75BDA7", "7A8C8E", "84ACB6", "2683C6", "6B9F25", "9F6715"),
        new("green", "455F51", "E3DED1", "549E39", "8AB833", "C0CF3A", "029676", "4AB5C4", "0989B1", "6B9F25", "BA6906"),
        new("greenyellow", "455F51", "E2DFCC", "99CB38", "63A537", "37A76F", "44C1A3", "4EB3CF", "51C3F9", "EE7B08", "977B2D"),
        new("yellow", "39302A", "E5DEDB", "FFCA08", "F8931D", "CE8D3E", "EC7016", "E64823", "9C6A6A", "2998E3", "7F723D"),
        new("yelloworange", "4E3B30", "FBEEC9", "F0A22E", "A5644E", "B58B80", "C3986D", "A19574", "C17529", "AD1F1F", "FFC42F"),
        new("orange", "637052", "CCDDEA", "E48312", "BD582C", "865640", "9B8357", "C2BC80", "94A088", "2998E3", "8C8C8C"),
        new("orangered", "696464", "E9E5DC", "D34817", "9B2D1F", "A28E6A", "956251", "918485", "855D5D", "CC9900", "96A9A9"),
        new("red", "323232", "E5C243", "A5300F", "D55816", "E19825", "B19C7D", "7F5F52", "B27D49", "6B9F25", "B26B02"),
        new("redviolet", "454551", "D8D9DC", "E32D91", "C830CC", "4EA6DC", "4775E7", "8971E1", "D54773", "6B9F25", "8C8C8C"),
        new("violet", "373545", "DCD8DC", "AD84C6", "8784C7", "5D739A", "6997AF", "84ACB6", "6F8183", "69A020", "8C8C8C"),
        new("violet2", "632E62", "EAE5EB", "92278F", "9B57D3", "755DD9", "665EB8", "45A5ED", "5982DB", "0066FF", "666699"),
    ];

    public static IReadOnlyList<RibbonChoice> ColorSetChoices(RibbonLabels labels) => [.. ColorSets.Select(s => new RibbonChoice(s, labels["colorset." + s.Id], new ColorSetLook(s)))];

    /// <summary>Only fonts every Windows has, so the slides look the same elsewhere; Aptos comes with Microsoft 365.</summary>
    public static IReadOnlyList<FontSet> FontSets { get; } =
    [
        new("Aptos Display", "Aptos"), new("Calibri Light", "Calibri"), new("Segoe UI Semibold", "Segoe UI"), new("Arial", "Arial"), new("Arial Black", "Arial"), new("Bahnschrift", "Segoe UI"), new("Cambria", "Calibri"), new("Candara", "Candara"), new("Constantia", "Corbel"),
        new("Corbel", "Corbel"), new("Franklin Gothic Medium", "Segoe UI"), new("Georgia", "Georgia"), new("Georgia", "Verdana"), new("Palatino Linotype", "Calibri"), new("Tahoma", "Tahoma"), new("Times New Roman", "Arial"), new("Trebuchet MS", "Trebuchet MS"), new("Verdana", "Verdana"),
    ];

    public static IReadOnlyList<RibbonChoice> FontSetChoices() => [.. FontSets.Select(static s => new RibbonChoice(s, s.Heading == s.Body ? s.Heading : s.Heading + " / " + s.Body, new FontSetLook(s)))];

    /// <summary>"1001.bg1" … "1003.tx1": the twelve backgrounds of a theme; the value is what p:bgRef holds, index and color.</summary>
    public static IReadOnlyList<RibbonChoice> Backgrounds(Theme theme, RibbonLabels labels)
    {
        var list = new List<RibbonChoice>(12);
        for (var i = 1001; i <= 1003; i++)
            foreach (var slot in new[] { "bg1", "bg2", "tx2", "tx1" })
            {
                var name = labels["background"] + " " + (list.Count + 1).ToString(labels.Culture);
                var look = ShapeLook.Resolve(null, Read($"<p:style><a:fillRef idx=\"{i}\"><a:schemeClr val=\"{slot switch { "bg1" => "lt1", "bg2" => "lt2", "tx2" => "dk2", _ => "dk1" }}\"/></a:fillRef></p:style>"), theme);
                list.Add(new RibbonChoice(string.Create(CultureInfo.InvariantCulture, $"{i}.{slot}"), name, new FillLook(look.Fill)));
            }
        return list;
    }

    // ── tables ──

    private static readonly (string Kind, string Heading, string[] Ids)[] Tables =
    [
        ("none", "themed", ["{2D5ABB26-0587-4C30-8999-92F81FD0307C}"]),
        ("themed1", "themed", ["{3C2FFA5D-87B4-456A-9821-1D502468CF0F}", "{284E427A-3D55-4303-BF80-6455036E1DE7}", "{69C7853C-536D-4A76-A0AE-DD22124D55A5}", "{775DCB02-9BB8-47FD-8907-85C794F793BA}", "{35758FB7-9AC5-4552-8A53-C91805E547FA}", "{08FB837D-C827-4EFA-A057-4D05807E0F7C}"]),
        ("grid", "themed", ["{5940675A-B579-460E-94D1-54222C63F5DA}"]),
        ("themed2", "themed", ["{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}", "{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}", "{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}", "{E269D01E-BC32-4049-B463-5C60D7B0CCD2}", "{327F97BB-C833-4FB7-BDE5-3F7075034690}", "{638B1855-1B75-4FBE-930C-398BA8C253C6}"]),
        ("light1", "light", ["{9D7B030F-B1BA-407E-814F-0B05F660EEB4}", "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}", "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}", "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}", "{D27102A9-8310-4765-A935-A1911B00CA55}", "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}", "{68D230F3-CF80-4859-8CE7-A43EE81993B5}"]),
        ("light2", "light", ["{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}", "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}", "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}", "{F2DE63D5-997A-4646-A377-4702673A728D}", "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}", "{5A111915-BE36-4E01-A7E5-04B1672EAD32}", "{912C8C85-51F0-491E-9774-3900AFEF0FD7}"]),
        ("light3", "light", ["{616DA210-FB5B-4158-B5E0-FEB733F419BA}", "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}", "{5DA37D80-6434-44D0-A028-1B22A696006F}", "{8799B23B-EC83-4686-B30A-512413B5E67A}", "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}", "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}", "{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}"]),
        ("medium1", "medium", ["{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}", "{B301B821-A1FF-4177-AEE7-76D212191A09}", "{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}", "{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}", "{1E171933-4619-4E11-9A3F-F7608DF75F80}", "{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}", "{10A1B5D5-9B99-4C35-A422-299274C87663}"]),
        ("medium2", "medium", ["{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}", "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}", "{00A15C55-8517-42AA-B614-E9B94910E393}", "{7DF18680-E054-41AD-8BC1-D1AEF772440D}", "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}"]),
        ("medium3", "medium", ["{8EC20E35-A176-4012-BC5E-935CFFF8708E}", "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}", "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}", "{EB344D84-9AFB-497E-A393-DC336BA19D2E}", "{EB9631B5-78F2-41C9-869B-9F39066F8104}", "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}", "{2A488322-F2BA-4B5B-9748-0D474271808F}"]),
        ("medium4", "medium", ["{D7AC3CCA-C797-4891-BE02-D94E43425B78}", "{69CF1AB2-1976-4502-BF36-3FF5EA218861}", "{8A107856-5554-42FB-B03E-39F5DBC370BA}", "{0505E3EF-67EA-436B-97B2-0124C06EBD24}", "{C4B1156A-380E-4F78-BDF5-A606A8083BF9}", "{22838BEF-8BB2-4498-84A7-C5851F593DF1}", "{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}"]),
        ("dark1", "dark", ["{E8034E78-7F5D-4C2E-B375-FC64B27BC917}", "{125E5076-3810-47DD-B79F-674D7AD40C01}", "{37CE84F3-28C3-443E-9E96-99CF82512B78}", "{D03447BB-5D67-496B-8E87-E561075AD55C}", "{E929F9F4-4A8F-4326-A1B4-22849713DDAB}", "{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}", "{AF606853-7671-496A-8E4F-DF71F8EC918B}"]),
        ("dark2", "dark", ["{5202B0CA-FC54-4496-8BCA-5EF66A818D29}", "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}", "{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}", "{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}"]),
    ];

    /// <summary>PowerPoint's built-in table styles for "slides.table.style"; the values are the ids the file holds in a:tableStyleId.</summary>
    public static IReadOnlyList<RibbonChoice> TableStyles(Theme theme, RibbonLabels labels)
    {
        var list = new List<RibbonChoice>(74);
        foreach (var (kind, heading, ids) in Tables)
            for (var i = 0; i < ids.Length; i++)
            {
                // six = the accents; seven = first the text color
                var accent = kind == "dark2" ? i * 2 : ids.Length == 6 ? i + 1 : i;
                var name = kind is "none" or "grid" ? labels["slidetable." + kind] : labels["slidetable." + kind] + " — " + labels["color." + (accent == 0 ? "dk1" : "accent" + (kind == "dark2" ? accent - 1 : accent))];
                list.Add(new RibbonChoice(ids[i], name, Look(kind, accent)) { Heading = labels["slidetable.heading." + heading] });
            }
        return list;

        TableLook Look(string kind, int accent)
        {
            Rgba black = theme.Color("dk1") ?? Rgba.Black, white = theme.Color("lt1") ?? Rgba.White;
            Rgba Accent(int n) => n == 0 ? black : theme.Color("accent" + n) ?? Rgba.Black;
            var own = Accent(accent);
            Rgba Tint(double keep) => ColorMath.Tint(own, keep);
            return kind switch
            {
                "none" => new TableLook(null, null, white, null, black),
                "grid" => new TableLook(null, null, white, black, black) { Grid = true },
                "themed1" => new TableLook(own, Mix(own, white, 0.4), white, own, black) { HeaderInk = white, Grid = true },
                "themed2" => new TableLook(Mix(own, white, 0.8), Mix(own, white, 0.8), own, white, white),
                "light1" => new TableLook(null, Mix(own, white, 0.2), white, own, black),
                "light2" => new TableLook(own, null, white, own, black) { HeaderInk = white },
                "light3" => new TableLook(null, Mix(own, white, 0.2), white, own, black) { HeaderInk = own, Grid = true },
                "medium1" => new TableLook(own, Tint(0.2), white, own, black) { HeaderInk = white },
                "medium2" => new TableLook(own, Tint(0.4), Tint(0.2), white, black) { HeaderInk = white, Grid = true },
                "medium3" => new TableLook(own, ColorMath.Tint(black, 0.2), white, black, black) { HeaderInk = white },
                "medium4" => new TableLook(Tint(0.2), Tint(0.4), Tint(0.2), own, black) { HeaderInk = own, Grid = true },
                "dark1" => new TableLook(black, ColorMath.Shade(own, 0.6), accent == 0 ? ColorMath.Tint(black, 0.6) : own, null, white),
                _ => new TableLook(accent == 0 ? black : Accent(accent), Mix(Accent(Math.Max(0, accent - 1)), white, 0.4), Mix(Accent(Math.Max(0, accent - 1)), white, 0.2), null, black) { HeaderInk = white },
            };
        }

        static Rgba Mix(Rgba c, Rgba ground, double share) => Rgba.From(255, (byte)(ground.R + (c.R - ground.R) * share), (byte)(ground.G + (c.G - ground.G) * share), (byte)(ground.B + (c.B - ground.B) * share));
    }

    /// <summary>The color behind a name of the highlighter ("yellow"): the value of "slides.highlight".</summary>
    public static Rgba HighlightColor(string name)
    {
        var c = Glances.HighlightColor(name);
        return Rgba.From(255, c.R, c.G, c.B);
    }

    private static string Slot(string slot) => $"<a:schemeClr val=\"{slot}\"/>";

    private static XElem Read(string xml) => XmlParser.Parse($"<x xmlns:a=\"{Namespaces.A}\" xmlns:p=\"{Namespaces.P}\">{xml}</x>").Children[0];
}

/// <summary>
/// The galleries of <see cref="SlidesRibbon"/> that are the same in every presentation or follow only from its theme. The view makes one and calls
/// <see cref="Connect"/>; what is left for it: layouts, themes, variants, dates, languages, screens. Lists are made when they are first shown and kept.
/// </summary>
public sealed class SlidesGalleries(RibbonLabels labels)
{
    private readonly Dictionary<string, IReadOnlyList<RibbonChoice>> _made = new(StringComparer.Ordinal);
    private Theme _theme = Theme.Default;

    /// <summary>Colors and fills of the slide's master; another one repaints the galleries.</summary>
    public Theme Theme
    {
        get => _theme;
        set
        {
            if (ReferenceEquals(_theme, value)) return;
            _theme = value;
            _made.Clear();
        }
    }

    /// <summary>Supplies the choices; the options of an effect follow the state of "slides.transition" and "slides.anim".</summary>
    public void Connect(RibbonCommands commands)
    {
        foreach (var id in new[] { "slides.shape.style", "slides.object.fill.gradient", "slides.object.fill.pattern", "slides.wordart.style", "slides.wordart.insert", "slides.picture.style", "slides.table.style", "slides.colors.set", "slides.themefonts.set", "slides.background.set", "slides.transition", "slides.anim", "slides.anim.add", "slides.anim.sequence", "slides.object.glow", "slides.wordart.glow", "slides.picture.recolor" })
            commands.Choices(id, () => Of(id)!);
        commands.Choices("slides.transition.effect", () => Of("slides.transition.effect", State("slides.transition"))!);
        commands.Choices("slides.anim.effect", () => Of("slides.anim.effect", State("slides.anim"))!);

        string? State(string id) => ((IRibbonCommands)commands).State(id).Value as string;
    }

    /// <summary>The choices of a command, null when they are not the same everywhere.</summary>
    /// <param name="effect">For the options: which transition or animation.</param>
    public IReadOnlyList<RibbonChoice>? Of(string command, string? effect = null)
    {
        var key = effect is null ? command : command + "|" + effect;
        if (_made.TryGetValue(key, out var list)) return list;
        list = command switch
        {
            "slides.shape.style" => SlidesLooks.ShapeStyles(_theme, labels),
            "slides.object.fill.gradient" => SlidesLooks.Gradients(_theme, labels),
            "slides.object.fill.pattern" => SlidesLooks.Patterns(_theme, labels),
            "slides.wordart.style" or "slides.wordart.insert" => SlidesLooks.WordArt(_theme, labels),
            "slides.picture.style" => SlidesLooks.PictureStyles(labels),
            "slides.table.style" => SlidesLooks.TableStyles(_theme, labels),
            "slides.colors.set" => SlidesLooks.ColorSetChoices(labels),
            "slides.themefonts.set" => SlidesLooks.FontSetChoices(),
            "slides.background.set" => SlidesLooks.Backgrounds(_theme, labels),
            "slides.transition" => SlidesEffects.Transitions(labels),
            "slides.anim" => SlidesEffects.Animations(labels),
            "slides.anim.add" => SlidesEffects.Animations(labels, none: false),
            "slides.anim.sequence" => SlidesEffects.Sequences(labels),
            "slides.object.glow" or "slides.wordart.glow" => SlidesLooks.Glows(_theme, labels),
            "slides.picture.recolor" => SlidesLooks.Recolors(_theme, labels),
            "slides.transition.effect" => SlidesEffects.TransitionOptions(effect, labels),
            "slides.anim.effect" => SlidesEffects.AnimationOptions(effect, _theme, labels),
            _ => null,
        };
        if (list is not null) _made[key] = list;
        return list;
    }
}
