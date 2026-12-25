namespace BetterNotepad.Slides.Editing;

/// <summary>Ready looks of shapes as PowerPoint's gallery has them: which line, fill and effect of the theme in which color (p:style), and for the later rows a fill and line of their own.</summary>
internal static class ShapeStyles
{
    /// <summary>What a new shape has.</summary>
    public static readonly string New = Of(new ShapeStyleSpec("accent1", 1), false);

    /// <summary>What a new line has when the theme says nothing.</summary>
    public static readonly string NewLine = Of(new ShapeStyleSpec("accent1", 0), true);

    public static string Of(ShapeStyleSpec style, bool line)
    {
        string c = Color(style.Color), light = Color("lt1"), dark = $"<a:schemeClr val=\"{style.Color}\"><a:shade val=\"15000\"/></a:schemeClr>";
        const string none = "<a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>";
        if (line) return Make(Math.Clamp(style.Row, 0, 2) + 1, c, 0, c, Math.Clamp(style.Row, 0, 2), c, "tx1");
        return style.Row switch
        {
            0 => Make(2, c, 1, light, 0, c, "dk1"),
            1 => Make(2, dark, 1, c, 0, c, "lt1"),
            2 => Make(3, light, 1, c, 1, c, "lt1"),
            3 => Make(1, c, 2, c, 1, c, "dk1"),
            4 => Make(1, c, 3, c, 2, c, "lt1"),
            5 => Make(0, c, 3, c, 3, c, "lt1"),
            6 or 7 => Make(0, none, 0, none, 0, none, style.Color),
            _ => Make(0, none, 0, none, 0, none, "lt1"),
        };
    }

    /// <summary>What the shape says itself besides its style: fill and line of the rows that do not follow the theme's effects.</summary>
    public static IEnumerable<string> OwnLook(ShapeStyleSpec style)
    {
        if (style.Row < 6) return [];
        string c = style.Color;
        const string noLine = "<a:ln><a:noFill/></a:ln>";
        return style.Row switch
        {
            6 => ["<a:noFill/>", noLine],
            7 => ["<a:noFill/>", $"<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill>{Color(c)}</a:solidFill><a:prstDash val=\"solid\"/><a:round/><a:headEnd type=\"none\" w=\"med\" len=\"med\"/><a:tailEnd type=\"none\" w=\"med\" len=\"med\"/></a:ln>"],
            8 => [$"<a:solidFill><a:schemeClr val=\"{c}\"><a:alpha val=\"50000\"/></a:schemeClr></a:solidFill>", noLine],
            9 => [$"<a:solidFill>{Color(c)}</a:solidFill>", noLine],
            _ =>
            [
                $"<a:gradFill flip=\"none\" rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"{c}\"><a:lumMod val=\"67000\"/></a:schemeClr></a:gs><a:gs pos=\"48000\"><a:schemeClr val=\"{c}\"><a:lumMod val=\"97000\"/><a:lumOff val=\"3000\"/></a:schemeClr></a:gs>"
                    + $"<a:gs pos=\"100000\"><a:schemeClr val=\"{c}\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"1\"/><a:tileRect/></a:gradFill>", noLine,
            ],
        };
    }

    private static string Color(string name) => $"<a:schemeClr val=\"{name}\"/>";

    private static string Make(int line, string lineColor, int fill, string fillColor, int effect, string effectColor, string text) =>
        $"<p:style><a:lnRef idx=\"{line}\">{lineColor}</a:lnRef><a:fillRef idx=\"{fill}\">{fillColor}</a:fillRef><a:effectRef idx=\"{effect}\">{effectColor}</a:effectRef><a:fontRef idx=\"minor\">{Color(text)}</a:fontRef></p:style>";
}
