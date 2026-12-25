using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>
/// DrawingML pieces as text. Colors are written short: "accent1", "#C00000", "prst:red", each may be followed by changes:
/// "accent2 lumMod=75000 alpha=40000".
/// </summary>
public static class Dml
{
    public const string NoFill = "<a:noFill/>";

    public static string Clr(string spec)
    {
        var words = spec.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var mods = string.Concat(words.Skip(1).Select(m => m.Split('=') is [var n, var v] ? $"<a:{n} val=\"{v}\"/>" : $"<a:{m}/>"));
        var (tag, attrs) = words[0] switch
        {
            ['#', .. var hex] => ("srgbClr", $"val=\"{hex}\""),
            var s when s.StartsWith("prst:", StringComparison.Ordinal) => ("prstClr", $"val=\"{s[5..]}\""),
            var s when s.StartsWith("sys:", StringComparison.Ordinal) => ("sysClr", $"val=\"{s[4..]}\" lastClr=\"{(s.EndsWith("Text", StringComparison.Ordinal) ? "000000" : "FFFFFF")}\""),
            var s when s.StartsWith("hsl:", StringComparison.Ordinal) && s[4..].Split(',') is [var h, var sat, var lum] => ("hslClr", $"hue=\"{h}\" sat=\"{sat}\" lum=\"{lum}\""),
            var s when s.StartsWith("sc:", StringComparison.Ordinal) && s[3..].Split(',') is [var r, var g, var b] => ("scrgbClr", $"r=\"{r}\" g=\"{g}\" b=\"{b}\""),
            var s => ("schemeClr", $"val=\"{s}\""),
        };
        return mods.Length == 0 ? $"<a:{tag} {attrs}/>" : $"<a:{tag} {attrs}>{mods}</a:{tag}>";
    }

    public static string Solid(string color) => $"<a:solidFill>{Clr(color)}</a:solidFill>";

    /// <summary>A gradient; stops as "0 accent1", "100000 accent2 alpha=0".</summary>
    public static string Grad(double angle, params string[] stops) => Stops(stops) + $"<a:lin ang=\"{(long)(angle * 60000)}\" scaled=\"0\"/></a:gradFill>";

    /// <summary>A gradient from a point outwards: <paramref name="path"/> is circle, rect or shape.</summary>
    public static string GradPath(string path, int l, int t, int r, int b, params string[] stops) => Stops(stops) + $"<a:path path=\"{path}\"><a:fillToRect l=\"{l}\" t=\"{t}\" r=\"{r}\" b=\"{b}\"/></a:path></a:gradFill>";

    private static string Stops(string[] stops) => "<a:gradFill flip=\"none\" rotWithShape=\"1\"><a:gsLst>" + string.Concat(stops.Select(s =>
    {
        var cut = s.IndexOf(' ');
        return $"<a:gs pos=\"{s[..cut]}\">{Clr(s[(cut + 1)..])}</a:gs>";
    })) + "</a:gsLst>";

    public static string Pattern(string preset, string front, string back) => $"<a:pattFill prst=\"{preset}\"><a:fgClr>{Clr(front)}</a:fgClr><a:bgClr>{Clr(back)}</a:bgClr></a:pattFill>";

    /// <summary>A picture inside a shape; <paramref name="tile"/> = attributes of a:tile, null = stretched.</summary>
    public static string Picture(string rid, string? tile = null, string effects = "", string srcRect = "") =>
        $"<a:blipFill dpi=\"0\" rotWithShape=\"1\"><a:blip r:embed=\"{rid}\"{(effects.Length == 0 ? "/>" : $">{effects}</a:blip>")}{(srcRect.Length == 0 ? "<a:srcRect/>" : $"<a:srcRect {srcRect}/>")}{(tile is null ? "<a:stretch><a:fillRect/></a:stretch>" : $"<a:tile {tile}/>")}</a:blipFill>";

    /// <summary>An outline: width in points, a color or a ready fill element.</summary>
    public static string Ln(double width, string color, string? dash = null, string? head = null, string? tail = null, string? cap = null, string? compound = null, string? join = null, string? align = null)
    {
        var fill = color.StartsWith('<') ? color : Solid(color);
        static string End(string tag, string? e) => e is null ? "" : e.Split(' ') is [var t, var w, var l] ? $"<a:{tag} type=\"{t}\" w=\"{w}\" len=\"{l}\"/>" : $"<a:{tag} type=\"{e}\"/>";
        var dashes = dash is null ? "" : dash.StartsWith("cust:", StringComparison.Ordinal)
            ? "<a:custDash>" + string.Concat(dash[5..].Split(';').Select(d => d.Split(',') is [var on, var off] ? $"<a:ds d=\"{on}\" sp=\"{off}\"/>" : "")) + "</a:custDash>"
            : $"<a:prstDash val=\"{dash}\"/>";
        var corner = join switch { null => "", "miter" => "<a:miter lim=\"800000\"/>", _ => $"<a:{join}/>" };
        return $"<a:ln w=\"{Xt.Emu(width)}\"{(cap is null ? "" : $" cap=\"{cap}\"")}{(compound is null ? "" : $" cmpd=\"{compound}\"")}{(align is null ? "" : $" algn=\"{align}\"")}>{fill}{dashes}{corner}{End("headEnd", head)}{End("tailEnd", tail)}</a:ln>";
    }

    public const string NoLine = "<a:ln><a:noFill/></a:ln>";

    /// <summary>Effects in the order the format wants, whatever the order they are given in.</summary>
    public static string Effects(params string[] parts)
    {
        string[] order = ["<a:blur", "<a:fillOverlay", "<a:glow", "<a:innerShdw", "<a:outerShdw", "<a:prstShdw", "<a:reflection", "<a:softEdge"];
        return "<a:effectLst>" + string.Concat(parts.OrderBy(p => Array.FindIndex(order, o => p.StartsWith(o, StringComparison.Ordinal)))) + "</a:effectLst>";
    }

    public static string Shadow(double blur = 4, double distance = 3, double angle = 45, string color = "prst:black alpha=40000", string align = "tl", string more = "") =>
        $"<a:outerShdw blurRad=\"{Xt.Emu(blur)}\" dist=\"{Xt.Emu(distance)}\" dir=\"{(long)(angle * 60000)}\"{more} algn=\"{align}\" rotWithShape=\"0\">{Clr(color)}</a:outerShdw>";

    public static string InnerShadow(double blur = 5, double distance = 4, double angle = 225, string color = "prst:black alpha=50000") =>
        $"<a:innerShdw blurRad=\"{Xt.Emu(blur)}\" dist=\"{Xt.Emu(distance)}\" dir=\"{(long)(angle * 60000)}\">{Clr(color)}</a:innerShdw>";

    public static string Glow(double radius, string color) => $"<a:glow rad=\"{Xt.Emu(radius)}\">{Clr(color)}</a:glow>";

    public static string SoftEdge(double radius) => $"<a:softEdge rad=\"{Xt.Emu(radius)}\"/>";

    public static string Reflection(double blur = 0.5, int start = 50000, int end = 300, int endPos = 55000) =>
        $"<a:reflection blurRad=\"{Xt.Emu(blur)}\" stA=\"{start}\" endA=\"{end}\" endPos=\"{endPos}\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>";

    /// <summary>A preset shape with adjust values "adj=25000" or "adj1=…;adj2=…".</summary>
    public static string Prst(string preset, string adjusts = "", string tag = "a:prstGeom")
    {
        var list = string.Concat(adjusts.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(a => a.Split('=') is [var n, var v] ? $"<a:gd name=\"{n.Trim()}\" fmla=\"val {v}\"/>" : ""));
        return $"<{tag} prst=\"{preset}\">{(list.Length == 0 ? "<a:avLst/>" : $"<a:avLst>{list}</a:avLst>")}</{tag}>";
    }

    /// <summary>The style block PowerPoint gives a freshly drawn shape (or a line).</summary>
    public static string Style(string accent = "accent1", bool line = false) => line ? StyleRef(accent, 1, 0, 0, "tx1") : StyleRef(accent, 2, 1, 0, "lt1", " shade=50000");

    /// <summary>A style naming a line, a fill and an effect of the theme.</summary>
    public static string StyleRef(string accent, int line, int fill, int effect, string font = "lt1", string lineChange = "") =>
        $"<p:style><a:lnRef idx=\"{line}\">{Clr(accent + lineChange)}</a:lnRef><a:fillRef idx=\"{fill}\">{Clr(accent)}</a:fillRef><a:effectRef idx=\"{effect}\">{Clr(accent)}</a:effectRef><a:fontRef idx=\"minor\">{Clr(font)}</a:fontRef></p:style>";
}

/// <summary>Text of shapes. Inside a line: **bold**, *italic*, __underlined__, {accent2|colored}, [text](rId3) for a link.</summary>
public static class Txt
{
    [ThreadStatic] private static string? _lang;

    /// <summary>The language written on every run; set for each presentation.</summary>
    public static string Lang { get => _lang ?? "en-GB"; set => _lang = value; }

    /// <summary>One run. <paramref name="attrs"/> are attributes of a:rPr, <paramref name="before"/> an outline, <paramref name="inner"/> the children after the fill.</summary>
    public static string Run(string text, double size = 0, bool b = false, bool i = false, string? color = null, string attrs = "", string inner = "", string before = "", string? lang = null)
    {
        var sb = new StringBuilder($"<a:r><a:rPr lang=\"{lang ?? Lang}\"");
        if (size > 0) sb.Append($" sz=\"{(int)Math.Round(size * 100)}\"");
        if (b) sb.Append(" b=\"1\"");
        if (i) sb.Append(" i=\"1\"");
        if (attrs.Length > 0) sb.Append(' ').Append(attrs);
        sb.Append(" dirty=\"0\"");
        var body = before + (color is null ? "" : color.StartsWith('<') ? color : Dml.Solid(color)) + inner;
        return sb.Append(body.Length == 0 ? "/>" : $">{body}</a:rPr>").Append($"<a:t>{Xt.Esc(text)}</a:t></a:r>").ToString();
    }

    public static string Font(string latin) => $"<a:latin typeface=\"{latin}\"/><a:cs typeface=\"{latin}\"/>";

    /// <summary>Turns a marked-up line into runs that share size and color.</summary>
    public static string Inline(string text, double size = 0, string? color = null, bool b = false, string attrs = "", string inner = "")
    {
        var sb = new StringBuilder();
        var plain = new StringBuilder();
        bool bold = b, italic = false, under = false;
        void Flush()
        {
            if (plain.Length > 0) sb.Append(Run(plain.ToString(), size, bold, italic, color, under ? (attrs + " u=\"sng\"").Trim() : attrs, inner));
            plain.Clear();
        }
        for (var at = 0; at < text.Length; at++)
        {
            var rest = text[at..];
            var bar = rest.IndexOf('|');
            var end = rest.IndexOf('}');
            var mid = rest.IndexOf("](rId", StringComparison.Ordinal);
            if (rest.StartsWith("**", StringComparison.Ordinal)) { Flush(); bold = !bold; at++; }
            else if (rest.StartsWith("__", StringComparison.Ordinal)) { Flush(); under = !under; at++; }
            else if (rest[0] == '*' && (italic || (rest.Length > 1 && rest[1] != ' '))) { Flush(); italic = !italic; }
            else if (rest[0] == '\v') { Flush(); sb.Append($"<a:br><a:rPr lang=\"{Lang}\"{(size > 0 ? $" sz=\"{(int)(size * 100)}\"" : "")} dirty=\"0\"/></a:br>"); }
            else if (rest[0] == '{' && bar > 0 && end > bar)
            {
                Flush();
                sb.Append(Run(rest[(bar + 1)..end], size, bold, italic, rest[1..bar], attrs, inner));
                at += end;
            }
            else if (rest[0] == '[' && mid > 0)
            {
                Flush();
                var close = rest.IndexOf(')', mid);
                sb.Append(Run(rest[1..mid], size, bold, italic, null, attrs, inner + $"<a:hlinkClick r:id=\"{rest[(mid + 2)..close]}\"/>"));
                at += close;
            }
            else plain.Append(rest[0]);
        }
        Flush();
        return sb.ToString();
    }

    /// <summary>One paragraph: <paramref name="attrs"/> of a:pPr ("algn=\"ctr\""), <paramref name="ppr"/> its children, runs either marked-up or ready.</summary>
    public static string P(string text, int level = 0, string attrs = "", string ppr = "", double size = 0, string? color = null, bool b = false, string run = "", string inner = "")
    {
        var runs = text.StartsWith('<') ? text : Inline(text, size, color, b, run, inner);
        var all = (level > 0 ? $" lvl=\"{level}\"" : "") + (attrs.Length > 0 ? " " + attrs : "");
        var head = all.Length == 0 && ppr.Length == 0 ? "" : ppr.Length == 0 ? $"<a:pPr{all}/>" : $"<a:pPr{all}>{ppr}</a:pPr>";
        var tail = runs.Length == 0 ? $"<a:endParaRPr lang=\"{Lang}\"{(size > 0 ? $" sz=\"{(int)Math.Round(size * 100)}\"" : "")} dirty=\"0\"/>" : "";
        return $"<a:p>{head}{runs}{tail}</a:p>";
    }

    /// <summary>Lines to paragraphs: leading dashes go down a level each ("- text" is the second, "-- text" the third), an empty line an empty paragraph.</summary>
    public static string Lines(string text, double size = 0, string? color = null, string attrs = "", string ppr = "", bool b = false) => string.Concat(text.ReplaceLineEndings("\n").Trim('\n').Split('\n').Select(line =>
    {
        var level = 0;
        while (level < line.Length && line[level] == '-') level++;
        return level > 0 && level < line.Length && line[level] == ' ' ? P(line[(level + 1)..], level, attrs, ppr, size, color, b) : P(line, 0, attrs, ppr, size, color, b);
    }));

    public static string LnSpcPct(double percent) => $"<a:lnSpc><a:spcPct val=\"{(int)(percent * 1000)}\"/></a:lnSpc>";

    public static string LnSpcPts(double points) => $"<a:lnSpc><a:spcPts val=\"{(int)(points * 100)}\"/></a:lnSpc>";

    public static string Before(double points) => $"<a:spcBef><a:spcPts val=\"{(int)(points * 100)}\"/></a:spcBef>";

    public static string After(double points) => $"<a:spcAft><a:spcPts val=\"{(int)(points * 100)}\"/></a:spcAft>";
}
