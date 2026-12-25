using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

/// <summary>
/// Formatting put together from OpenDocument attributes as children of w:rPr or w:pPr, by name: what is set later wins, and everything is
/// written in the order Word demands.
/// </summary>
internal sealed class WordProps(string[] order)
{
    public static readonly string[] RunOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "vanish", "color", "spacing", "w", "kern", "position", "sz", "szCs",
        "highlight", "u", "bdr", "shd", "vertAlign", "rtl", "em", "lang", "eastAsianLayout",
    ];

    public static readonly string[] ParaOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "overflowPunct", "autoSpaceDE", "bidi", "snapToGrid",
        "spacing", "ind", "contextualSpacing", "jc", "textDirection", "textAlignment", "outlineLvl", "rPr", "sectPr", "pPrChange",
    ];

    private readonly Dictionary<string, SortedDictionary<string, string>?> _attributes = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _raw = new(StringComparer.Ordinal);

    public static WordProps Run() => new(RunOrder);
    public static WordProps Para() => new(ParaOrder);

    public bool IsEmpty => _attributes.Count == 0 && _raw.Count == 0;

    public bool Has(string name) => _attributes.ContainsKey(name) || _raw.ContainsKey(name);

    /// <summary>One attribute of a child, "spacing" "before" "120"; others of the same child stay.</summary>
    public void Set(string name, string attribute, string value)
    {
        if (!_attributes.TryGetValue(name, out var all) || all is null) _attributes[name] = all = new SortedDictionary<string, string>(StringComparer.Ordinal);
        all[attribute] = value;
    }

    public void Set(string name, string attribute, long value) => Set(name, attribute, value.ToString(CultureInfo.InvariantCulture));

    public void Val(string name, string value) => Set(name, "val", value);

    public void Val(string name, long value) => Set(name, "val", value);

    public void OnOff(string name, bool on)
    {
        _attributes[name] = null;
        if (!on) Val(name, "0");
    }

    /// <summary>A child given as a whole.</summary>
    public void Raw(string name, string xml) => _raw[name] = xml;

    public void Remove(string name)
    {
        _attributes.Remove(name);
        _raw.Remove(name);
    }

    public string? Get(string name, string attribute) => _attributes.GetValueOrDefault(name)?.GetValueOrDefault(attribute);

    /// <summary>Everything <paramref name="over"/> sets, on top of this.</summary>
    public void Merge(WordProps over)
    {
        foreach (var (name, attributes) in over._attributes)
        {
            if (attributes is null) _attributes[name] = null;
            else if (_attributes.GetValueOrDefault(name) is null) _attributes[name] = new SortedDictionary<string, string>(attributes, StringComparer.Ordinal);
            else foreach (var (a, v) in attributes) Set(name, a, v);
        }
        foreach (var (name, xml) in over._raw) _raw[name] = xml;
    }

    /// <summary>Only what is set here already gets the values of <paramref name="other"/>.</summary>
    public void MergeExisting(WordProps other)
    {
        foreach (var (name, attributes) in other._attributes)
        {
            if (!Has(name)) continue;
            Remove(name);
            _attributes[name] = attributes is null ? null : new SortedDictionary<string, string>(attributes, StringComparer.Ordinal);
        }
    }

    public WordProps Copy()
    {
        var c = new WordProps(order);
        c.Merge(this);
        return c;
    }

    /// <summary>The children, without the element around them.</summary>
    public override string ToString()
    {
        if (IsEmpty) return "";
        var sb = new StringBuilder();
        foreach (var name in order)
        {
            if (_raw.TryGetValue(name, out var xml)) sb.Append(xml);
            else if (_attributes.TryGetValue(name, out var attributes))
            {
                sb.Append("<w:").Append(name);
                foreach (var (a, v) in attributes ?? []) sb.Append(" w:").Append(a).Append("=\"").Append(XmlText.Attr(v)).Append('"');
                sb.Append("/>");
            }
        }
        return sb.ToString();
    }

    public string Element(string name) => ToString() is { Length: > 0 } inside ? $"<w:{name}>{inside}</w:{name}>" : "";
}

/// <summary>Turns style:text-properties and style:paragraph-properties into the formatting of Word.</summary>
internal sealed class OdtProps(OdfStyles styles)
{
    /// <summary>The sixteen highlighter colors of Word: only these can be highlights, others are shading.</summary>
    private static readonly Dictionary<string, string> Highlights = new(StringComparer.Ordinal)
    {
        ["FFFF00"] = "yellow", ["00FF00"] = "green", ["00FFFF"] = "cyan", ["FF00FF"] = "magenta", ["0000FF"] = "blue", ["FF0000"] = "red", ["000080"] = "darkBlue", ["008080"] = "darkCyan", ["008000"] = "darkGreen",
        ["800080"] = "darkMagenta", ["800000"] = "darkRed", ["808000"] = "darkYellow", ["808080"] = "darkGray", ["C0C0C0"] = "lightGray", ["000000"] = "black",
    };

    /// <summary>What the style itself says about letters, nothing inherited; <paramref name="size"/> is the size it starts from, for percentages.</summary>
    public WordProps Text(XElem? e, double size = 12)
    {
        var p = WordProps.Run();
        if (e is null) return p;
        if (Font(e, "style:font-name", "fo:font-family") is { } font)
        {
            p.Set("rFonts", "ascii", font);
            p.Set("rFonts", "hAnsi", font);
        }
        if (Font(e, "style:font-name-asian", "style:font-family-asian") is { } asian) p.Set("rFonts", "eastAsia", asian);
        if (Font(e, "style:font-name-complex", "style:font-family-complex") is { } complex) p.Set("rFonts", "cs", complex);
        if (e["fo:font-weight"] is { } weight) p.OnOff("b", Bold(weight));
        if (e["style:font-weight-complex"] is { } weightComplex) p.OnOff("bCs", Bold(weightComplex));
        if (e["fo:font-style"] is { } italic) p.OnOff("i", italic != "normal");
        if (e["style:font-style-complex"] is { } italicComplex) p.OnOff("iCs", italicComplex != "normal");
        if (e["fo:text-transform"] is { } transform) p.OnOff("caps", transform == "uppercase");
        if (e["fo:font-variant"] is { } variant) p.OnOff("smallCaps", variant == "small-caps");
        if ((e["style:text-line-through-type"] ?? (e["style:text-line-through-style"] is { } s ? s == "none" ? "none" : "single" : null)) is { } strike)
        {
            if (e["style:text-line-through-style"] == "none") strike = "none";
            if (strike == "double") p.OnOff("dstrike", true);
            else p.OnOff("strike", strike != "none");
        }
        if (e.Bool("style:text-outline") is { } outline) p.OnOff("outline", outline);
        if (e["fo:text-shadow"] is { } shadow) p.OnOff("shadow", shadow != "none");
        if (e["style:font-relief"] is { } relief)
        {
            p.OnOff("emboss", relief == "embossed");
            p.OnOff("imprint", relief == "engraved");
        }
        if (e["text:display"] is { } display) p.OnOff("vanish", display == "none");
        if (Hex(e["fo:color"]) is { } color) p.Val("color", color);
        if (e.Bool("style:use-window-font-color") == true) p.Val("color", "auto");
        if (e["fo:letter-spacing"] is { } spacing) p.Val("spacing", spacing == "normal" ? 0 : Percent(spacing) is { } part ? (long)Math.Round(part * size * 20) : Twips(spacing) ?? 0);
        if (Percent(e["style:text-scale"]) is { } scale) p.Val("w", (long)Math.Clamp(Math.Round(scale * 100), 1, 600));
        if (e.Bool("style:letter-kerning") is { } kern) p.Val("kern", kern ? 1 : 0);
        var own = Points(e["fo:font-size"]) ?? (Percent(e["fo:font-size"]) is { } relative ? relative * size : null);
        if (own is { } points) p.Val("sz", HalfPoints(points));
        if ((Points(e["style:font-size-complex"]) ?? (Percent(e["style:font-size-complex"]) is { } rc ? rc * size : null)) is { } pointsComplex) p.Val("szCs", HalfPoints(pointsComplex));
        if (e["style:text-position"] is { } position) Position(p, position, own ?? size);
        if (e["fo:background-color"] is { } ground)
        {
            if (Hex(ground) is not { } fill)
            {
                p.Val("highlight", "none");
                Shade(p, "auto");
            }
            else if (Highlights.TryGetValue(fill, out var name)) p.Val("highlight", name);
            else Shade(p, fill);
        }
        Underline(p, e);
        if (e["fo:border"] is { } border && Border("bdr", border, null, 0) is { } bdr) p.Raw("bdr", bdr);
        if (e["style:text-emphasize"] is { } em)
            p.Val("em", em == "none" ? "none" : (em.Split(' ')[0], em.EndsWith("below", StringComparison.Ordinal)) switch { ("disc" or "dot", true) => "underDot", ("accent", _) => "comma", ("circle", _) => "circle", _ => "dot" });
        if (e["fo:language"] is { } language)
        {
            if (language is "none" or "zxx") p.OnOff("noProof", true);
            else p.Set("lang", "val", Language(language, e["fo:country"]));
        }
        if (e["style:language-asian"] is { } la and not ("none" or "zxx")) p.Set("lang", "eastAsia", Language(la, e["style:country-asian"]));
        if (e["style:language-complex"] is { } lc and not ("none" or "zxx")) p.Set("lang", "bidi", Language(lc, e["style:country-complex"]));
        return p;

        static void Shade(WordProps p, string fill)
        {
            p.Val("shd", "clear");
            p.Set("shd", "color", "auto");
            p.Set("shd", "fill", fill);
        }
    }

    private static string Language(string language, string? country) => country is { Length: > 0 } and not "none" ? $"{language}-{country}" : language;

    private static long HalfPoints(double points) => (long)Math.Clamp(Math.Round(points * 2), 1, 3276);

    private static bool Bold(string weight) => weight == "bold" || Number(weight) >= 600;

    private string? Font(XElem e, string byName, string direct) => styles.FindFont(e[byName])?.Family ?? OdfStyles.Family(e[direct]) ?? e[byName];

    private static void Position(WordProps p, string s, double size)
    {
        var parts = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0) return;
        var scale = parts.Length > 1 ? Percent(parts[1]) ?? 1 : 0.58;
        var raise = parts[0] switch { "super" => 0.33, "sub" => -0.33, _ => Percent(parts[0]) ?? 0 };
        if (raise == 0 && scale >= 0.99) p.Val("vertAlign", "baseline");
        // letters that are raised and made smaller by about a third are what everybody calls superscript
        else if (parts[0] is "super" or "sub" || scale is > 0.5 and < 0.72 && Math.Abs(raise) is > 0.1 and < 0.5) p.Val("vertAlign", raise > 0 ? "superscript" : "subscript");
        else
        {
            p.Val("position", (long)Math.Round(raise * size * 2));
            if (scale < 0.99) p.Val("sz", HalfPoints(size * scale));
        }
    }

    private static void Underline(WordProps p, XElem e)
    {
        string? style = e["style:text-underline-style"], type = e["style:text-underline-type"], width = e["style:text-underline-width"];
        if (style is not null || type is not null)
        {
            var bold = width is "bold" or "thick";
            var value = style == "none" || style is null && type == "none" ? "none" : (style ?? "solid", type == "double") switch
            {
                ("solid", true) => "double", ("wave", true) => "wavyDouble", ("dotted", _) => bold ? "dottedHeavy" : "dotted", ("dash", _) => bold ? "dashedHeavy" : "dash", ("long-dash", _) => bold ? "dashLongHeavy" : "dashLong",
                ("dot-dash", _) => bold ? "dashDotHeavy" : "dotDash", ("dot-dot-dash", _) => bold ? "dashDotDotHeavy" : "dotDotDash", ("wave", _) => bold ? "wavyHeavy" : "wave",
                _ => e["style:text-underline-mode"] == "skip-white-space" ? "words" : bold ? "thick" : "single",
            };
            p.Val("u", value);
        }
        if (Hex(e["style:text-underline-color"]) is { } color && p.Has("u")) p.Set("u", "color", color);
    }

    // ───────────── paragraphs ─────────────

    /// <summary>
    /// What the style itself says about paragraphs, nothing inherited. <paramref name="tabsFrom"/>: the left indent (twips) that tab stops of the
    /// file count from, 0 when they count from the margin as in Word.
    /// </summary>
    public WordProps Para(XElem? e, bool rightToLeft, int tabsFrom, double size = 12, Func<string, int?>? inheritedMargin = null)
    {
        var p = WordProps.Para();
        if (e is null) return p;
        if (e["style:writing-mode"] is { } writing and not "page")
        {
            rightToLeft = writing.StartsWith("rl", StringComparison.Ordinal);
            p.OnOff("bidi", rightToLeft);
        }
        if (e["fo:keep-with-next"] is { } next) p.OnOff("keepNext", next == "always");
        if (e["fo:keep-together"] is { } together) p.OnOff("keepLines", together == "always");
        if (e["fo:break-before"] is { } before and not "column") p.OnOff("pageBreakBefore", before is "page" or "even-page" or "odd-page");
        if (e.Int("fo:widows") is { } widows) p.OnOff("widowControl", widows > 1 || e.Int("fo:orphans") > 1);
        else if (e.Int("fo:orphans") is { } orphans) p.OnOff("widowControl", orphans > 1);
        if (e.Bool("text:number-lines") is { } lines) p.OnOff("suppressLineNumbers", !lines);
        Borders(p, e);
        if (e["fo:background-color"] is { } ground)
        {
            p.Val("shd", "clear");
            p.Set("shd", "color", "auto");
            p.Set("shd", "fill", Hex(ground) ?? "auto");
        }
        if (e.Child("style:tab-stops") is { } tabs && TabsOf(tabs, tabsFrom) is { Length: > 0 } stops) p.Raw("tabs", $"<w:tabs>{stops}</w:tabs>");
        if (e.Bool("style:snap-to-layout-grid") is { } snap) p.OnOff("snapToGrid", snap);

        // the side a line starts at is the left one of Word, also in text that runs from right to left
        var all = Margin("fo:margin", "left");
        var left = Margin("fo:margin-left", "left") ?? all;
        var right = Margin("fo:margin-right", "right") ?? all;
        if (rightToLeft) (left, right) = (right, left);
        if (left is { } l) p.Set("ind", "left", l);
        if (right is { } r) p.Set("ind", "right", r);
        if (e.Bool("style:auto-text-indent") == true) First(p, (int)Math.Round(size * 20));
        else if (Margin("fo:text-indent", "first") is { } first) First(p, first);
        if ((Margin("fo:margin-top", "top") ?? all) is { } top) p.Set("spacing", "before", Math.Max(0, top));
        if ((Margin("fo:margin-bottom", "bottom") ?? all) is { } bottom) p.Set("spacing", "after", Math.Max(0, bottom));
        if (e.Bool("style:contextual-spacing") is { } contextual) p.OnOff("contextualSpacing", contextual);
        LineHeight(p, e, size);

        if (e["fo:text-align"] is { } align)
            p.Val("jc", align switch
            {
                "center" => "center", "justify" => e["fo:text-align-last"] == "justify" ? "distribute" : "both", "end" => "right", "right" => rightToLeft ? "left" : "right", "left" => rightToLeft ? "right" : "left", _ => "left",
            });
        if (e["style:vertical-align"] is { } vertical) p.Val("textAlignment", vertical switch { "top" => "top", "middle" => "center", "bottom" => "bottom", "baseline" => "baseline", _ => "auto" });
        return p;

        int? Margin(string name, string which) => e[name] is not { } v ? null : Twips(v) ?? (Percent(v) is { } part && inheritedMargin?.Invoke(which) is { } from ? (int)Math.Round(part * from) : null);
    }

    public static void First(WordProps p, int twips)
    {
        if (twips < 0) p.Set("ind", "hanging", -twips);
        else p.Set("ind", "firstLine", twips);
    }

    private static void LineHeight(WordProps p, XElem e, double size)
    {
        void Set(double line, string rule)
        {
            p.Set("spacing", "line", (long)Math.Clamp(Math.Round(line), 1, 31680));
            p.Set("spacing", "lineRule", rule);
        }
        if (e["fo:line-height"] is { } height)
        {
            if (height == "normal") Set(240, "auto");
            // cut, not rounded, as Word does it: 107% are 256
            else if (Percent(height) is { } part) Set(Math.Floor(part * 240 + 1e-6), "auto");
            else if (Points(height) is { } points) Set(points * 20, "exact");
        }
        else if (Points(e["style:line-height-at-least"]) is { } least) Set(least * 20, "atLeast");
        // white between the lines: Word has no such thing, the usual height of a line and it come closest
        else if (Points(e["style:line-spacing"]) is > 0 and var white) Set((size * 1.17 + white) * 20, "atLeast");
    }

    /// <summary>The tab stops as children of w:tabs.</summary>
    public static string TabsOf(XElem tabs, int from)
    {
        var sb = new StringBuilder();
        foreach (var t in tabs.ChildrenNamed("style:tab-stop"))
        {
            if (Twips(t["style:position"]) is not { } at) continue;
            var kind = t["style:type"] switch { "center" => "center", "right" => "right", "char" => "decimal", _ => "left" };
            var leader = (t["style:leader-style"], t["style:leader-text"]) switch
            {
                (null, null) => null, ("none", null) => null, (_, "·") => "middleDot", (_, "_") => "underscore", (_, "-") => "hyphen", (_, ".") => "dot", ("solid", _) => "underscore", ("dash" or "long-dash", _) => "hyphen", ("none", _) => null,
                (null, { } text) when string.IsNullOrWhiteSpace(text) => null, _ => "dot",
            };
            sb.Append(CultureInfo.InvariantCulture, $"<w:tab w:val=\"{kind}\"{(leader is null ? "" : $" w:leader=\"{leader}\"")} w:pos=\"{at + from}\"/>");
        }
        return sb.ToString();
    }

    // ───────────── borders ─────────────

    private static readonly string[] Sides = ["top", "left", "bottom", "right"];

    private static void Borders(WordProps p, XElem e)
    {
        if (!Sides.Any(s => (e["fo:border-" + s] ?? e["fo:border"]) is not null)) return;
        var sb = new StringBuilder();
        foreach (var side in Sides)
            if ((e["fo:border-" + side] ?? e["fo:border"]) is { } border)
                sb.Append(Border(side, border, e["style:border-line-width-" + side] ?? e["style:border-line-width"], Points(e["fo:padding-" + side] ?? e["fo:padding"]) ?? 0) ?? $"<w:{side} w:val=\"nil\"/>");
        p.Raw("pBdr", $"<w:pBdr>{sb}</w:pBdr>");
    }

    /// <summary>"0.5pt solid #000000" as a border of Word; null for none.</summary>
    /// <param name="lines">style:border-line-width of a double line: inner line, gap, outer line.</param>
    public static string? Border(string element, string? border, string? lines, double padding)
    {
        if (border is null or "none" or "hidden") return null;
        double width = 0.75;
        string style = "solid", color = "auto";
        foreach (var part in border.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (Points(part) is { } w) width = w;
            else if (Hex(part) is { } c) color = c;
            else if (part is "thin" or "medium" or "thick") width = part switch { "thin" => 0.5, "medium" => 1.5, _ => 3 };
            else style = part;
        }
        if (style is "none" or "hidden" || width <= 0) return null;
        var val = style switch
        {
            "double" => "double", "dotted" => "dotted", "dashed" => "dashed", "fine-dashed" => "dashSmallGap", "dash-dot" => "dotDash", "dash-dot-dot" => "dotDotDash", "groove" => "threeDEngrave", "ridge" => "threeDEmboss",
            "inset" => "inset", "outset" => "outset", "double-thin" => "double", _ => "single",
        };
        // the size of a double line in Word is that of one of its lines
        if (val == "double" && lines?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(Points).ToArray() is [{ } inner, { } gap, { } outer])
        {
            width = Math.Max(inner, outer);
            if (Math.Max(inner, outer) > Math.Min(inner, outer) * 1.8)
            {
                var space = gap < 1.2 ? "Small" : gap < 2.5 ? "Medium" : "Large";
                val = inner > outer ? $"thinThick{space}Gap" : $"thickThin{space}Gap";
            }
        }
        else if (val == "double") width /= 3;
        var size = (int)Math.Clamp(Math.Round(width * 8), 2, 96);
        return string.Create(CultureInfo.InvariantCulture, $"<w:{element} w:val=\"{val}\" w:sz=\"{size}\" w:space=\"{(int)Math.Clamp(Math.Round(padding), 0, 31)}\" w:color=\"{color}\"/>");
    }
}
