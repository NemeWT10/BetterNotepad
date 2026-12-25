using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

/// <summary>
/// Turns formatting of the Word model into attributes of style:text-properties, style:paragraph-properties and so on. Only what is set is
/// written: the rest comes from the styles below, as in Word.
/// </summary>
internal sealed class OdtLook(Theme theme, Action<string> useFont, string decimalSymbol, bool tabsFromIndent)
{
    private static readonly Dictionary<string, string> Highlights = new(StringComparer.Ordinal)
    {
        ["yellow"] = "#ffff00", ["green"] = "#00ff00", ["cyan"] = "#00ffff", ["magenta"] = "#ff00ff", ["blue"] = "#0000ff", ["red"] = "#ff0000", ["darkBlue"] = "#000080", ["darkCyan"] = "#008080", ["darkGreen"] = "#008000",
        ["darkMagenta"] = "#800080", ["darkRed"] = "#800000", ["darkYellow"] = "#808000", ["darkGray"] = "#808080", ["lightGray"] = "#c0c0c0", ["black"] = "#000000", ["white"] = "#ffffff",
    };

    private static string A(string name, string value) => $" {name}=\"{XmlText.Attr(value)}\"";

    public string? Color(WColor? c) => c?.Resolve(theme) is { } rgb ? OdfUnits.Color(rgb) : null;

    /// <summary>The fill of a shading with its pattern mixed in; null = none.</summary>
    public string? Ground(WShading? s)
    {
        if (s is null || s.Pattern == "nil") return null;
        var fill = s.Fill.Resolve(theme);
        var share = s.Pattern switch
        {
            "clear" => 0, "solid" => 1, _ when s.Pattern.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(s.Pattern.AsSpan(3), out var pct) => pct / 100.0, _ when s.Pattern.StartsWith("thin", StringComparison.Ordinal) => 0.25, _ => 0.5,
        };
        if (share == 0) return fill is { } f ? OdfUnits.Color(f) : null;
        Rgba front = s.Color.Resolve(theme) ?? Rgba.Black, back = fill ?? Rgba.White;
        static double Mix(byte a, byte b, double t) => (a * t + b * (1 - t)) / 255;
        return OdfUnits.Color(Rgba.From(Mix(front.R, back.R, share), Mix(front.G, back.G, share), Mix(front.B, back.B, share)));
    }

    // ───────────── letters ─────────────

    /// <summary>Attributes for what <paramref name="p"/> sets. <paramref name="size"/>: the size the letters end up with, in points.</summary>
    public string Text(RunProps p, double size)
    {
        var sb = new StringBuilder();
        if (p.Fonts is { } f)
        {
            var named = new RunFormat(new RunProps { Fonts = f }, theme);
            Font("style:font-name", f.Ascii ?? f.AsciiTheme ?? f.HAnsi ?? f.HAnsiTheme, (f.Ascii ?? f.AsciiTheme) is null ? named.HAnsi : named.Ascii);
            Font("style:font-name-asian", f.EastAsia ?? f.EastAsiaTheme, named.EastAsia);
            Font("style:font-name-complex", f.Complex ?? f.ComplexTheme, named.Complex);
        }
        void Font(string attribute, string? set, string name)
        {
            if (string.IsNullOrEmpty(set) || name.Length == 0) return;
            useFont(name);
            sb.Append(A(attribute, name));
        }
        if (p.Size is { } s) sb.Append(A("fo:font-size", Pt(s / 2.0))).Append(A("style:font-size-asian", Pt(s / 2.0)));
        if (p.SizeComplex is { } sc) sb.Append(A("style:font-size-complex", Pt(sc / 2.0)));
        if (p.Bold is { } b) sb.Append(A("fo:font-weight", b ? "bold" : "normal")).Append(A("style:font-weight-asian", b ? "bold" : "normal"));
        if (p.BoldComplex is { } bc) sb.Append(A("style:font-weight-complex", bc ? "bold" : "normal"));
        if (p.Italic is { } i) sb.Append(A("fo:font-style", i ? "italic" : "normal")).Append(A("style:font-style-asian", i ? "italic" : "normal"));
        if (p.ItalicComplex is { } ic) sb.Append(A("style:font-style-complex", ic ? "italic" : "normal"));
        if (p.Caps is { } caps) sb.Append(A("fo:text-transform", caps ? "uppercase" : "none"));
        if (p.SmallCaps is { } small) sb.Append(A("fo:font-variant", small ? "small-caps" : "normal"));
        if (p.DoubleStrike == true) sb.Append(" style:text-line-through-style=\"solid\" style:text-line-through-type=\"double\"");
        else if ((p.Strike ?? p.DoubleStrike) is { } strike) sb.Append(strike ? " style:text-line-through-style=\"solid\" style:text-line-through-type=\"single\"" : " style:text-line-through-style=\"none\" style:text-line-through-type=\"none\"");
        if (p.Outline is { } outline) sb.Append(A("style:text-outline", outline ? "true" : "false"));
        if (p.Shadow is { } shadow) sb.Append(A("fo:text-shadow", shadow ? "1pt 1pt" : "none"));
        if (p.Emboss is not null || p.Imprint is not null) sb.Append(A("style:font-relief", p.Emboss == true ? "embossed" : p.Imprint == true ? "engraved" : "none"));
        if (p.Hidden is { } hidden) sb.Append(A("text:display", hidden ? "none" : "true"));
        if (p.Color is { } color)
        {
            if (Color(color) is { } hex) sb.Append(A("fo:color", hex)).Append(" loext:opacity=\"100%\"");
            else sb.Append(" style:use-window-font-color=\"true\"");
        }
        if (p.Spacing is { } spacing) sb.Append(A("fo:letter-spacing", spacing == 0 ? "normal" : TwipsToPt(spacing)));
        if (p.Scale is { } scale) sb.Append(A("style:text-scale", scale + "%"));
        if (p.Kern is { } kern) sb.Append(A("style:letter-kerning", kern > 0 ? "true" : "false"));
        if (p.VertAlign is { } vertical and not "baseline") sb.Append(A("style:text-position", vertical == "superscript" ? "super 58%" : "sub 58%"));
        else if (p.Position is { } raise && size > 0) sb.Append(A("style:text-position", $"{N(Math.Round(raise / 2.0 / size * 100, 3))}% 100%"));
        else if (p.VertAlign == "baseline") sb.Append(" style:text-position=\"0% 100%\"");
        if (p.Highlight is { } light and not "none" && Highlights.TryGetValue(light, out var marker)) sb.Append(A("fo:background-color", marker));
        else if (p.Shading is not null) sb.Append(A("fo:background-color", Ground(p.Shading) ?? "transparent"));
        else if (p.Highlight == "none") sb.Append(" fo:background-color=\"transparent\"");
        if (p.Underline is { } under) sb.Append(Underline(under)).Append(under == "none" ? "" : A("style:text-underline-color", Color(p.UnderlineColor) ?? "font-color"));
        if (p.Border is { } border) sb.Append(A("fo:border", Border(border) ?? "none")).Append(border.Visible ? " fo:padding=\"0pt\"" : "");
        Language(sb, "", p.NoProof == true ? "zxx" : p.Lang);
        Language(sb, "-asian", p.LangEastAsia);
        Language(sb, "-complex", p.LangComplex);
        foreach (var (name, raw) in p.Extra is { } extra ? Fragment.Split(extra) : [])
            if (name == "w:em") sb.Append(A("style:text-emphasize", (Attribute(raw, "val") ?? "none") switch { "none" => "none", "underDot" => "dot below", "comma" => "accent above", "circle" => "circle above", _ => "dot above" }));
        return sb.ToString();
    }

    private static string? Attribute(string raw, string name)
    {
        var at = raw.IndexOf($"{name}=\"", StringComparison.Ordinal);
        return at < 0 ? null : raw[(at + name.Length + 2)..raw.IndexOf('"', at + name.Length + 2)];
    }

    private static void Language(StringBuilder sb, string which, string? tag)
    {
        if (string.IsNullOrEmpty(tag)) return;
        var parts = tag.Split('-');
        var (l, c) = which.Length == 0 ? ("fo:language", "fo:country") : ($"style:language{which}", $"style:country{which}");
        sb.Append(A(l, parts[0])).Append(A(c, parts.Length > 1 ? parts[^1] : "none"));
    }

    private static string Underline(string u)
    {
        if (u == "none") return " style:text-underline-style=\"none\"";
        var (style, bold, twice) = u switch
        {
            "double" => ("solid", false, true), "wavyDouble" => ("wave", false, true), "thick" => ("solid", true, false), "dotted" => ("dotted", false, false), "dottedHeavy" => ("dotted", true, false), "dash" => ("dash", false, false),
            "dashedHeavy" => ("dash", true, false), "dashLong" => ("long-dash", false, false), "dashLongHeavy" => ("long-dash", true, false), "dotDash" => ("dot-dash", false, false), "dashDotHeavy" => ("dot-dash", true, false),
            "dotDotDash" => ("dot-dot-dash", false, false), "dashDotDotHeavy" => ("dot-dot-dash", true, false), "wave" => ("wave", false, false), "wavyHeavy" => ("wave", true, false), _ => ("solid", false, false),
        };
        return $" style:text-underline-style=\"{style}\"{(twice ? " style:text-underline-type=\"double\"" : "")} style:text-underline-width=\"{(bold ? "bold" : "auto")}\"{(u == "words" ? " style:text-underline-mode=\"skip-white-space\"" : "")}";
    }

    // ───────────── borders ─────────────

    /// <summary>"0.5pt solid #000000"; null for no line.</summary>
    public string? Border(WBorder? b) => b is not { Visible: true } ? null : $"{Pt(WidthOf(b))} {StyleOf(b.Style)} {Color(b.Color) ?? "#000000"}";

    /// <summary>The whole width of a line in points: a double one has two and a gap.</summary>
    public static double WidthOf(WBorder? b) => b is not { Visible: true } ? 0 : Lines(b) is { } l ? l.Inner + l.Gap + l.Outer : Math.Max(b.Size, 2) / 8.0;

    private static string StyleOf(string s) => s switch
    {
        "double" or "triple" => "double", "dotted" => "dotted", "dashed" => "dashed", "dashSmallGap" => "fine-dashed", "dotDash" => "dash-dot", "dotDotDash" => "dash-dot-dot", "threeDEngrave" => "groove", "threeDEmboss" => "ridge", "inset" => "inset",
        "outset" => "outset", _ => s.StartsWith("thin", StringComparison.Ordinal) || s.StartsWith("thick", StringComparison.Ordinal) && s.Length > 5 ? "double" : "solid",
    };

    /// <summary>The two lines of a double border and what is between.</summary>
    public static (double Inner, double Gap, double Outer)? Lines(WBorder b)
    {
        var size = Math.Max(b.Size, 2) / 8.0;
        var gap = b.Style.Contains("Large", StringComparison.Ordinal) ? 3 : b.Style.Contains("Medium", StringComparison.Ordinal) ? 1.5 : 0.75;
        if (b.Style is "double" or "triple") return (size, size, size);
        if (b.Style.StartsWith("thinThick", StringComparison.Ordinal)) return (size, gap, size / 3);
        return b.Style.StartsWith("thickThin", StringComparison.Ordinal) ? (size / 3, gap, size) : null;
    }

    /// <summary>Four sides with the room inside of them.</summary>
    public string Borders(WBorder? top, WBorder? left, WBorder? bottom, WBorder? right, Func<string, double?> padding)
    {
        var sb = new StringBuilder();
        foreach (var (side, b) in new[] { ("top", top), ("left", left), ("bottom", bottom), ("right", right) })
        {
            sb.Append(A("fo:border-" + side, Border(b) ?? "none"));
            if (b is { Visible: true } && Lines(b) is { } l) sb.Append(A("style:border-line-width-" + side, $"{Pt(l.Inner)} {Pt(l.Gap)} {Pt(l.Outer)}"));
            if (padding(side) is { } p) sb.Append(A("fo:padding-" + side, Pt(p)));
        }
        return sb.ToString();
    }

    // ───────────── paragraphs ─────────────

    /// <summary>
    /// Attributes and children of style:paragraph-properties for what <paramref name="p"/> sets. <paramref name="whole"/> is the paragraph with all styles:
    /// tab stops are written as a whole, counted from the indent, and lines around it take room from the indents.
    /// </summary>
    public (string Attributes, string Children) Paragraph(ParaProps p, ParaFormat whole, bool withTabs)
    {
        var sb = new StringBuilder();
        var rtl = whole.RightToLeft;
        if (p.RightToLeft is { } bidi) sb.Append(A("style:writing-mode", bidi ? "rl-tb" : "lr-tb"));
        if (p.Align is { } align)
            sb.Append(align switch
            {
                ParaAlign.Center => " fo:text-align=\"center\"", ParaAlign.Right => " fo:text-align=\"end\"", ParaAlign.Justify => " fo:text-align=\"justify\"", ParaAlign.Distribute => " fo:text-align=\"justify\" fo:text-align-last=\"justify\"", _ => " fo:text-align=\"start\"",
            }).Append(align is ParaAlign.Justify or ParaAlign.Distribute ? " style:justify-single-word=\"false\"" : "");
        var borders = whole.Props.Borders;
        double Room(WBorder? b) => b is { Visible: true } ? b.Space + WidthOf(b) : 0;
        double roomStart = Room(rtl ? borders?.Right : borders?.Left), roomEnd = Room(rtl ? borders?.Left : borders?.Right);
        var bordered = p.Borders is not null;
        string start = rtl ? "right" : "left", end = rtl ? "left" : "right";
        if (p.IndentStart is not null || p.IndentStartChars is not null || bordered && roomStart > 0) sb.Append(A("fo:margin-" + start, Pt(whole.IndentStart - roomStart)));
        if (p.IndentEnd is not null || p.IndentEndChars is not null || bordered && roomEnd > 0) sb.Append(A("fo:margin-" + end, Pt(whole.IndentEnd - roomEnd)));
        if (p.IndentFirst is not null || p.IndentFirstChars is not null) sb.Append(A("fo:text-indent", Pt(whole.IndentFirst))).Append(" style:auto-text-indent=\"false\"");
        if (p.SpaceBefore is not null || p.SpaceBeforeLines is not null || p.SpaceBeforeAuto is not null) sb.Append(A("fo:margin-top", Pt(whole.Props.SpaceBeforeAuto == true ? 14 : whole.SpaceBefore)));
        if (p.SpaceAfter is not null || p.SpaceAfterLines is not null || p.SpaceAfterAuto is not null) sb.Append(A("fo:margin-bottom", Pt(whole.Props.SpaceAfterAuto == true ? 14 : whole.SpaceAfter)));
        if (p.ContextualSpacing is { } contextual) sb.Append(A("style:contextual-spacing", contextual ? "true" : "false"));
        if (p.Line is not null || p.LineRule is not null)
        {
            var line = whole.Props.Line ?? 240;
            sb.Append((whole.Props.LineRule ?? LineRule.Auto) switch { LineRule.Exact => A("fo:line-height", TwipsToPt(line)), LineRule.AtLeast => A("style:line-height-at-least", TwipsToPt(line)), _ => A("fo:line-height", $"{N(line / 2.4)}%") });
        }
        if (p.KeepNext is { } next) sb.Append(A("fo:keep-with-next", next ? "always" : "auto"));
        if (p.KeepLines is { } keep) sb.Append(A("fo:keep-together", keep ? "always" : "auto"));
        if (p.PageBreakBefore is { } page) sb.Append(A("fo:break-before", page ? "page" : "auto"));
        if (p.WidowControl is { } widows) sb.Append(widows ? " fo:orphans=\"2\" fo:widows=\"2\"" : " fo:orphans=\"0\" fo:widows=\"0\"");
        if (p.SuppressLineNumbers is { } quiet) sb.Append(A("text:number-lines", quiet ? "false" : "true"));
        if (p.SnapToGrid is { } snap) sb.Append(A("style:snap-to-layout-grid", snap ? "true" : "false"));
        if (p.TextAlignment is { } vertical) sb.Append(A("style:vertical-align", vertical switch { "top" => "top", "center" => "middle", "bottom" => "bottom", "baseline" => "baseline", _ => "auto" }));
        if (p.Shading is not null) sb.Append(A("fo:background-color", Ground(p.Shading) ?? "transparent"));
        if (bordered)
        {
            var all = borders!;
            sb.Append(Borders(all.Top, all.Left, all.Bottom, all.Right, side => (side switch { "top" => all.Top, "left" => all.Left, "bottom" => all.Bottom, _ => all.Right }) is { Visible: true } line ? line.Space : 0)).Append(" style:shadow=\"none\"");
        }

        var children = "";
        if (p.Tabs is not null || withTabs)
        {
            var tabs = new StringBuilder();
            foreach (var t in whole.Tabs)
            {
                if (t.Kind is "clear" or "bar" or "num") continue;
                tabs.Append($"<style:tab-stop style:position=\"{Pt(t.Position / 20.0 - (tabsFromIndent ? whole.IndentStart - roomStart : 0))}\"");
                if (t.Kind is "center" or "right" or "end") tabs.Append(t.Kind == "center" ? " style:type=\"center\"" : " style:type=\"right\"");
                if (t.Kind == "decimal") tabs.Append("" + A("style:type", "char") + A("style:char", decimalSymbol));
                if (t.Leader is { } leader and not "none") tabs.Append(leader switch { "hyphen" => " style:leader-style=\"dash\" style:leader-text=\"-\"", "underscore" or "heavy" => " style:leader-style=\"solid\" style:leader-text=\"_\"", "middleDot" => " style:leader-style=\"dotted\" style:leader-text=\"·\"", _ => " style:leader-style=\"dotted\" style:leader-text=\".\"" });
                tabs.Append("/>");
            }
            children = tabs.Length == 0 ? "<style:tab-stops/>" : $"<style:tab-stops>{tabs}</style:tab-stops>";
        }
        return (sb.ToString(), children);
    }

    /// <summary>What is different in <paramref name="now"/>, as if it were set directly: the part of a table style in a paragraph.</summary>
    public static T Difference<T>(T was, T now) where T : class, new()
    {
        var d = new T();
        foreach (var p in typeof(T).GetProperties())
        {
            if (!p.CanWrite || p.GetIndexParameters().Length > 0) continue;
            var value = p.GetValue(now);
            if (value is not null && !Equals(p.GetValue(was), value)) p.SetValue(d, value);
        }
        return d;
    }
}
