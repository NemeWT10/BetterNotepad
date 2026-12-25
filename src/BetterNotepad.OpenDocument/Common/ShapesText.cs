using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Text of shapes on slides and sheets: text:p and text:list → a:p. What a paragraph has from the styles of its shape goes into the list style
/// of the shape (or stands in the master for a placeholder); paragraphs and letters only say what differs.
/// </summary>
/// <param name="styles">The styles of the document.</param>
/// <param name="paint">Gives the colors.</param>
public sealed class OdfShapeText(OdfDocument document, OdfStyles styles, OdfPaint paint)
{
    /// <summary>a:hlinkClick for an address; "" for one that is left out.</summary>
    public Func<string, string>? Link { get; set; }

    /// <summary>The font as the theme calls it ("+mn-lt"), or itself.</summary>
    public Func<string, string>? Face { get; set; }

    /// <summary>What a field shows that only the caller knows: header, footer and date of a slide, its name. Null = the text in the file.</summary>
    public Func<XElem, string?>? Field { get; set; }

    /// <summary>A shape in a paragraph of a shape, with the size of the letters around it: PowerPoint writes equations that way. What comes back stands beside the runs; null = left out.</summary>
    public Func<XElem, double, string?>? Inside { get; set; }

    // ───────────── letters ─────────────

    private static readonly XElem[] None = [];

    /// <summary>style:text-properties of a style and those it comes from, nearest first, up to a style that is already counted.</summary>
    public List<XElem> LettersOf(OdfStyle? style, Func<OdfStyle, bool>? stop = null, bool withDefault = false) => GroupsOf(style, "style:text-properties", stop, withDefault);

    public List<XElem> ParagraphsOf(OdfStyle? style, Func<OdfStyle, bool>? stop = null, bool withDefault = false) => GroupsOf(style, "style:paragraph-properties", stop, withDefault);

    private List<XElem> GroupsOf(OdfStyle? style, string group, Func<OdfStyle, bool>? stop, bool withDefault)
    {
        var list = new List<XElem>();
        foreach (var s in styles.Chain(style, withDefault))
        {
            if (stop?.Invoke(s) == true) break;
            if (s.Element.Child(group) is { } g) list.Add(g);
        }
        return list;
    }

    private static string? Get(IReadOnlyList<XElem> groups, string attribute)
    {
        foreach (var g in groups)
            if (g[attribute] is { } v) return v;
        return null;
    }

    /// <summary>The size of letters in points; percentages count from what comes after them.</summary>
    public static double? SizeOf(IReadOnlyList<XElem> groups, double under)
    {
        double factor = 1;
        foreach (var g in groups)
        {
            if (g["fo:font-size"] is not { } v) continue;
            if (OdfUnits.Points(v) is { } points) return points * factor;
            factor *= OdfUnits.Percent(v) ?? 1;
        }
        return factor == 1 ? null : under * factor;
    }

    /// <summary>An a:rPr, a:defRPr or a:endParaRPr with what these groups say.</summary>
    /// <param name="under">The size a percentage counts from when no group has a length.</param>
    /// <param name="shape">Fontwork: line and fill of all letters.</param>
    /// <param name="link">a:hlinkClick.</param>
    public string Letters(string element, IReadOnlyList<XElem> groups, double under = 18, string shape = "", string link = "")
    {
        var a = new StringBuilder();
        var inside = new StringBuilder();
        if (Get(groups, "fo:language") is { Length: > 0 } language && language is not ("none" or "zxx" or "und"))
        {
            var country = Get(groups, "fo:country");
            a.Append($" lang=\"{XmlText.Attr(country is { Length: > 0 } and not "none" ? $"{language}-{country}" : language)}\"");
        }
        if (SizeOf(groups, under) is { } size) a.Append(CultureInfo.InvariantCulture, $" sz=\"{(int)Math.Clamp(Math.Round(size * 100), 100, 400000)}\"");
        if (Get(groups, "fo:font-weight") is { } weight) a.Append(weight == "bold" || (int.TryParse(weight, out var w) && w >= 600) ? " b=\"1\"" : " b=\"0\"");
        if (Get(groups, "fo:font-style") is { } italic) a.Append(italic is "italic" or "oblique" ? " i=\"1\"" : " i=\"0\"");
        var drawn = Get(groups, "style:text-underline-style");
        if (drawn is not null) a.Append($" u=\"{Underline(drawn, Get(groups, "style:text-underline-type") == "double", Get(groups, "style:text-underline-width") is "bold" or "thick", Get(groups, "style:text-underline-mode") == "skip-white-space")}\"");
        var through = Get(groups, "style:text-line-through-style") ?? Get(groups, "style:text-line-through-type");
        if (through is not null) a.Append(through == "none" ? " strike=\"noStrike\"" : Get(groups, "style:text-line-through-type") == "double" ? " strike=\"dblStrike\"" : " strike=\"sngStrike\"");
        if (Get(groups, "style:letter-kerning") is { } kern) a.Append(kern == "true" ? " kern=\"1200\"" : " kern=\"0\"");
        string? transform = Get(groups, "fo:text-transform"), variant = Get(groups, "fo:font-variant");
        if (transform is not null || variant is not null) a.Append(transform == "uppercase" ? " cap=\"all\"" : variant == "small-caps" ? " cap=\"small\"" : " cap=\"none\"");
        if (Get(groups, "fo:letter-spacing") is { } spacing) a.Append(CultureInfo.InvariantCulture, $" spc=\"{(int)Math.Clamp(Math.Round((OdfUnits.Points(spacing) ?? 0) * 100), -400000, 400000)}\"");
        if (Get(groups, "style:text-position") is { } position) a.Append(CultureInfo.InvariantCulture, $" baseline=\"{Baseline(position)}\"");

        inside.Append(shape.Length > 0 ? shape : LineAndFill(groups));
        if (Get(groups, "fo:text-shadow") is { } shadow and not "none")
        {
            var parts = shadow.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var lengths = parts.Select(p => OdfUnits.Points(p)).OfType<double>().ToList();
            double dx = lengths.ElementAtOrDefault(0), dy = lengths.ElementAtOrDefault(1);
            var color = parts.Select(p => OdfUnits.Color(p)).FirstOrDefault(c => c is not null) ?? new Rgba(0xFF808080);
            inside.Append(CultureInfo.InvariantCulture, $"<a:effectLst><a:outerShdw blurRad=\"{Units.PtToEmu(lengths.ElementAtOrDefault(2))}\" dist=\"{Units.PtToEmu(Math.Sqrt(dx * dx + dy * dy))}\" dir=\"{Math.Round((Math.Atan2(dy, dx) * 180 / Math.PI + 360) % 360 * 60000)}\" algn=\"tl\">{paint.Color(color)}</a:outerShdw></a:effectLst>");
        }
        if (Get(groups, "fo:background-color") is { } back && OdfUnits.Color(back) is { } marked) inside.Append($"<a:highlight>{paint.Color(marked)}</a:highlight>");
        if (drawn is not (null or "none") && OdfUnits.Color(Get(groups, "style:text-underline-color")) is { } line) inside.Append($"<a:uFill>{paint.Solid(line)}</a:uFill>");
        if (FontOf(groups, "") is { } latin) inside.Append($"<a:latin typeface=\"{XmlText.Attr(Face?.Invoke(latin) ?? latin)}\"/>");
        if (FontOf(groups, "-asian") is { } asian) inside.Append($"<a:ea typeface=\"{XmlText.Attr(asian)}\"/>");
        if (FontOf(groups, "-complex") is { } complex) inside.Append($"<a:cs typeface=\"{XmlText.Attr(complex)}\"/>");
        inside.Append(link);
        return inside.Length == 0 ? $"<{element}{a}/>" : $"<{element}{a}>{inside}</{element}>";
    }

    private string LineAndFill(IReadOnlyList<XElem> groups)
    {
        foreach (var g in groups)
        {
            if (g["fo:color"] is null && g["style:use-window-font-color"] is null) continue;
            // LibreOffice writes "0 %" beside the automatic color; that is no wish for letters nobody sees
            var veiled = groups.FirstOrDefault(static x => x["loext:opacity"] is not null);
            var see = veiled is null || (veiled["fo:color"] is null && veiled.Bool("style:use-window-font-color") == true) ? 1 : OdfUnits.Percent(veiled["loext:opacity"]) ?? 1;
            // "automatic": black on paper
            var color = g.Bool("style:use-window-font-color") == true ? Rgba.Black : OdfUnits.Color(g["fo:color"]) ?? Rgba.Black;
            var fill = paint.Solid(color, see, g.Child("loext:char-complex-color"));
            return Get(groups, "style:text-outline") == "true" ? $"<a:ln w=\"9525\">{fill}</a:ln><a:noFill/>" : fill;
        }
        return Get(groups, "style:text-outline") == "true" ? "<a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln><a:noFill/>" : "";
    }

    private string? FontOf(IReadOnlyList<XElem> groups, string script)
    {
        foreach (var g in groups)
        {
            if (g["style:font-name" + script] is { Length: > 0 } name) return styles.FindFont(name)?.Family ?? name;
            if (OdfStyles.Family(g[script.Length == 0 ? "fo:font-family" : "style:font-family" + script]) is { } family) return family;
        }
        return null;
    }

    private static string Underline(string style, bool twice, bool bold, bool words) => style switch
    {
        "none" => "none", "dotted" => bold ? "dottedHeavy" : "dotted", "dash" => bold ? "dashHeavy" : "dash", "long-dash" => bold ? "dashLongHeavy" : "dashLong", "dot-dash" => bold ? "dotDashHeavy" : "dotDash",
        "dot-dot-dash" => bold ? "dotDotDashHeavy" : "dotDotDash", "wave" => twice ? "wavyDbl" : bold ? "wavyHeavy" : "wavy", _ => twice ? "dbl" : bold ? "heavy" : words ? "words" : "sng",
    };

    /// <summary>"super 58%", "-33% 58%" → thousandths of a percent.</summary>
    private static int Baseline(string s)
    {
        var first = s.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
        return first switch { "super" => 30000, "sub" => -25000, _ => (int)Math.Round(Math.Clamp(OdfUnits.Percent(first) ?? 0, -4, 4) * 100000) };
    }

    // ───────────── paragraphs ─────────────

    /// <summary>What a list adds to a paragraph.</summary>
    /// <param name="Level">0 to 8.</param>
    /// <param name="Item">False for a paragraph that stands in the list without a number (text:list-header, a second paragraph of an entry).</param>
    /// <param name="Restart">The number it begins with, when the file says so.</param>
    public readonly record struct ListPlace(int Level, OdfListLevel? Style, bool Item, int? Restart);

    /// <summary>An a:pPr or a:lvl1pPr with what these groups and the list say.</summary>
    /// <param name="inside">Goes to the end: a:defRPr.</param>
    /// <param name="plain">A paragraph in no list whose shape may have bullets of its own.</param>
    /// <param name="indents">The margins that apply when the groups say none (a list adds its own to them).</param>
    public string Paragraph(string element, IReadOnlyList<XElem> groups, ListPlace? list, string inside = "", bool plain = false, IReadOnlyList<XElem>? indents = null)
    {
        var a = new StringBuilder();
        var sb = new StringBuilder();
        var bullet = list is { Item: true } p ? p.Style : null;
        string? left = Get(groups, "fo:margin-left") ?? Get(groups, "fo:margin"), first = Get(groups, "fo:text-indent");
        if (list is { Style: { } level })
        {
            // the list counts from the margin of the paragraph
            double margin = OdfUnits.Points(left ?? Get(indents ?? None, "fo:margin-left")) ?? 0, text = OdfUnits.Points(first ?? Get(indents ?? None, "fo:text-indent")) ?? 0;
            // PowerPoint says the same twice, at the paragraph and in the list
            if (!level.IsLabelAlignment && margin > 0 && Math.Abs(margin - level.IndentLeft) < 0.6 && Math.Abs(text - level.IndentFirst) < 0.6) (margin, text) = (0, 0);
            var (at, hang) = level.IsLabelAlignment ? (left is null ? level.IndentLeft : margin, first is null ? level.IndentFirst : text) : (margin + level.IndentLeft, level.IndentFirst + text);
            if (level.Align is "end" or "right" && !level.IsLabelAlignment) hang = Math.Min(hang, 0);
            a.Append(CultureInfo.InvariantCulture, $" marL=\"{Emu(Math.Max(0, at))}\"").Append(CultureInfo.InvariantCulture, $" indent=\"{Emu(bullet is null && !level.IsLabelAlignment ? Math.Max(0, text) : Math.Max(hang, -Math.Max(0, at)))}\"");
        }
        else
        {
            if (left is not null || plain) a.Append(CultureInfo.InvariantCulture, $" marL=\"{Emu(Math.Max(0, OdfUnits.Points(left ?? Get(indents ?? None, "fo:margin-left")) ?? 0))}\"");
            if (first is not null || plain) a.Append(CultureInfo.InvariantCulture, $" indent=\"{Emu(OdfUnits.Points(first ?? Get(indents ?? None, "fo:text-indent")) ?? 0)}\"");
        }
        if ((Get(groups, "fo:margin-right") ?? Get(groups, "fo:margin")) is { } right) a.Append(CultureInfo.InvariantCulture, $" marR=\"{Emu(Math.Max(0, OdfUnits.Points(right) ?? 0))}\"");
        if (list is { Level: > 0 } deep && element == "a:pPr") a.Append(CultureInfo.InvariantCulture, $" lvl=\"{Math.Min(deep.Level, 8)}\"");
        var rtl = Get(groups, "style:writing-mode") is { } mode && mode.StartsWith("rl", StringComparison.Ordinal);
        if (Get(groups, "fo:text-align") is { } align) a.Append($" algn=\"{align switch { "center" => "ctr", "right" => "r", "end" => rtl ? "l" : "r", "justify" => Get(groups, "fo:text-align-last") == "justify" ? "dist" : "just", "left" => "l", _ => rtl && align == "start" ? "r" : "l" }}\"");
        if (Get(groups, "style:tab-stop-distance") is { } tab && OdfUnits.Points(tab) is > 0 and var distance) a.Append(CultureInfo.InvariantCulture, $" defTabSz=\"{Emu(distance)}\"");
        if (Get(groups, "style:writing-mode") is { } way && way.StartsWith("rl", StringComparison.Ordinal) | way.StartsWith("lr", StringComparison.Ordinal)) a.Append(rtl ? " rtl=\"1\"" : " rtl=\"0\"");
        if (Get(groups, "style:punctuation-wrap") is { } hanging) a.Append(hanging == "hanging" ? " hangingPunct=\"1\"" : " hangingPunct=\"0\"");

        if (Get(groups, "fo:line-height") is { } height)
        {
            if (OdfUnits.Percent(height) is { } share) sb.Append(CultureInfo.InvariantCulture, $"<a:lnSpc><a:spcPct val=\"{Math.Round(Math.Clamp(share, 0.01, 132) * 100000)}\"/></a:lnSpc>");
            else if (OdfUnits.Points(height) is > 0 and var exact) sb.Append(CultureInfo.InvariantCulture, $"<a:lnSpc><a:spcPts val=\"{Math.Round(Math.Min(exact, 1584) * 100)}\"/></a:lnSpc>");
            else sb.Append("<a:lnSpc><a:spcPct val=\"100000\"/></a:lnSpc>");
        }
        foreach (var (name, side) in new[] { ("spcBef", "top"), ("spcAft", "bottom") })
            if ((Get(groups, "fo:margin-" + side) ?? Get(groups, "fo:margin")) is { } space)
                sb.Append(OdfUnits.Percent(space) is { } of ? string.Create(CultureInfo.InvariantCulture, $"<a:{name}><a:spcPct val=\"{Math.Round(Math.Clamp(of, 0, 132) * 100000)}\"/></a:{name}>")
                    : string.Create(CultureInfo.InvariantCulture, $"<a:{name}><a:spcPts val=\"{Math.Round(Math.Clamp(OdfUnits.Points(space) ?? 0, 0, 1584) * 100)}\"/></a:{name}>"));
        if (list is not null) sb.Append(bullet is null ? "<a:buNone/>" : Bullet(bullet, list.Value.Restart));
        else if (plain) sb.Append("<a:buNone/>");
        foreach (var g in groups)
        {
            if (g.Child("style:tab-stops") is not { } stops) continue;
            var tabs = string.Concat(stops.ChildrenNamed("style:tab-stop").Where(t => OdfUnits.Points(t["style:position"]) is not null).Take(32).Select(t =>
                string.Create(CultureInfo.InvariantCulture, $"<a:tab pos=\"{Emu(OdfUnits.Points(t["style:position"])!.Value)}\" algn=\"{t["style:type"] switch { "center" => "ctr", "right" => "r", "char" => "dec", _ => "l" }}\"/>")));
            sb.Append(tabs.Length == 0 ? "" : $"<a:tabLst>{tabs}</a:tabLst>");
            break;
        }
        sb.Append(inside);
        return a.Length + sb.Length == 0 ? "" : sb.Length == 0 ? $"<{element}{a}/>" : $"<{element}{a}>{sb}</{element}>";
    }

    private static long Emu(double points) => Math.Clamp(Units.PtToEmu(points), -51206400, 51206400);

    /// <summary>Color, size, font and sign of a level.</summary>
    public string Bullet(OdfListLevel level, int? start = null)
    {
        var look = level.Element.Child("style:text-properties");
        List<XElem> groups = look is null ? [] : [look];
        if (level.TextStyle is { } named) groups.AddRange(LettersOf(styles.Find("text", named) ?? styles.Find("text", named, OdfScope.Styles)));
        var sb = new StringBuilder();
        if (OdfUnits.Color(Get(groups, "fo:color")) is { } color && look?.Bool("style:use-window-font-color") != true) sb.Append($"<a:buClr>{paint.Color(color, 1, look?.Child("loext:char-complex-color"))}</a:buClr>");
        if ((OdfUnits.Percent(level.Element["text:bullet-relative-size"]) ?? OdfUnits.Percent(look?["fo:font-size"])) is { } share && Math.Abs(share - 1) > 0.005) sb.Append(CultureInfo.InvariantCulture, $"<a:buSzPct val=\"{Math.Round(Math.Clamp(share, 0.25, 4) * 100000)}\"/>");
        if (level.IsPicture && document.DataOf(level.Element) is { } data && OdfPicture.From(data) is { } picture && Picture?.Invoke(picture) is { } id) return sb.Append($"<a:buBlip><a:blip xmlns:r=\"{Namespaces.R}\" r:embed=\"{id}\"/></a:buBlip>").ToString();
        if (level.IsBullet || level.IsPicture)
        {
            var sign = level.BulletChar;
            var font = FontOf(groups, "");
            if (font is "StarSymbol" or "OpenSymbol" or "Star Symbol" || font is null)
            {
                // the symbol font of LibreOffice is on no other computer
                sign = sign[0] switch { '\uE00A' or '\uF0B7' or '\uE00C' => "•", '\uE006' or '\uF0A7' => "▪", '\uE003' => "◆", '\uE001' => "■", '\uE002' => "□", '\uE008' or '\uF0D8' => "➢", '\uE009' or '\uF0FC' => "✔", '\uE00B' => "✗", >= '\uE000' and <= '\uF8FF' => "•", _ => sign };
                font = "Arial";
            }
            return sb.Append($"<a:buFont typeface=\"{XmlText.Attr(font)}\"/><a:buChar char=\"{XmlText.Attr(sign)}\"/>").ToString();
        }
        if (level.NumFormat.Length == 0) return "<a:buNone/>";
        if (FontOf(groups, "") is { } face) sb.Append($"<a:buFont typeface=\"{XmlText.Attr(face)}\"/>");
        var from = start ?? level.Start;
        return sb.Append($"<a:buAutoNum type=\"{Scheme(level)}\"{(from is > 1 and <= 32767 ? $" startAt=\"{from.ToString(CultureInfo.InvariantCulture)}\"" : "")}/>").ToString();
    }

    /// <summary>The relationship of a picture used as a bullet.</summary>
    public Func<OdfPicture, string>? Picture { get; set; }

    private static string Scheme(OdfListLevel level)
    {
        var (before, after) = (level.Prefix.Trim(), level.Suffix.Trim());
        if (level.ListFormat is { } format)
        {
            // "(%1%)"
            var one = format.IndexOf('%');
            var last = format.LastIndexOf('%');
            if (one >= 0 && last > one) (before, after) = (format[..one].Trim(), format[(last + 1)..].Trim());
        }
        var around = before.EndsWith('(') && after.StartsWith(')') ? "ParenBoth" : after.StartsWith(')') ? "ParenR" : after.StartsWith('.') ? "Period" : "Plain";
        var kind = level.NumFormat switch { "a" => "alphaLc", "A" => "alphaUc", "i" => "romanLc", "I" => "romanUc", _ => "arabic" };
        // only plain numbers exist without a sign behind them
        return kind + (around == "Plain" && kind != "arabic" ? "Period" : around);
    }

    // ───────────── the text ─────────────

    /// <summary>How the text of one shape is read.</summary>
    public sealed record Setting
    {
        public OdfScope Scope { get; init; }

        /// <summary>The list style of the shape: used by lists that name none.</summary>
        public OdfListStyle? List { get; init; }

        /// <summary>The paragraph style of the shape (draw:text-style-name): under those of the paragraphs.</summary>
        public OdfStyle? Paragraph { get; init; }

        /// <summary>The size of letters percentages count from, by level.</summary>
        public Func<int, double> Size { get; init; } = static _ => 18;

        /// <summary>The indents paragraphs have from the shape, by level: what its lists add to.</summary>
        public Func<int, IReadOnlyList<XElem>>? Indents { get; init; }

        /// <summary>Paragraphs outside of lists must say that they have no bullet: the placeholder has some.</summary>
        public bool HasBullets { get; init; }

        /// <summary>What the text has from its placeholder or the presentation: it is not said again.</summary>
        public OdfLevels? Known { get; init; }

        /// <summary>Properties of the shape by level (nearest first): under those of the paragraphs, above what is known.</summary>
        public Func<int, IReadOnlyList<XElem>>? ShapeLetters { get; init; }
        public Func<int, IReadOnlyList<XElem>>? ShapeParagraphs { get; init; }

        /// <summary>See <see cref="OdfShape.LetterLook"/>.</summary>
        public string LetterLook { get; init; } = "";

        /// <summary>A language for text that names none; "" = nothing.</summary>
        public string Language { get; init; } = "";

        /// <summary>Counts paragraphs as they are written: animations name them by number.</summary>
        public Action<XElem, int>? Written { get; init; }
    }

    /// <summary>All paragraphs in an element as a:p; at least one.</summary>
    public string Write(XElem holder, Setting how)
    {
        var sb = new StringBuilder();
        var count = 0;
        Blocks(holder, null, how, sb, ref count, null, 0);
        return sb.Length == 0 ? "<a:p/>" : sb.ToString();
    }

    private void Blocks(XElem holder, OdfListStyle? list, Setting how, StringBuilder sb, ref int count, ListPlace? place, int depth)
    {
        if (depth > 40) return;
        foreach (var c in holder.Children)
            switch (c.Name)
            {
                case "text:p" or "text:h":
                    how.Written?.Invoke(c, count++);
                    sb.Append(One(c, how, place));
                    // what follows in the same entry has no number of its own
                    if (place is { Item: true } p) place = p with { Item = false, Restart = null };
                    break;
                case "text:list":
                {
                    var style = styles.FindList(c["text:style-name"], how.Scope) ?? list ?? how.List;
                    var level = (place?.Level ?? -1) + 1;
                    var looks = style?.Levels[Math.Min(level + 1, 10)];
                    foreach (var item in c.Children)
                    {
                        if (item.Name is not ("text:list-item" or "text:list-header")) continue;
                        Blocks(item, style, how, sb, ref count, new ListPlace(Math.Min(level, 8), looks, item.Name == "text:list-item", item.Int("text:start-value")), depth + 1);
                    }
                    break;
                }
                case "text:section" or "text:numbered-paragraph" or "text:soft-page-break": Blocks(c, list, how, sb, ref count, place, depth + 1); break;
            }
    }

    private string One(XElem p, Setting how, ListPlace? place)
    {
        var style = styles.Find("paragraph", p["text:style-name"], how.Scope);
        // names of paragraph styles in presentations may only stand for the style of the shape
        List<XElem> letters = LettersOf(style), groups = ParagraphsOf(style);
        if (how.Paragraph is not null && how.Paragraph != style)
        {
            letters.AddRange(LettersOf(how.Paragraph));
            groups.AddRange(ParagraphsOf(how.Paragraph));
        }
        // a style can switch the number off
        if (place is { Item: true } && styles.Chain(style, false).Select(s => s.Element.Child("style:paragraph-properties")?["text:enable-numbering"] ?? s.Element["text:enable-numbering"]).FirstOrDefault(v => v is not null) == "false") place = place.Value with { Item = false };
        var level = place?.Level ?? 0;
        if (how.ShapeLetters is { } ofLetters) letters.AddRange(ofLetters(level));
        if (how.ShapeParagraphs is { } ofParagraphs) groups.AddRange(ofParagraphs(level));
        var properties = Paragraph("a:pPr", groups, place, "", how.HasBullets && place is null, how.Indents?.Invoke(level));
        if (how.Known is { } known) properties = known.Paragraph(level, properties);
        // the level is never known
        if (level > 0 && !properties.Contains(" lvl=", StringComparison.Ordinal)) properties = properties.Length == 0 ? $"<a:pPr lvl=\"{level}\"/>" : properties.Insert(6, $" lvl=\"{level}\"");
        var under = how.Known?.Size(level) ?? how.Size(level);
        var size = SizeOf(letters, under) ?? under;
        var runs = new Runs(this, how, size, level);
        runs.Read(p, letters, "", 0);
        return $"<a:p>{properties}{runs.Finish(letters)}</a:p>";
    }

    /// <summary>The runs of one paragraph.</summary>
    private sealed class Runs(OdfShapeText owner, Setting how, double size, int level)
    {
        private readonly StringBuilder _sb = new();
        private readonly StringBuilder _text = new();
        private string _look = "";
        private bool _blank = true;
        private bool _any;

        private void Put(string text, string look)
        {
            if (text.Length == 0) return;
            if (look != _look) Flush();
            _look = look;
            _text.Append(text);
        }

        private void Flush()
        {
            if (_text.Length == 0) return;
            _sb.Append("<a:r>").Append(_look).Append("<a:t>").Append(XmlText.Content(Clean(_text.ToString()))).Append("</a:t></a:r>");
            _text.Clear();
            _any = true;
        }

        private static string Clean(string s) => s.Any(c => c < ' ' && c != '\t') ? string.Concat(s.Where(c => c is >= ' ' or '\t')) : s;

        private string Look(List<XElem> letters, string link)
        {
            var look = owner.Letters("a:rPr", letters, size, how.LetterLook, link);
            if (how.Known is { } known) look = known.Letters(level, look) is { Length: > 0 } rest ? rest : "<a:rPr/>";
            return look == "<a:rPr/>" ? how.Language.Length == 0 ? "" : $"<a:rPr lang=\"{how.Language}\"/>" : how.Language.Length > 0 && !look.StartsWith("<a:rPr lang=", StringComparison.Ordinal) ? $"<a:rPr lang=\"{how.Language}\"{look[6..]}" : look;
        }

        public void Read(XElem e, List<XElem> letters, string link, int depth)
        {
            if (depth > 60) return;
            var look = Look(letters, link);
            foreach (var n in owner.Nodes(e, how.Scope))
            {
                if (n.Text is not null)
                {
                    var t = OdfXml.Collapse(n.Text, _blank);
                    Put(t, look);
                    if (t.Length > 0) _blank = t[^1] == ' ';
                    continue;
                }
                var c = n.Element!;
                switch (c.Name)
                {
                    case "text:s":
                        Put(new string(' ', Math.Clamp(c.Int("text:c") ?? 1, 0, 4096)), look);
                        _blank = false;
                        break;
                    case "text:tab": Put("\t", look); _blank = false; break;
                    case "text:line-break":
                        Flush();
                        _sb.Append("<a:br>").Append(look).Append("</a:br>");
                        _any = true;
                        _blank = false;
                        break;
                    case "text:span": Read(c, [.. owner.LettersOf(owner.All.Find("text", c["text:style-name"], how.Scope)), .. letters], link, depth + 1); break;
                    case "text:a": Read(c, [.. owner.LettersOf(owner.All.Find("text", c["text:style-name"], how.Scope)), .. letters], c["xlink:href"] is { Length: > 0 } to ? owner.Link?.Invoke(to) ?? "" : link, depth + 1); break;
                    case "text:page-number":
                        Special("slidenum", c.Text.Length > 0 ? c.Text : "‹#›", look);
                        break;
                    case "text:date" or "text:time" when c.Bool("text:fixed") != true:
                        Special(DateField(c), owner.Nodes(c, how.Scope).Aggregate("", static (s, x) => s + x.Text), look);
                        break;
                    case "office:annotation" or "office:annotation-end" or "text:note" or "text:bookmark" or "text:bookmark-start" or "text:bookmark-end" or "text:soft-page-break" or "text:tracked-changes" or "office:event-listeners": break;
                    default:
                        if (OdfShapes.IsShape(c))
                        {
                            if (owner.Inside?.Invoke(c, SizeOf(letters, size) ?? size) is not { Length: > 0 } beside) break;
                            Flush();
                            _sb.Append(beside);
                            (_any, _blank) = (true, false);
                        }
                        else if (owner.Field?.Invoke(c) is { } shown)
                        {
                            // "type|text" makes a field
                            var bar = shown.IndexOf('|');
                            if (bar > 0) Special(shown[..bar], shown[(bar + 1)..], look);
                            else Put(shown.TrimStart('|'), look);
                            _blank = false;
                        }
                        else Read(c, letters, link, depth + 1);
                        break;
                }
            }
        }

        private void Special(string type, string shown, string look)
        {
            Flush();
            _sb.Append($"<a:fld id=\"{FieldId(type)}\" type=\"{type}\">{look}<a:t>{XmlText.Content(shown)}</a:t></a:fld>");
            _any = true;
            _blank = false;
        }

        private string DateField(XElem c)
        {
            var format = owner.All.FindData(c["style:data-style-name"], how.Scope);
            if (c.Name == "text:time") return format?.Child("number:am-pm") is not null ? format.Child("number:seconds") is null ? "datetime12" : "datetime13" : format?.Child("number:seconds") is null ? "datetime10" : "datetime11";
            return OdfDateFields.TypeOf(format);
        }

        public string Finish(List<XElem> letters)
        {
            Flush();
            // an empty paragraph is as high as its letters would be
            if (_any) return _sb.ToString();
            var end = owner.Letters("a:endParaRPr", letters, size, how.LetterLook);
            if (how.Known is { } known) end = known.Letters(level, end);
            return end == "<a:endParaRPr/>" ? "" : end;
        }
    }

    /// <summary>The same kind of field has the same id wherever it stands.</summary>
    public static string FieldId(string type) => new Guid(System.Security.Cryptography.MD5.HashData(Encoding.UTF8.GetBytes(type))).ToString("B").ToUpperInvariant();

    private OdfStyles All => styles;

    private IEnumerable<OdfNode> Nodes(XElem e, OdfScope scope) => (scope == OdfScope.Styles ? document.StylesPart : document.Content).Nodes(e);
}

/// <summary>Date fields of slides: PowerPoint has thirteen fixed forms, OpenDocument a format of its own for each.</summary>
public static class OdfDateFields
{
    /// <summary>The form nearest to a number:date-style.</summary>
    public static string TypeOf(XElem? format)
    {
        if (format is null) return "datetime1";
        var month = format.Child("number:month");
        var time = format.Child("number:hours") is not null;
        if (time) return format.Child("number:seconds") is null ? "datetime8" : "datetime9";
        if (format.Child("number:day-of-week") is not null) return "datetime2";
        if (month?.Bool("number:textual") != true) return "datetime1";
        var full = month["number:style"] == "long";
        if (format.Child("number:day") is null) return full ? "datetime6" : "datetime7";
        return full ? format.Children.Take(2).Any(c => c.Name == "number:month") ? "datetime4" : "datetime3" : "datetime5";
    }

    /// <summary>The format code of a form, in the English letters of Excel.</summary>
    public static string CodeOf(string type) => type switch
    {
        "datetime2" => "dddd, d mmmm yyyy", "datetime3" => "d mmmm yyyy", "datetime4" => "mmmm d, yyyy", "datetime5" => "d-mmm-yy", "datetime6" => "mmmm yy", "datetime7" => "mmm-yy", "datetime8" => "dd.mm.yyyy hh:mm", "datetime9" => "dd.mm.yyyy hh:mm:ss",
        "datetime10" => "hh:mm", "datetime11" => "hh:mm:ss", "datetime12" => "h:mm AM/PM", "datetime13" => "h:mm:ss AM/PM", _ => "dd.mm.yyyy",
    };
}
