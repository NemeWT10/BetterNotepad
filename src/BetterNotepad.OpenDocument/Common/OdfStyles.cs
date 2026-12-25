using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Automatic styles have a name only in their own part: "P1" in content.xml is another style than "P1" in styles.xml, which headers and
/// master pages use.
/// </summary>
public enum OdfScope : byte { Content, Styles }

/// <summary>A style:style (or style:default-style) as it stands in the file.</summary>
public sealed class OdfStyle
{
    public required string Name { get; init; }

    /// <summary>"paragraph", "text", "table-cell", "graphic", "presentation"…</summary>
    public required string Family { get; init; }

    public required XElem Element { get; init; }

    /// <summary>Made by the program for one place, not listed among the styles.</summary>
    public bool Automatic { get; init; }

    public OdfScope Scope { get; init; }

    public string DisplayName => Element["style:display-name"] ?? Decode(Name);
    public string? Parent => Element["style:parent-style-name"] is { Length: > 0 } p ? p : null;
    public string? Next => Element["style:next-style-name"] is { Length: > 0 } p ? p : null;
    public string? MasterPage => Element["style:master-page-name"];
    public string? DataStyle => Element["style:data-style-name"];

    /// <summary>The list style of a paragraph style; "" switches an inherited one off, null = not said.</summary>
    public string? ListStyle => Element["style:list-style-name"];

    /// <summary>"Heading_20_1" → "Heading 1": characters a name cannot have are written as _hex_.</summary>
    public static string Decode(string name)
    {
        if (!name.Contains('_')) return name;
        return System.Text.RegularExpressions.Regex.Replace(name, "_([0-9a-fA-F]{1,4})_", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
    }

    /// <summary>"Heading 1" → "Heading_20_1".</summary>
    public static string Encode(string name)
    {
        var sb = new System.Text.StringBuilder(name.Length + 8);
        for (var i = 0; i < name.Length; i++)
        {
            var c = name[i];
            if (char.IsLetter(c) || i > 0 && (char.IsAsciiDigit(c) || c is '-' or '.')) sb.Append(c);
            else sb.Append('_').Append(((int)c).ToString("x")).Append('_');
        }
        return sb.Length == 0 ? "_" : sb.ToString();
    }
}

/// <summary>A font named in office:font-face-decls: styles refer to its name, the family is what the font is called.</summary>
public sealed record OdfFont(string Name, string Family, string? Generic, string? Pitch, string? Charset);

/// <summary>One level of a list or of the headings.</summary>
public sealed class OdfListLevel
{
    /// <summary>1 to 10.</summary>
    public required int Level { get; init; }

    public required XElem Element { get; init; }

    public bool IsBullet => Element.Name == "text:list-level-style-bullet";
    public bool IsPicture => Element.Name == "text:list-level-style-image";
    public string BulletChar => Element["text:bullet-char"] is { Length: > 0 } c ? c : "•";

    /// <summary>"1", "a", "A", "i", "I", "" (no number) or a sample of a script.</summary>
    public string NumFormat => Element["style:num-format"] ?? "";
    public bool LetterSync => Element.Bool("style:num-letter-sync") ?? false;
    public string Prefix => Element["style:num-prefix"] ?? "";
    public string Suffix => Element["style:num-suffix"] ?? "";

    /// <summary>LibreOffice's own form of prefix, numbers and suffix: "%1%.%2%)"; null when the file has none.</summary>
    public string? ListFormat => Element["loext:num-list-format"] ?? Element["style:num-list-format"];

    public int DisplayLevels => Math.Clamp(Element.Int("text:display-levels") ?? 1, 1, Level);
    public int Start => Math.Max(0, Element.Int("text:start-value") ?? 1);

    /// <summary>The character style of the number.</summary>
    public string? TextStyle => Element["text:style-name"];

    private XElem? Props => Element.Child("style:list-level-properties");
    private XElem? Label => Props?["text:list-level-position-and-space-mode"] == "label-alignment" ? Props.Child("style:list-level-label-alignment") : null;

    /// <summary>The indents belong to the paragraph and are given here for those that set none (since ODF 1.2); else the older way of counting.</summary>
    public bool IsLabelAlignment => Label is not null;

    /// <summary>Where the text starts, in points from the margin.</summary>
    public double IndentLeft => Label is { } l ? OdfUnits.Points(l["fo:margin-left"]) ?? 0 : SpaceBefore + MinLabelWidth;

    /// <summary>The first line from there; negative = the number hangs out.</summary>
    public double IndentFirst => Label is { } l ? OdfUnits.Points(l["fo:text-indent"]) ?? 0 : -MinLabelWidth;

    /// <summary>"listtab", "space", "nothing", "newline".</summary>
    public string FollowedBy => Label is { } l ? l["text:label-followed-by"] ?? "listtab" : MinLabelWidth == 0 && MinLabelDistance == 0 ? "nothing" : "listtab";

    public double? TabStop => Label is { } l ? OdfUnits.Points(l["text:list-tab-stop-position"]) : null;

    /// <summary>"left"/"start", "end"/"right", "center".</summary>
    public string Align => Props?["fo:text-align"] ?? "start";

    public double SpaceBefore => OdfUnits.Points(Props?["text:space-before"]) ?? 0;
    public double MinLabelWidth => OdfUnits.Points(Props?["text:min-label-width"]) ?? 0;
    public double MinLabelDistance => OdfUnits.Points(Props?["text:min-label-distance"]) ?? 0;
}

/// <summary>A text:list-style, or text:outline-style for the headings.</summary>
public sealed class OdfListStyle
{
    public required string Name { get; init; }
    public required XElem Element { get; init; }
    public bool Automatic { get; init; }
    public OdfScope Scope { get; init; }

    /// <summary>By number (1 to 10); null where the style says nothing.</summary>
    public OdfListLevel?[] Levels { get; } = new OdfListLevel?[11];

    public string DisplayName => Element["style:display-name"] ?? OdfStyle.Decode(Name);

    /// <summary>All levels count on through one another.</summary>
    public bool Consecutive => Element.Bool("text:consecutive-numbering") ?? false;
}

/// <summary>style:page-layout: paper, margins, columns, room for header and footer.</summary>
public sealed class OdfPageLayout
{
    public required string Name { get; init; }
    public required XElem Element { get; init; }

    /// <summary>"all", "left", "right", "mirrored".</summary>
    public string Usage => Element["style:page-usage"] ?? "all";

    public XElem? Props => Element.Child("style:page-layout-properties");
    public XElem? HeaderProps => Element.Path("style:header-style", "style:header-footer-properties");
    public XElem? FooterProps => Element.Path("style:footer-style", "style:header-footer-properties");

    public double? Length(string attribute) => OdfUnits.Points(Props?[attribute]);

    /// <summary>A margin or padding: the one of the side, else the one for all.</summary>
    public static double Side(XElem? props, string what, string side) => OdfUnits.Points(props?[$"{what}-{side}"]) ?? OdfUnits.Points(props?[what]) ?? 0;
}

/// <summary>style:master-page: a page layout with what stands on every page.</summary>
public sealed class OdfMasterPage
{
    public required string Name { get; init; }
    public required XElem Element { get; init; }

    public string DisplayName => Element["style:display-name"] ?? OdfStyle.Decode(Name);
    public string? LayoutName => Element["style:page-layout-name"];

    /// <summary>The master page of the page after this one.</summary>
    public string? Next => Element["style:next-style-name"] is { Length: > 0 } n && n != Name ? n : null;

    /// <summary>"header", "footer", "header-left", "footer-first"…; null when missing or switched off.</summary>
    public XElem? Text(string which)
    {
        var e = Element.Child("style:" + which) ?? Element.Child("loext:" + which);
        return e is null || e.Bool("style:display") == false ? null : e;
    }

    /// <summary>The page says that this header is not shown (which is not the same as saying nothing).</summary>
    public bool IsOff(string which) => (Element.Child("style:" + which) ?? Element.Child("loext:" + which))?.Bool("style:display") == false;
}

/// <summary>All styles of a document, looked up by name and with what they inherit.</summary>
public sealed class OdfStyles
{
    private readonly Dictionary<(string Family, string Name), OdfStyle> _common = [], _content = [], _styles = [];
    private readonly Dictionary<string, OdfStyle> _defaults = new(StringComparer.Ordinal);
    private readonly Dictionary<string, OdfListStyle> _lists = new(StringComparer.Ordinal), _contentLists = new(StringComparer.Ordinal), _stylesLists = new(StringComparer.Ordinal);
    private readonly Dictionary<string, XElem> _data = new(StringComparer.Ordinal), _contentData = new(StringComparer.Ordinal), _stylesData = new(StringComparer.Ordinal);
    private readonly Dictionary<(string Element, string Name), XElem> _fills = [];
    private readonly Dictionary<string, OdfFont> _fonts = new(StringComparer.Ordinal);
    private readonly Dictionary<string, OdfPageLayout> _layouts = new(StringComparer.Ordinal);
    private readonly List<OdfMasterPage> _masters = [];

    public OdfStyles(OdfDocument document)
    {
        Document = document;
        foreach (var root in new[] { document.StylesRoot, document.ContentRoot })
            foreach (var f in root.Child("office:font-face-decls")?.ChildrenNamed("style:font-face") ?? [])
                if (f["style:name"] is { } name) _fonts[name] = new OdfFont(name, Family(f["svg:font-family"]) ?? name, f["style:font-family-generic"], f["style:font-pitch"], f["style:font-charset"]);
        Read(document.StylesRoot.Child("office:styles"), _common, _lists, _data, false, OdfScope.Styles);
        Read(document.StylesRoot.Child("office:automatic-styles"), _styles, _stylesLists, _stylesData, true, OdfScope.Styles);
        Read(document.ContentRoot.Child("office:automatic-styles"), _content, _contentLists, _contentData, true, OdfScope.Content);
        foreach (var m in document.StylesRoot.Child("office:master-styles")?.ChildrenNamed("style:master-page") ?? [])
            if (m["style:name"] is { } name) _masters.Add(new OdfMasterPage { Name = name, Element = m });
    }

    public OdfDocument Document { get; }

    private void Read(XElem? from, Dictionary<(string, string), OdfStyle> styles, Dictionary<string, OdfListStyle> lists, Dictionary<string, XElem> data, bool automatic, OdfScope scope)
    {
        foreach (var e in from?.Children ?? [])
        {
            var name = e["style:name"];
            switch (e.Name)
            {
                case "style:style" when name is not null && e["style:family"] is { } family:
                    styles[(family, name)] = new OdfStyle { Name = name, Family = family, Element = e, Automatic = automatic, Scope = scope };
                    break;
                case "style:default-style" when e["style:family"] is { } family:
                    _defaults[family] = new OdfStyle { Name = "", Family = family, Element = e, Scope = scope };
                    break;
                case "text:list-style" when name is not null: lists[name] = List(name, e, automatic, scope); break;
                case "text:outline-style": Outline = List(name ?? "Outline", e, automatic, scope); break;
                case "style:page-layout" when name is not null: _layouts[name] = new OdfPageLayout { Name = name, Element = e }; break;
                case "text:notes-configuration" when e["text:note-class"] is { } which: NotesConfiguration[which] = e; break;
                case "text:linenumbering-configuration": LineNumbering = e; break;
                default:
                    if (e.Prefix == "number" && name is not null) data[name] = e;
                    else if (e["draw:name"] is { } fill) _fills[(e.Name, fill)] = e;
                    break;
            }
        }
    }

    private static OdfListStyle List(string name, XElem e, bool automatic, OdfScope scope)
    {
        var list = new OdfListStyle { Name = name, Element = e, Automatic = automatic, Scope = scope };
        foreach (var l in e.Children)
            if (l.Int("text:level") is >= 1 and <= 10 and var n) list.Levels[n] = new OdfListLevel { Level = n, Element = l };
        return list;
    }

    /// <summary>"'Times New Roman'" → "Times New Roman"; of several names the first.</summary>
    public static string? Family(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();
        if (s[0] is '\'' or '"' && s.IndexOf(s[0], 1) is > 1 and var end) return s[1..end];
        return s.Split(',')[0].Trim();
    }

    // ───────────── looking up ─────────────

    /// <summary>A style by the name a document uses in the given part: its automatic styles first, then the named ones.</summary>
    public OdfStyle? Find(string family, string? name, OdfScope scope = OdfScope.Content)
    {
        if (string.IsNullOrEmpty(name)) return null;
        return (scope == OdfScope.Content ? _content : _styles).GetValueOrDefault((family, name)) ?? _common.GetValueOrDefault((family, name));
    }

    /// <summary>The named styles of a family in the order of the file.</summary>
    public IEnumerable<OdfStyle> Named(string family) => _common.Values.Where(s => s.Family == family);

    /// <summary>What everything of a family starts from.</summary>
    public OdfStyle? Default(string family) => _defaults.GetValueOrDefault(family);

    public OdfListStyle? FindList(string? name, OdfScope scope = OdfScope.Content) =>
        string.IsNullOrEmpty(name) ? null : (scope == OdfScope.Content ? _contentLists : _stylesLists).GetValueOrDefault(name) ?? _lists.GetValueOrDefault(name);

    public IEnumerable<OdfListStyle> NamedLists => _lists.Values;

    /// <summary>The numbers of the headings.</summary>
    public OdfListStyle? Outline { get; private set; }

    /// <summary>A number, date, currency… style.</summary>
    public XElem? FindData(string? name, OdfScope scope = OdfScope.Content) =>
        string.IsNullOrEmpty(name) ? null : (scope == OdfScope.Content ? _contentData : _stylesData).GetValueOrDefault(name) ?? _data.GetValueOrDefault(name);

    /// <summary>A named fill or line: element "draw:gradient", "draw:hatch", "draw:fill-image", "draw:opacity", "draw:marker", "draw:stroke-dash".</summary>
    public XElem? FindFill(string element, string? name) => string.IsNullOrEmpty(name) ? null : _fills.GetValueOrDefault((element, name));

    /// <summary>The real name of a font a style names.</summary>
    public OdfFont? FindFont(string? name) => string.IsNullOrEmpty(name) ? null : _fonts.GetValueOrDefault(name);

    public IEnumerable<OdfFont> Fonts => _fonts.Values;

    public IReadOnlyList<OdfMasterPage> MasterPages => _masters;

    public OdfMasterPage? FindMaster(string? name) => _masters.Find(m => m.Name == name);

    public OdfPageLayout? FindLayout(string? name) => string.IsNullOrEmpty(name) ? null : _layouts.GetValueOrDefault(name);

    /// <summary>"footnote" and "endnote" → text:notes-configuration.</summary>
    public Dictionary<string, XElem> NotesConfiguration { get; } = new(StringComparer.Ordinal);

    public XElem? LineNumbering { get; private set; }

    // ───────────── inheriting ─────────────

    /// <summary>The style, its parent, the parent's parent…; then, if wished, the default of the family.</summary>
    public IEnumerable<OdfStyle> Chain(OdfStyle? style, bool withDefault = true)
    {
        var family = style?.Family;
        var steps = 0;
        for (var s = style; s is not null && steps < 64; s = s.Parent is { } p && p != s.Name | s.Automatic ? _common.GetValueOrDefault((s.Family, p)) : null, steps++) yield return s;
        if (withDefault && family is not null && Default(family) is { } d) yield return d;
    }

    /// <summary>The nearest named style: the style itself, or the parent of an automatic one.</summary>
    public OdfStyle? NamedOf(OdfStyle? style) => style is { Automatic: true } ? _common.GetValueOrDefault((style.Family, style.Parent ?? "")) : style;

    /// <summary>An attribute of "style:text-properties", "style:paragraph-properties"… with inheritance; null when nobody says anything.</summary>
    public string? Get(OdfStyle? style, string group, string attribute, bool withDefault = true)
    {
        foreach (var s in Chain(style, withDefault))
            if (s.Element.Child(group)?[attribute] is { } v) return v;
        return null;
    }

    /// <summary>The same for one side of a border, margin or padding: "fo:border" with "left" looks for fo:border-left, then fo:border, level by level.</summary>
    public string? GetSide(OdfStyle? style, string group, string what, string side, bool withDefault = true)
    {
        foreach (var s in Chain(style, withDefault))
            if (s.Element.Child(group) is { } g && (g[$"{what}-{side}"] ?? g[what]) is { } v) return v;
        return null;
    }

    /// <summary>A child of the properties (tab stops, columns, drop cap, background picture): the nearest one counts as a whole.</summary>
    public XElem? GetChild(OdfStyle? style, string group, string child, bool withDefault = true)
    {
        foreach (var s in Chain(style, withDefault))
            if (s.Element.Path(group, child) is { } c) return c;
        return null;
    }

    /// <summary>The size of letters in points: a percentage counts from the style below.</summary>
    public double? FontSize(OdfStyle? style, string attribute = "fo:font-size")
    {
        double factor = 1;
        foreach (var s in Chain(style))
        {
            if (s.Element.Child("style:text-properties")?[attribute] is not { } v) continue;
            if (OdfUnits.Points(v) is { } points) return points * factor;
            factor *= OdfUnits.Percent(v) ?? 1;
        }
        return factor == 1 ? null : 12 * factor;
    }
}
