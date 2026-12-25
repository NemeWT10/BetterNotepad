using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    private const string TextGroup = "style:text-properties", ParaGroup = "style:paragraph-properties";

    private readonly Dictionary<(string Family, string Name), (string Id, string Name)> _styleIds = [];
    private readonly HashSet<string> _takenIds = new(StringComparer.OrdinalIgnoreCase), _takenNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(OdfScope, string, string), WordProps> _runProps = [], _paraProps = [];
    private readonly HashSet<string> _extraStyles = new(StringComparer.Ordinal);
    private bool _hyphenates;

    /// <summary>Gives every named style its id and name in Word before anything refers to one.</summary>
    private void ReadStyleIds()
    {
        // recognized names first: another style of that name makes way
        foreach (var family in new[] { "paragraph", "text" })
            foreach (var s in _styles.Named(family))
                if (OdtNames.Known(s.DisplayName, family == "text") is { } known && _takenNames.Add(known.Name)) _styleIds[(family, s.Name)] = (Unique(known.Id, _takenIds), known.Name);
        // a heading by its level when nothing in the name tells
        foreach (var s in _styles.Named("paragraph"))
            if (!_styleIds.ContainsKey(("paragraph", s.Name)) && s.Element.Int("style:default-outline-level") is >= 1 and <= 9 and var level && s.DisplayName.EndsWith(N(level), StringComparison.Ordinal) && _takenNames.Add($"heading {level}"))
                _styleIds[("paragraph", s.Name)] = (Unique($"Heading{level}", _takenIds), $"heading {level}");
        foreach (var family in new[] { "paragraph", "text" })
            foreach (var s in _styles.Named(family))
            {
                if (_styleIds.ContainsKey((family, s.Name))) continue;
                var name = Unique(s.DisplayName, _takenNames);
                _styleIds[(family, s.Name)] = (Unique(OdtNames.MakeId(name), _takenIds), name);
            }
        _hyphenates = _document.StylesRoot.Descendants().Concat(_document.ContentRoot.Child("office:automatic-styles")?.Descendants() ?? []).Any(e => e.Name == TextGroup && e["fo:hyphenate"] == "true");
    }

    /// <summary>The name itself, or with the first number that makes it a new one.</summary>
    private static string Unique(string wished, HashSet<string> taken)
    {
        var name = wished;
        for (var i = 2; !taken.Add(name); i++) name = wished + (wished.Contains(' ') ? " " : "") + N(i);
        return name;
    }

    /// <summary>The id of a style, null for one the file does not have. The default ones of Word give null as well.</summary>
    private string? StyleId(string family, string? name) => name is not null && _styleIds.TryGetValue((family, name), out var s) && s.Name is not ("Normal" or "Default Paragraph Font") ? s.Id : null;

    /// <summary>A usual style of Word (a footnote number, a link): the one of the file, or one that is added.</summary>
    private string UsualStyle(string name, string id)
    {
        foreach (var s in _styleIds.Values)
            if (s.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) return s.Id;
        _extraStyles.Add(name);
        return id;
    }

    private string StylesXml()
    {
        var defaults = _styles.Default("paragraph")?.Element;
        var run = _props.Text(defaults?.Child(TextGroup));
        if (run.Get("rFonts", "ascii") is null)
        {
            foreach (var a in new[] { "ascii", "hAnsi" }) run.Set("rFonts", a, "Times New Roman");
        }
        if (!run.Has("sz")) run.Val("sz", 24);
        foreach (var off in new[] { "b", "i", "bCs", "iCs", "caps", "smallCaps", "strike", "outline", "emboss", "imprint", "shadow", "highlight", "shd", "u", "vertAlign", "position", "spacing", "w", "vanish" })
            if (run.Get(off, "val") is "0" or "none" or "baseline" or "100" or "clear") run.Remove(off);
        var para = _props.Para(defaults?.Child(ParaGroup), false, 0);
        Hyphenation(para, defaults?.Child(TextGroup), isDefault: true);
        // Word keeps two lines together unless told otherwise, OpenDocument none
        if (!para.Has("widowControl")) para.OnOff("widowControl", false);
        foreach (var off in new[] { "keepNext", "keepLines", "pageBreakBefore", "bidi", "contextualSpacing", "suppressLineNumbers", "snapToGrid", "shd", "pBdr", "jc", "ind", "textAlignment", "tabs" })
            if (para.Get(off, "val") is "0" or "clear" or "left" or "auto" or "1" || off is "pBdr" or "tabs" or "ind") para.Remove(off);

        var sb = new StringBuilder($"<w:styles {Names}><w:docDefaults><w:rPrDefault>{run.Element("rPr")}</w:rPrDefault><w:pPrDefault>{para.Element("pPr")}</w:pPrDefault></w:docDefaults>");
        if (!_styleIds.Values.Any(s => s.Name == "Normal")) sb.Append("<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>");
        sb.Append($"<w:style w:type=\"character\" w:default=\"1\" w:styleId=\"{A(_styleIds.Values.FirstOrDefault(s => s.Name == "Default Paragraph Font").Id ?? "DefaultParagraphFont")}\"><w:name w:val=\"Default Paragraph Font\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>");
        sb.Append("<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/>"
            + "<w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>"
            + "<w:style w:type=\"numbering\" w:default=\"1\" w:styleId=\"NoList\"><w:name w:val=\"No List\"/><w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>");
        foreach (var s in _styles.Named("paragraph")) sb.Append(ParagraphStyle(s));
        foreach (var s in _styles.Named("text")) sb.Append(CharacterStyle(s));
        sb.Append(ListStylesXml());
        foreach (var name in _extraStyles)
            sb.Append(name switch
            {
                "footnote reference" or "endnote reference" => $"<w:style w:type=\"character\" w:styleId=\"{(name[0] == 'f' ? "FootnoteReference" : "EndnoteReference")}\"><w:name w:val=\"{name}\"/><w:uiPriority w:val=\"99\"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr></w:style>",
                "annotation reference" => "<w:style w:type=\"character\" w:styleId=\"CommentReference\"><w:name w:val=\"annotation reference\"/><w:uiPriority w:val=\"99\"/><w:unhideWhenUsed/><w:rPr><w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/></w:rPr></w:style>",
                _ => "",
            });
        return sb.Append("</w:styles>").ToString();
    }

    private string ParagraphStyle(OdfStyle s)
    {
        var (id, name) = _styleIds[("paragraph", s.Name)];
        var sb = new StringBuilder($"<w:style w:type=\"paragraph\"{(name == "Normal" ? " w:default=\"1\"" : "")}{(OdtNames.Known(name, false) is null ? " w:customStyle=\"1\"" : "")} w:styleId=\"{A(id)}\"><w:name w:val=\"{A(name)}\"/>");
        var parent = s.Parent is { } p && _styleIds.TryGetValue(("paragraph", p), out var up) && up.Id != id ? up.Id : null;
        if (parent is not null) sb.Append($"<w:basedOn w:val=\"{A(parent)}\"/>");
        if (s.Next is { } n && _styleIds.TryGetValue(("paragraph", n), out var next) && next.Id != id) sb.Append($"<w:next w:val=\"{A(next.Id)}\"/>");
        sb.Append("<w:qFormat/>");
        var para = ParaOf(s).Copy();
        if (s.Element.Int("style:default-outline-level") is >= 1 and <= 9 and var level) para.Val("outlineLvl", level - 1);
        if (StyleNumbering(s) is { } numbering) para.Raw("numPr", numbering);
        sb.Append(para.Element("pPr")).Append(RunOf(s).Element("rPr"));
        return sb.Append("</w:style>").ToString();
    }

    private string CharacterStyle(OdfStyle s)
    {
        var (id, name) = _styleIds[("text", s.Name)];
        if (name == "Default Paragraph Font") return "";
        var sb = new StringBuilder($"<w:style w:type=\"character\"{(OdtNames.Known(name, true) is null ? " w:customStyle=\"1\"" : "")} w:styleId=\"{A(id)}\"><w:name w:val=\"{A(name)}\"/>");
        if (StyleId("text", s.Parent) is { } parent && parent != id) sb.Append($"<w:basedOn w:val=\"{A(parent)}\"/>");
        sb.Append(name.EndsWith(" reference", StringComparison.Ordinal) ? "<w:uiPriority w:val=\"99\"/><w:unhideWhenUsed/>" : "<w:qFormat/>").Append(RunOf(s).Element("rPr"));
        return sb.Append("</w:style>").ToString();
    }

    // ───────────── formatting of a style itself ─────────────

    /// <summary>What a paragraph or text style itself says about letters (kept: thousands of paragraphs share a few styles).</summary>
    /// <param name="around">The size of the letters around, when that is known: percentages count from it.</param>
    private WordProps RunOf(OdfStyle s, double? around = null)
    {
        var e = s.Element.Child(TextGroup);
        if (around is not null && (e?["style:text-position"] is null && e?["fo:font-size"]?.EndsWith('%') != true)) around = null;
        var key = (s.Scope, s.Family + (s.Automatic ? "" : "!") + around, s.Name);
        if (_runProps.TryGetValue(key, out var p)) return p;
        var below = s.Parent is { } parent && _styles.Find(s.Family, parent, s.Scope) is { } up && up != s ? _styles.FontSize(up) : _styles.FontSize(_styles.Default(s.Family));
        return _runProps[key] = _props.Text(e, around ?? below ?? _styles.FontSize(_styles.Default("paragraph")) ?? 12);
    }

    /// <summary>What a paragraph style itself says about paragraphs.</summary>
    private WordProps ParaOf(OdfStyle s)
    {
        var key = (s.Scope, s.Automatic ? "a" : "n", s.Name);
        if (_paraProps.TryGetValue(key, out var p)) return p;
        var e = s.Element.Child(ParaGroup);
        var rightToLeft = _styles.Get(s, ParaGroup, "style:writing-mode")?.StartsWith("rl", StringComparison.Ordinal) ?? false;
        p = _props.Para(e, rightToLeft, TabsFrom(s), _styles.FontSize(s) ?? 12, which => InheritedMargin(s, which));
        Room(p, s, rightToLeft);
        // a style's own tab stops take the place of those below; in Word both count unless the old ones are cleared
        if (e?.Child("style:tab-stops") is { } own && s.Parent is { } parent && _styles.Find("paragraph", parent, s.Scope) is { } below && below != s) ClearTabs(p, own, s, below);
        Hyphenation(p, s.Element.Child(TextGroup), isDefault: false);
        return _paraProps[key] = p;
    }

    /// <summary>
    /// A border stands between the indent and the text in OpenDocument, outside of the indent in Word: the text stays where it is. (Word itself writes its
    /// own way into an .odt.)
    /// </summary>
    private void Room(WordProps p, OdfStyle s, bool rightToLeft)
    {
        if (_fromWord || s.Element.Child(ParaGroup) is not { } own) return;
        foreach (var side in new[] { "left", "right" })
        {
            bool Says(string name) => own[$"{name}-{side}"] is not null || own[name] is not null;
            if (!Says("fo:margin") && !Says("fo:border") && !Says("fo:padding")) continue;
            var border = BorderWidth(_styles.GetSide(s, ParaGroup, "fo:border", side));
            var room = border <= 0 ? 0 : border + (OdfUnits.Points(_styles.GetSide(s, ParaGroup, "fo:padding", side)) ?? 0);
            if (room <= 0 && !Says("fo:border")) continue;
            var margin = OdfUnits.Points(_styles.GetSide(s, ParaGroup, "fo:margin", side)) ?? 0;
            if (room <= 0 && margin == 0 && p.Get("ind", (side == "left") != rightToLeft ? "left" : "right") is null) continue;
            p.Set("ind", (side == "left") != rightToLeft ? "left" : "right", (long)Math.Round((margin + room) * 20));
        }
    }

    private int TabsFrom(OdfStyle s)
    {
        if (!_tabsFromIndent) return 0;
        var side = _styles.Get(s, ParaGroup, "style:writing-mode")?.StartsWith("rl", StringComparison.Ordinal) == true ? "right" : "left";
        return OdfUnits.Twips(_styles.GetSide(s, ParaGroup, "fo:margin", side)) ?? 0;
    }

    private int? InheritedMargin(OdfStyle s, string which)
    {
        if (s.Parent is not { } parent || _styles.Find("paragraph", parent, s.Scope) is not { } below || below == s) return null;
        return OdfUnits.Twips(which == "first" ? _styles.Get(below, ParaGroup, "fo:text-indent") : _styles.GetSide(below, ParaGroup, "fo:margin", which));
    }

    private void ClearTabs(WordProps p, XElem own, OdfStyle s, OdfStyle below)
    {
        if (_styles.GetChild(below, ParaGroup, "style:tab-stops") is not { } old) return;
        var from = TabsFrom(s);
        var stay = own.ChildrenNamed("style:tab-stop").Select(t => OdfUnits.Twips(t["style:position"]) + from).ToHashSet();
        var holder = _styles.Chain(below).First(b => b.Element.Path(ParaGroup, "style:tab-stops") == old);
        var clear = string.Concat(old.ChildrenNamed("style:tab-stop").Select(t => OdfUnits.Twips(t["style:position"]) + TabsFrom(holder)).Where(at => at is not null && !stay.Contains(at)).Select(at => $"<w:tab w:val=\"clear\" w:pos=\"{at}\"/>"));
        if (clear.Length == 0) return;
        var tabs = OdtProps.TabsOf(own, from);
        p.Raw("tabs", $"<w:tabs>{clear}{tabs}</w:tabs>");
    }

    /// <summary>OpenDocument divides words where a style allows it, Word everywhere but where a paragraph forbids it.</summary>
    private void Hyphenation(WordProps p, XElem? text, bool isDefault)
    {
        if (!_hyphenates) return;
        if (text?["fo:hyphenate"] is { } hyphenate) p.OnOff("suppressAutoHyphens", hyphenate != "true");
        else if (isDefault) p.OnOff("suppressAutoHyphens", true);
    }
}
