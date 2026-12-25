using System.Globalization;
using System.Text;
using BetterNotepad.Word.Model;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Word.Writing;

/// <summary>
/// Word's built-in styles with the looks of Word 2013–2021, by their (English) names. A new document gets the common ones; the
/// others are added when something needs them (a caption, a footnote, a table of contents).
/// </summary>
public static class BuiltInStyles
{
    private const string Major = "<w:rFonts w:asciiTheme=\"majorHAnsi\" w:eastAsiaTheme=\"majorEastAsia\" w:hAnsiTheme=\"majorHAnsi\" w:cstheme=\"majorBidi\"/>";
    private const string Accent = "<w:color w:val=\"2F5496\" w:themeColor=\"accent1\" w:themeShade=\"BF\"/>", Dark = "<w:color w:val=\"1F3763\" w:themeColor=\"accent1\" w:themeShade=\"7F\"/>",
        Gray = "<w:color w:val=\"272727\" w:themeColor=\"text1\" w:themeTint=\"D8\"/>";
    private const string Tight = "<w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>";

    private readonly record struct Definition(string Id, string Name, string Xml);

    private static readonly Definition[] All = Make().ToArray();
    private static readonly Dictionary<string, Definition> ByName = All.ToDictionary(d => d.Name, StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, Definition> ById = All.ToDictionary(d => d.Id, StringComparer.Ordinal);
    private static readonly Dictionary<string, Style> Read = ReadAll();

    /// <summary>Names of the styles a new document starts with.</summary>
    private static readonly string[] Common =
    [
        "Normal", "heading 1", "heading 2", "heading 3", "heading 4", "heading 5", "heading 6", "heading 7", "heading 8", "heading 9", "Default Paragraph Font", "Normal Table", "No List", "Title",
            "Subtitle",
        "Quote", "List Paragraph", "Intense Emphasis", "Intense Quote", "Strong", "Emphasis", "No Spacing", "Table Grid", "Hyperlink", "caption", "header", "footer", "footnote text",
            "footnote reference", "toc 1", "toc 2",
        "toc 3", "TOC Heading",
    ];

    /// <summary>Every name this app can add.</summary>
    public static IEnumerable<string> Names => All.Select(d => d.Name);

    /// <summary>
    /// The style with a built-in name, added (with what it is based on and linked to) when the sheet lacks it. <paramref name="id"/> is
    /// what paragraphs refer to: files made in other languages have their own ids for the same names.
    /// </summary>
    public static StyleSheet Ensure(StyleSheet sheet, string name, out string id)
    {
        if (ByName.TryGetValue(name, out var d))
        {
            var kind = Read[d.Id].Kind;
            if (sheet.ByName(name, kind) is { } have)
            {
                id = have.Id;
                return sheet;
            }
            var add = new Dictionary<string, Style>(StringComparer.Ordinal);
            id = Add(sheet, d.Id, add);
            return sheet.With(add.Values);
        }
        id = sheet.ByName(name)?.Id ?? name;
        return sheet;
    }

    private static string Add(StyleSheet sheet, string builtInId, Dictionary<string, Style> add)
    {
        var s = Read[builtInId];
        if (sheet.ByName(s.Name, s.Kind) is { } have) return have.Id;
        if (add.Values.FirstOrDefault(a => a.Name == s.Name && a.Kind == s.Kind) is { } added) return added.Id;
        var id = builtInId;
        for (var i = 1; sheet.Get(id) is not null || add.ContainsKey(id); i++) id = builtInId + i.ToString(CultureInfo.InvariantCulture);
        // a place first: styles name each other in circles (heading 1 ↔ its character style)
        add[id] = s with { Id = id, Raw = null, IsDefault = false };
        add[id] = s with
        {
            Id = id, Raw = null, IsDefault = s.IsDefault && !sheet.All.Any(x => x.Kind == s.Kind && x.IsDefault),
            BasedOn = Other(s.BasedOn), Next = Other(s.Next), Link = Other(s.Link),
        };
        return id;

        string? Other(string? other) => other is null || !Read.ContainsKey(other) ? null : Add(sheet, other, add);
    }

    /// <summary>The w:style elements of a new document.</summary>
    internal static string CommonXml()
    {
        var sb = new StringBuilder();
        var done = new HashSet<string>(StringComparer.Ordinal);
        foreach (var n in Common)
            if (done.Add(ByName[n].Id)) sb.Append(ByName[n].Xml);
        // the character styles linked to headings and the like
        foreach (var n in Common)
            if (Read[ByName[n].Id].Link is { } l && ById.TryGetValue(l, out var link) && done.Add(link.Id)) sb.Append(link.Xml);
        return sb.ToString();
    }

    private static Dictionary<string, Style> ReadAll()
    {
        var root = Templates.Root("w:styles", false);
        var xml = root.Insert(root.LastIndexOf("</", StringComparison.Ordinal), string.Concat(All.Select(d => d.Xml)));
        return WordReader.ReadStyles(new PartText(xml), new PropPool(), Numbering.Empty, Office.Drawing.Theme.Default).All.ToDictionary(s => s.Id, StringComparer.Ordinal);
    }

    // ───────────── definitions ─────────────

    private static IEnumerable<Definition> Make()
    {
        yield return Para("Normal", "Normal", null, null, 0, "", "", quick: true, isDefault: true);
        (string Before, string Run)[] headings =
        [
            ("240", Accent + "<w:sz w:val=\"32\"/><w:szCs w:val=\"32\"/>"), ("40", Accent + "<w:sz w:val=\"26\"/><w:szCs w:val=\"26\"/>"), ("40", Dark + "<w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/>"),
            ("40", "<w:i/><w:iCs/>" + Accent), ("40", Accent), ("40", Dark), ("40", "<w:i/><w:iCs/>" + Dark), ("40", Gray + "<w:sz w:val=\"21\"/><w:szCs w:val=\"21\"/>"),
            ("40", "<w:i/><w:iCs/>" + Gray + "<w:sz w:val=\"21\"/><w:szCs w:val=\"21\"/>"),
        ];
        for (var i = 1; i <= 9; i++)
        {
            var (before, run) = headings[i - 1];
            yield return Para($"Heading{i}", $"heading {i}", "Normal", "Normal", 9, $"<w:keepNext/><w:keepLines/><w:spacing w:before=\"{before}\" w:after=\"0\"/><w:outlineLvl w:val=\"{i - 1}\"/>",
                Major + run,
                quick: true, link: $"Heading{i}Char", unhide: i > 1);
            yield return Char($"Heading{i}Char", $"Heading {i} Char", 9, Major + run, $"Heading{i}", custom: true);
        }
        yield return new Definition("DefaultParagraphFont", "Default Paragraph Font",
            "<w:style w:type=\"character\" w:default=\"1\" w:styleId=\"DefaultParagraphFont\"><w:name w:val=\"Default Paragraph Font\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>");
        yield return new Definition("TableNormal", "Normal Table",
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/>"
            + "<w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>");
        yield return new Definition("NoList", "No List",
            "<w:style w:type=\"numbering\" w:default=\"1\" w:styleId=\"NoList\"><w:name w:val=\"No List\"/><w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>");
        const string title = Major + "<w:spacing w:val=\"-10\"/><w:kern w:val=\"28\"/><w:sz w:val=\"56\"/><w:szCs w:val=\"56\"/>";
        yield return Para("Title", "Title", "Normal", "Normal", 10, "<w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:contextualSpacing/>", title, quick: true, link: "TitleChar");
        yield return Char("TitleChar", "Title Char", 10, title, "Title", custom: true);
        const string subtitle = "<w:rFonts w:eastAsiaTheme=\"minorEastAsia\"/><w:color w:val=\"5A5A5A\" w:themeColor=\"text1\" w:themeTint=\"A5\"/><w:spacing w:val=\"15\"/>";
        yield return Para("Subtitle", "Subtitle", "Normal", "Normal", 11, "", subtitle, quick: true, link: "SubtitleChar");
        yield return Char("SubtitleChar", "Subtitle Char", 11, subtitle, "Subtitle", custom: true);
        const string quote = "<w:i/><w:iCs/><w:color w:val=\"404040\" w:themeColor=\"text1\" w:themeTint=\"BF\"/>";
        yield return Para("Quote", "Quote", "Normal", "Normal", 29, "<w:spacing w:before=\"200\"/><w:ind w:left=\"864\" w:right=\"864\"/><w:jc w:val=\"center\"/>", quote, quick: true,
            link: "QuoteChar");
        yield return Char("QuoteChar", "Quote Char", 29, quote, "Quote", custom: true);
        const string intense = "<w:i/><w:iCs/><w:color w:val=\"4472C4\" w:themeColor=\"accent1\"/>";
        yield return Para("IntenseQuote", "Intense Quote", "Normal", "Normal", 30,
            "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"10\" w:color=\"4472C4\" w:themeColor=\"accent1\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"10\" w:color=\"4472C4\" w:themeColor=\"accent1\"/></w:pBdr>"
            + "<w:spacing w:before=\"360\" w:after=\"360\"/><w:ind w:left=\"864\" w:right=\"864\"/><w:jc w:val=\"center\"/>", intense, quick: true, link: "IntenseQuoteChar");
        yield return Char("IntenseQuoteChar", "Intense Quote Char", 30, intense, "IntenseQuote", custom: true);
        yield return Para("ListParagraph", "List Paragraph", "Normal", null, 34, "<w:ind w:left=\"720\"/><w:contextualSpacing/>", "", quick: true);
        yield return Para("NoSpacing", "No Spacing", null, null, 1, Tight, "", quick: true);
        yield return Char("Strong", "Strong", 22, "<w:b/><w:bCs/>", quick: true);
        yield return Char("Emphasis", "Emphasis", 20, "<w:i/><w:iCs/>", quick: true);
        yield return Char("SubtleEmphasis", "Subtle Emphasis", 19, quote, quick: true);
        yield return Char("IntenseEmphasis", "Intense Emphasis", 21, intense, quick: true);
        yield return Char("BookTitle", "Book Title", 33, "<w:b/><w:bCs/><w:i/><w:iCs/><w:spacing w:val=\"5\"/>", quick: true);
        yield return Char("Hyperlink", "Hyperlink", 99, "<w:color w:val=\"0563C1\" w:themeColor=\"hyperlink\"/><w:u w:val=\"single\"/>", unhide: true);
        yield return Char("FollowedHyperlink", "FollowedHyperlink", 99, "<w:color w:val=\"954F72\" w:themeColor=\"followedHyperlink\"/><w:u w:val=\"single\"/>", unhide: true);
        yield return Char("PlaceholderText", "Placeholder Text", 99, "<w:color w:val=\"808080\"/>");
        yield return Char("PageNumber", "page number", 99, "", unhide: true);
        yield return Para("Caption", "caption", "Normal", "Normal", 35, "<w:spacing w:after=\"200\" w:line=\"240\" w:lineRule=\"auto\"/>",
            "<w:i/><w:iCs/><w:color w:val=\"44546A\" w:themeColor=\"text2\"/><w:sz w:val=\"18\"/><w:szCs w:val=\"18\"/>", quick: true, unhide: true);
        foreach (var name in new[] { "Header", "Footer" })
        {
            yield return Para(name, name.ToLowerInvariant(), "Normal", null, 99, "<w:tabs><w:tab w:val=\"center\" w:pos=\"4536\"/><w:tab w:val=\"right\" w:pos=\"9072\"/></w:tabs>" + Tight, "",
                link: name + "Char", unhide: true);
            yield return Char(name + "Char", name + " Char", 99, "", name, custom: true);
        }
        foreach (var note in new[] { "Footnote", "Endnote" })
        {
            const string small = "<w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/>";
            yield return Para(note + "Text", note.ToLowerInvariant() + " text", "Normal", null, 99, Tight, small, link: note + "TextChar", unhide: true, semiHidden: true);
            yield return Char(note + "TextChar", note + " Text Char", 99, small, note + "Text", custom: true);
            yield return Char(note + "Reference", note.ToLowerInvariant() + " reference", 99, "<w:vertAlign w:val=\"superscript\"/>", unhide: true);
        }
        yield return Char("CommentReference", "annotation reference", 99, "<w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/>", unhide: true);
        const string comment = "<w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/>";
        yield return Para("CommentText", "annotation text", "Normal", null, 99, "<w:spacing w:line=\"240\" w:lineRule=\"auto\"/>", comment, link: "CommentTextChar", unhide: true);
        yield return Char("CommentTextChar", "Comment Text Char", 99, comment, "CommentText", custom: true);
        for (var i = 1; i <= 9; i++)
            yield return Para($"TOC{i}", $"toc {i}", "Normal", "Normal", 39, "<w:spacing w:after=\"100\"/>" + (i > 1 ? $"<w:ind w:left=\"{220 * (i - 1)}\"/>" : ""), "", unhide: true,
                autoUpdate: true);
        yield return Para("TOCHeading", "TOC Heading", "Heading1", "Normal", 39, "<w:outlineLvl w:val=\"9\"/>", "", quick: true, unhide: true);
        yield return Para("TableofFigures", "table of figures", "Normal", "Normal", 99, "<w:spacing w:after=\"0\"/>", "", unhide: true);
        yield return new Definition("TableGrid", "Table Grid",
            "<w:style w:type=\"table\" w:styleId=\"TableGrid\"><w:name w:val=\"Table Grid\"/><w:basedOn w:val=\"TableNormal\"/><w:uiPriority w:val=\"39\"/><w:pPr>" + Tight
            + "</w:pPr><w:tblPr>" + Lines("tblBorders", "4", "color=\"auto\"", "top", "left", "bottom", "right", "insideH", "insideV") + "</w:tblPr></w:style>");
        yield return new Definition("TableGridLight", "Grid Table Light",
            "<w:style w:type=\"table\" w:styleId=\"TableGridLight\"><w:name w:val=\"Grid Table Light\"/><w:basedOn w:val=\"TableNormal\"/><w:uiPriority w:val=\"40\"/><w:pPr>"
            + Tight + "</w:pPr><w:tblPr>" + Lines("tblBorders", "4", "color=\"BFBFBF\" w:themeColor=\"background1\" w:themeShade=\"BF\"", "top", "left", "bottom", "right", "insideH", "insideV")
                + "</w:tblPr></w:style>");
        yield return new Definition("PlainTable1", "Plain Table 1",
            "<w:style w:type=\"table\" w:styleId=\"PlainTable1\"><w:name w:val=\"Plain Table 1\"/><w:basedOn w:val=\"TableNormal\"/><w:uiPriority w:val=\"41\"/><w:pPr>" + Tight
            + "</w:pPr><w:tblPr><w:tblStyleRowBandSize w:val=\"1\"/><w:tblStyleColBandSize w:val=\"1\"/>"
            + Lines("tblBorders", "4", "color=\"BFBFBF\" w:themeColor=\"background1\" w:themeShade=\"BF\"", "top", "left", "bottom", "right", "insideH", "insideV") + "</w:tblPr>"
            + Bold("firstRow") + Bold("lastRow") + Bold("firstCol") + Bold("lastCol") + Fill("band1Vert", "F2F2F2", "background1", "F2") + Fill("band1Horz", "F2F2F2", "background1", "F2")
                + "</w:style>");
        // the colored families of the gallery, once per accent color
        (string Hex, string Light, string Middle)[] accents =
        [
            ("4472C4", "D9E2F3", "8EAADB"), ("ED7D31", "FBE4D5", "F4B083"), ("A5A5A5", "EDEDED", "C9C9C9"), ("FFC000", "FFF2CC", "FFD966"), ("5B9BD5", "DEEAF6", "9CC2E5"), ("70AD47", "E2EFD9",
                "A8D08D"),
        ];
        for (var i = 0; i <= 6; i++)
        {
            var suffix = i == 0 ? "" : $" Accent {i}";
            var idSuffix = i == 0 ? "" : $"-Accent{i}";
            var (hex, light, middle) = i == 0 ? ("000000", "CCCCCC", "666666") : accents[i - 1];
            var theme = i == 0 ? "text1" : $"accent{i}";
            string strong = $"color=\"{hex}\" w:themeColor=\"{theme}\"", soft = $"color=\"{middle}\" w:themeColor=\"{theme}\" w:themeTint=\"99\"";
            const string white = "<w:color w:val=\"FFFFFF\" w:themeColor=\"background1\"/>";
            yield return Colored("GridTable4" + idSuffix, "Grid Table 4" + suffix, 49, Lines("tblBorders", "4", soft, "top", "left", "bottom", "right", "insideH", "insideV"),
                Head(white, Lines("tcBorders", "4", strong, "top", "left", "bottom", "right") + Shade(hex, theme, null)) + Last("double", strong) + Fill("band1Vert", light, theme, "33")
                    + Fill("band1Horz", light, theme, "33"));
            yield return Colored("ListTable3" + idSuffix, "List Table 3" + suffix, 48, Lines("tblBorders", "4", strong, "top", "left", "bottom", "right"),
                Head(white, Shade(hex, theme, null)) + Last("double", strong)
                + "<w:tblStylePr w:type=\"band1Horz\"><w:tblPr/><w:tcPr>" + Lines("tcBorders", "4", strong, "top", "bottom") + "</w:tcPr></w:tblStylePr>");
        }
    }

    private static Definition Colored(string id, string name, int priority, string borders, string parts) => new(id, name,
        $"<w:style w:type=\"table\" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/><w:basedOn w:val=\"TableNormal\"/><w:uiPriority w:val=\"{priority}\"/><w:pPr>{Tight}</w:pPr><w:tblPr><w:tblStyleRowBandSize w:val=\"1\"/>"
        + $"<w:tblStyleColBandSize w:val=\"1\"/>{borders}</w:tblPr>{parts}{Bold("firstCol")}{Bold("lastCol")}</w:style>");

    private static string Lines(string element, string size, string color, params string[] sides) =>
        $"<w:{element}>" + string.Concat(sides.Select(s => $"<w:{s} w:val=\"single\" w:sz=\"{size}\" w:space=\"0\" w:{color}/>")) + $"</w:{element}>";

    private static string Shade(string fill, string theme, string? tint) =>
        $"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{fill}\" w:themeFill=\"{theme}\"" + (tint is null ? "" : $" w:themeFill{(theme.StartsWith('b') ? "Shade" : "Tint")}=\"{tint}\"") + "/>";

    private static string Bold(string part) => $"<w:tblStylePr w:type=\"{part}\"><w:rPr><w:b/><w:bCs/></w:rPr></w:tblStylePr>";

    private static string Head(string run, string cell) => $"<w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/><w:bCs/>{run}</w:rPr><w:tblPr/><w:tcPr>{cell}</w:tcPr></w:tblStylePr>";

    private static string Last(string line, string color) =>
        $"<w:tblStylePr w:type=\"lastRow\"><w:rPr><w:b/><w:bCs/></w:rPr><w:tblPr/><w:tcPr><w:tcBorders><w:top w:val=\"{line}\" w:sz=\"4\" w:space=\"0\" w:{color}/></w:tcBorders></w:tcPr></w:tblStylePr>";

    private static string Fill(string part, string fill, string theme, string tint) => $"<w:tblStylePr w:type=\"{part}\"><w:tblPr/><w:tcPr>{Shade(fill, theme, tint)}</w:tcPr></w:tblStylePr>";

    private static Definition Para(string id, string name, string? basedOn, string? next, int priority, string pPr, string rPr, bool quick = false, bool isDefault = false, string? link = null,
        bool unhide = false,
        bool semiHidden = false, bool autoUpdate = false) => new(id, name,
        "<w:style w:type=\"paragraph\"" + (isDefault ? " w:default=\"1\"" : "") + $" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/>" + (basedOn is null ? "" : $"<w:basedOn w:val=\"{basedOn}\"/>")
        + (next is null ? "" : $"<w:next w:val=\"{next}\"/>") + (link is null ? "" : $"<w:link w:val=\"{link}\"/>") + (autoUpdate ? "<w:autoRedefine/>" : "") + (priority > 0
            ? $"<w:uiPriority w:val=\"{priority}\"/>" : "")
        + (semiHidden ? "<w:semiHidden/>" : "") + (unhide ? "<w:unhideWhenUsed/>" : "") + (quick ? "<w:qFormat/>" : "") + (pPr.Length == 0 ? "" : $"<w:pPr>{pPr}</w:pPr>") + (rPr.Length == 0 ? ""
            : $"<w:rPr>{rPr}</w:rPr>")
        + "</w:style>");

    private static Definition Char(string id, string name, int priority, string rPr, string? link = null, bool quick = false, bool unhide = false, bool custom = false) => new(id, name,
        "<w:style w:type=\"character\"" + (custom ? " w:customStyle=\"1\"" : "") + $" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/><w:basedOn w:val=\"DefaultParagraphFont\"/>" + (link is null ? ""
            : $"<w:link w:val=\"{link}\"/>")
        + $"<w:uiPriority w:val=\"{priority}\"/>" + (unhide ? "<w:unhideWhenUsed/>" : "") + (quick ? "<w:qFormat/>" : "") + (rPr.Length == 0 ? "" : $"<w:rPr>{rPr}</w:rPr>") + "</w:style>");
}
