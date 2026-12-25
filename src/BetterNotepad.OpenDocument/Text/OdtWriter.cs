using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

/// <summary>
/// Writes a document of the Word model as an OpenDocument text, in the form LibreOffice writes one: named styles in styles.xml, everything set
/// directly as automatic styles, sections as page styles. What the format has no place for is named in the losses.
/// </summary>
internal sealed partial class OdtWriter
{
    private readonly OfficePackage _package;
    private readonly WordDocument _document;
    private readonly OdfPackageWriter _to;
    private readonly ForeignOptions _options;
    private readonly OdfLosses _losses;
    private readonly OdtLook _look;
    private readonly OdfInk _ink;

    /// <summary>Automatic styles of content.xml, and those of styles.xml, whose names begin with M: a flat file has one list for both.</summary>
    private readonly OdfAutoStyles _content = new(), _shared = new("M");

    private readonly SortedSet<string> _fonts = new(StringComparer.Ordinal);
    private readonly bool _hyphenates;

    private OdtWriter(OfficePackage package, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        (_package, _to, _options, _losses) = (package, to, options, losses);
        _document = WordReader.Read(package);
        _look = new OdtLook(_document.Theme, f => _fonts.Add(f), _document.Settings.DecimalSymbol, OdfKept.Setting(package, "TabsRelativeToIndent") != "false");
        _ink = new OdfInk(to, Media);
        _hyphenates = _document.Settings.AutoHyphenation;
    }

    public static void Write(byte[] docx, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        using var package = OfficePackage.Open(docx);
        new OdtWriter(package, to, options, losses).Run();
    }

    private (byte[] Data, string Extension, string Type)? Media(string part, string id) =>
        _package.RelById(part, id) is { External: false } r && _package.Exists(r.Target) && OdfPicture.From(_package.ReadBytes(r.Target)) is { } p ? (p.Data, p.Extension, p.ContentType) : null;

    private void Run()
    {
        FindLosses();
        NameStyles();
        FindOutline();
        var body = new Flow(this, _document.Part, _content, StoryPlace.Body);
        body.Body();
        var fields = _sequences.Count == 0 ? "" : $"<text:sequence-decls>{string.Concat(_sequences.Order(StringComparer.Ordinal).Select(s => $"<text:sequence-decl text:display-outline-level=\"0\" text:name=\"{A(s)}\"/>"))}</text:sequence-decls>";
        var changes = _regions.Length == 0 ? "" : $"<text:tracked-changes text:track-changes=\"{(_document.Settings.TrackChanges ? "true" : "false")}\">{_regions}</text:tracked-changes>";
        // styles may still name lists and fonts
        var masters = MastersXml(out var layouts);
        var named = NamedStyles();
        // before the fonts: signs of lists have theirs
        string lists = ListsXml(shared: false), namedLists = ListsXml(shared: true);
        var fonts = FontsXml();
        _to.AddXml("content", $"<office:scripts/>{fonts}<office:automatic-styles>{_content.Xml}{lists}</office:automatic-styles><office:body><office:text>{changes}{fields}{body.Xml}</office:text></office:body>");
        _to.AddXml("styles", $"{fonts}<office:styles>{named}{namedLists}{_ink.Named}</office:styles><office:automatic-styles>{_shared.Xml}{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>");
        _to.AddXml("meta", OdfMeta.Write(_package));
        if (!OdfKept.Write(_package, _to) || !_to.Exists("settings.xml")) _to.AddXml("settings", Settings);
    }

    /// <summary>How LibreOffice is to lay the text out, so that lines and pages break as in Word: what it sets itself for a docx.</summary>
    private const string Settings = "<office:settings><config:config-item-set config:name=\"ooo:configuration-settings\">"
        + "<config:config-item config:name=\"TabsRelativeToIndent\" config:type=\"boolean\">true</config:config-item><config:config-item config:name=\"AddParaTableSpacing\" config:type=\"boolean\">true</config:config-item>"
        + "<config:config-item config:name=\"AddParaTableSpacingAtStart\" config:type=\"boolean\">true</config:config-item><config:config-item config:name=\"AddParaSpacingToTableCells\" config:type=\"boolean\">true</config:config-item>"
        + "<config:config-item config:name=\"AddParaLineSpacingToTableCells\" config:type=\"boolean\">true</config:config-item><config:config-item config:name=\"UseFormerLineSpacing\" config:type=\"boolean\">false</config:config-item>"
        + "<config:config-item config:name=\"ConsiderTextWrapOnObjPos\" config:type=\"boolean\">true</config:config-item><config:config-item config:name=\"DoNotJustifyLinesWithManualBreak\" config:type=\"boolean\">true</config:config-item>"
        + "<config:config-item config:name=\"IgnoreFirstLineIndentInNumbering\" config:type=\"boolean\">false</config:config-item><config:config-item config:name=\"TabOverMargin\" config:type=\"boolean\">true</config:config-item>"
        + "<config:config-item config:name=\"PropLineSpacingShrinksFirstLine\" config:type=\"boolean\">true</config:config-item><config:config-item config:name=\"MsWordCompTrailingBlanks\" config:type=\"boolean\">true</config:config-item>"
        + "</config:config-item-set></office:settings>";

    private static string N(int v) => v.ToString(CultureInfo.InvariantCulture);

    private static string A(string s) => XmlText.Attr(s);

    // ───────────── what will be missing ─────────────

    private void FindLosses()
    {
        foreach (var part in _package.PartNames)
        {
            if (part.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)) _losses.Add(LossKind.Macros);
            if (part.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase) && part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) _losses.Add(LossKind.Signatures);
        }
        if (_document.Settings.Protection is not null) _losses.Add(LossKind.Protection);
        if (_package.PartByKind(_document.Part, "settings") is { } settings && _package.ReadXml(settings) is { } s && s.Child("w:mailMerge") is not null) _losses.Add(LossKind.MailMerge);
        if (_package.PartByKind(_document.Part, "fontTable") is { } fonts && _package.RelsOf(fonts).Count > 0) _losses.Add(LossKind.Fonts, _package.RelsOf(fonts).Count);
    }

    // ───────────── fonts ─────────────

    private string FontsXml()
    {
        var known = new Dictionary<string, XElem>(StringComparer.OrdinalIgnoreCase);
        if (_package.PartByKind(_document.Part, "fontTable") is { } part)
            foreach (var f in _package.ReadXml(part)?.ChildrenNamed("w:font") ?? [])
                if (f["w:name"] is { } name) known.TryAdd(name, f);
        var sb = new StringBuilder("<office:font-face-decls>");
        foreach (var name in _fonts)
        {
            known.TryGetValue(name, out var f);
            var generic = f?.Val("w:family") switch { "roman" => "roman", "swiss" => "swiss", "modern" => "modern", "script" => "script", "decorative" => "decorative", _ => null };
            var symbol = f?.Val("w:charset") == "02" || name is "Symbol" or "Wingdings" or "Wingdings 2" or "Wingdings 3" or "Webdings";
            sb.Append($"<style:font-face style:name=\"{A(name)}\" svg:font-family=\"{A(name.Contains(' ') ? $"'{name}'" : name)}\"{(generic is null ? "" : $" style:font-family-generic=\"{generic}\"")}{(f?.Val("w:pitch") is ("fixed" or "variable") and var pitch ? $" style:font-pitch=\"{pitch}\"" : "")}{(symbol ? " style:font-charset=\"x-symbol\"" : "")}/>");
        }
        return sb.Append("</office:font-face-decls>").ToString();
    }

    // ───────────── named styles ─────────────

    /// <summary>The names of styles in the file, by their ids in Word.</summary>
    private readonly Dictionary<string, string> _names = new(StringComparer.Ordinal);

    private void NameStyles()
    {
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var s in _document.Styles.All)
        {
            if (s.Kind is not (StyleKind.Paragraph or StyleKind.Character)) continue;
            var shown = OdtNames.Libre(s.Name, s.Kind == StyleKind.Character);
            var name = s.Name == "Default Paragraph Font" ? "Default_20_Paragraph_20_Font" : OdfStyle.Encode(shown);
            for (var i = 2; !taken.Add(s.Kind + name); i++) name = OdfStyle.Encode(shown) + "_" + N(i);
            _names[s.Id] = name;
        }
    }

    private string? NameOf(string? id, StyleKind kind) => _document.Styles.Get(id) is { } s && s.Kind == kind ? _names.GetValueOrDefault(s.Id) : null;

    private string ParagraphStyleName(string? id) => NameOf(id, StyleKind.Paragraph) ?? NameOf(_document.Styles.DefaultParagraphStyle, StyleKind.Paragraph) ?? "Standard";

    private string NamedStyles()
    {
        var sheet = _document.Styles;
        var sb = new StringBuilder();
        var defaults = sheet.Resolve(ParaProps.Empty with { Style = "?" });
        // what holds for every paragraph and table; Word keeps two lines together where nothing is said
        var bare = new ParaFormat(sheet.DefaultPara, null, 0, 0, null);
        var (attributes, children) = _look.Paragraph(sheet.DefaultPara with { WidowControl = sheet.DefaultPara.WidowControl ?? true, Style = null }, bare, false);
        var size = (sheet.DefaultRun.Size ?? 20) / 2.0;
        var run = sheet.DefaultRun with { Size = sheet.DefaultRun.Size ?? 20, Fonts = sheet.DefaultRun.Fonts ?? WFonts.All("Times New Roman") };
        var hyphenate = $" fo:hyphenate=\"{(_hyphenates && sheet.DefaultPara.SuppressHyphens != true ? "true" : "false")}\" fo:hyphenation-remain-char-count=\"2\" fo:hyphenation-push-char-count=\"2\"";
        sb.Append($"<style:default-style style:family=\"paragraph\"><style:paragraph-properties{attributes} style:tab-stop-distance=\"{TwipsToPt(_document.Settings.DefaultTab)}\"{(children.Length == 0 ? "/>" : $">{children}</style:paragraph-properties>")}"
            + $"<style:text-properties{_look.Text(run, size)}{(run.Color is null ? " style:use-window-font-color=\"true\"" : "")}{hyphenate}/></style:default-style>");
        sb.Append("<style:default-style style:family=\"table\"><style:table-properties table:border-model=\"collapsing\"/></style:default-style><style:default-style style:family=\"table-row\"><style:table-row-properties fo:keep-together=\"auto\"/></style:default-style>");
        if (_document.Styles.DefaultParagraphStyle is null) sb.Append("<style:style style:name=\"Standard\" style:family=\"paragraph\" style:class=\"text\"/>");
        foreach (var s in sheet.All)
        {
            if (s.Kind == StyleKind.Paragraph) ParagraphStyle(sb, s);
            else if (s.Kind == StyleKind.Character) CharacterStyle(sb, s);
        }
        if (OutlineXml() is { Length: > 0 } outline) sb.Append(outline);
        sb.Append(NotesXml("footnote")).Append(NotesXml("endnote")).Append(LineNumbersXml());
        return sb.ToString();
    }

    private void ParagraphStyle(StringBuilder sb, Style s)
    {
        var name = _names[s.Id];
        var shown = OdtNames.Libre(s.Name, false);
        sb.Append($"<style:style style:name=\"{A(name)}\"{(shown == name ? "" : $" style:display-name=\"{A(shown)}\"")} style:family=\"paragraph\"");
        if (NameOf(s.BasedOn, StyleKind.Paragraph) is { } parent) sb.Append($" style:parent-style-name=\"{A(parent)}\"");
        if (NameOf(s.Next, StyleKind.Paragraph) is { } next && next != name) sb.Append($" style:next-style-name=\"{A(next)}\"");
        var whole = _document.Styles.Resolve(ParaProps.Empty with { Style = s.Id });
        if (s.Para.OutlineLevel is >= 0 and < 9 and var level) sb.Append($" style:default-outline-level=\"{level + 1}\"");
        else if (s.Para.OutlineLevel == 9) sb.Append(" style:default-outline-level=\"\"");
        if ((s.Para.NumId is not null || s.Para.NumLevel is not null) && !_outlineStyles.Contains(s.Id))
        {
            var list = whole.NumId > 0 ? ListName(whole.NumId, shared: true) : "";
            sb.Append($" style:list-style-name=\"{A(list)}\"{(whole.NumId > 0 && whole.NumLevel > 0 ? $" style:list-level=\"{whole.NumLevel + 1}\"" : "")}");
        }
        sb.Append(" style:class=\"text\">");
        // a style's own indents win over those of the list it is in
        var p = s.Para with { NumId = null, NumLevel = null };
        var inherited = _document.Styles.Get(s.BasedOn) is { } below ? _document.Styles.Resolve(ParaProps.Empty with { Style = below.Id }) : null;
        sb.Append(Properties(p, whole, MovesTabs(p, whole, inherited)));
        sb.Append(TextProperties(s.Run, whole, s.Para.SuppressHyphens));
        sb.Append("</style:style>");
    }

    /// <summary>Tab stops count from the indent: where that changes, inherited ones have to be said again.</summary>
    private static bool MovesTabs(ParaProps p, ParaFormat whole, ParaFormat? below) => p.Tabs is null && whole.Tabs.Length > 0 && below is not null && Math.Abs(whole.IndentStart - below.IndentStart) > 0.01;

    private string Properties(ParaProps p, ParaFormat whole, bool withTabs, string more = "", string inside = "")
    {
        var (attributes, children) = _look.Paragraph(p, whole, withTabs);
        attributes += more;
        children += inside;
        return attributes.Length + children.Length == 0 ? "" : $"<style:paragraph-properties{attributes}{(children.Length == 0 ? "/>" : $">{children}</style:paragraph-properties>")}";
    }

    private string TextProperties(RunProps r, ParaFormat? paragraph, bool? suppressHyphens = null, double? size = null)
    {
        var points = size ?? (r.Size is { } own ? own / 2.0 : _document.Styles.Resolve(RunProps.Empty, paragraph?.StyleId).Size);
        var text = _look.Text(r, points);
        if (suppressHyphens is { } quiet) text += $" fo:hyphenate=\"{(_hyphenates && !quiet ? "true" : "false")}\"";
        return text.Length == 0 ? "" : $"<style:text-properties{text}/>";
    }

    private void CharacterStyle(StringBuilder sb, Style s)
    {
        var name = _names[s.Id];
        var shown = s.Name == "Default Paragraph Font" ? s.Name : OdtNames.Libre(s.Name, true);
        sb.Append($"<style:style style:name=\"{A(name)}\"{(shown == name ? "" : $" style:display-name=\"{A(shown)}\"")} style:family=\"text\"");
        if (NameOf(s.BasedOn, StyleKind.Character) is { } parent && _document.Styles.Get(s.BasedOn)!.Name != "Default Paragraph Font") sb.Append($" style:parent-style-name=\"{A(parent)}\"");
        var size = s.Run.Size is { } own ? own / 2.0 : 12;
        var text = TextProperties(s.Run, null, null, size);
        sb.Append(text.Length == 0 ? "/>" : $">{text}</style:style>");
    }

    // ───────────── notes and line numbers ─────────────

    private string NotesXml(string kind)
    {
        var raw = kind == "footnote" ? _document.LastSection.FootnotePr ?? _document.Settings.FootnotePr : _document.LastSection.EndnotePr ?? _document.Settings.EndnotePr;
        var general = kind == "footnote" ? _document.Settings.FootnotePr : _document.Settings.EndnotePr;
        string? Val(string name)
        {
            foreach (var r in new[] { raw, general })
                if (r is not null && XmlParser.Parse(Fragment.Wrap(r)).Children.FirstOrDefault()?.Val("w:" + name) is { } v) return v;
            return null;
        }
        var format = Val("numFmt") is { } f ? NumFormat(f).Format : kind == "footnote" ? "1" : "i";
        var start = int.TryParse(Val("numStart"), out var n) && n > 0 ? n - 1 : 0;
        var reference = _document.Styles.ByName(kind + " reference", StyleKind.Character) is { } s ? _names[s.Id] : null;
        // the number in the note may have a look of its own
        var number = _document.Stories.Values.Where(s => s.Id.Kind == (kind == "footnote" ? StoryKind.Footnote : StoryKind.Endnote) && s.NoteType is null).OrderBy(s => s.Id.Key, StringComparer.Ordinal).Select(s => s.Blocks.OfType<Paragraph>().FirstOrDefault())
            .Where(p => p is { Runs.Length: > 0 }).Select(p => NameOf(p!.Runs[0].Props.Style, StyleKind.Character)).FirstOrDefault(n => n is not null) ?? reference;
        var text = _document.Styles.ByName(kind + " text") is { } t ? _names[t.Id] : null;
        var place = kind == "footnote" ? $" text:footnotes-position=\"{(Val("pos") == "beneathText" ? "text" : "page")}\" text:start-numbering-at=\"{Val("numRestart") switch { "eachPage" => "page", "eachSect" => "chapter", _ => "document" }}\"" : "";
        return $"<text:notes-configuration text:note-class=\"{kind}\"{(text is null ? "" : $" text:default-style-name=\"{A(text)}\"")}{(reference is null ? "" : $" text:citation-style-name=\"{A(number!)}\" text:citation-body-style-name=\"{A(reference)}\"")} style:num-format=\"{format}\" text:start-value=\"{start}\"{place}/>";
    }

    private string LineNumbersXml()
    {
        var s = Sections().FirstOrDefault(x => x.LineNumberEvery is not null);
        if (s is null) return "";
        if (Sections().Any(x => x.LineNumberEvery is null)) _losses.Add(LossKind.LineNumbers);
        return $"<text:linenumbering-configuration text:number-lines=\"true\" text:offset=\"{TwipsToPt(s.LineNumberDistance > 0 ? s.LineNumberDistance : 283)}\" style:num-format=\"1\" text:number-position=\"left\" text:increment=\"{s.LineNumberEvery}\"{(s.LineNumberRestart is null or "newPage" ? " text:restart-on-page=\"true\"" : "")}/>";
    }
}
