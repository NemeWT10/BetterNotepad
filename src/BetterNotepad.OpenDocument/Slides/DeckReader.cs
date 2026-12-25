using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>
/// Turns an OpenDocument presentation into the parts of a .pptx: masters and layouts first, then slides with their notes, comments, transitions and
/// animations.
/// </summary>
internal sealed partial class DeckReader
{
    private const int MaxSlides = 20_000, MaxMasters = 200;

    private readonly OdfPackage _from;
    private readonly OdfDocument _document;
    private readonly OdfStyles _styles;
    private readonly OdfLosses _losses;
    private readonly OfficePackage _package = OfficePackage.CreateEmpty();
    private readonly OdfPictures _pictures;
    private readonly OdfShapes _shapes;
    private readonly OdfShapeText _text;
    private readonly FileTexts _words;
    private readonly string _language;
    private readonly List<DeckMaster> _masters = [];
    private readonly List<XElem> _pages;
    private readonly Dictionary<string, string> _slideParts = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _media = new(StringComparer.Ordinal);
    private readonly HashSet<string> _hiddenLayers = new(StringComparer.Ordinal);
    private readonly Dictionary<string, XElem> _declared = new(StringComparer.Ordinal);
    private long _width, _height;
    private OdfLevels _plain = new([]);
    private int _layoutCount;
    private string _part = "";
    private uint _nextId = 2147483648;

    private DeckReader(OdfPackage from, ForeignOptions options, OdfLosses losses)
    {
        (_from, _document, _losses) = (from, from.Document, losses);
        _styles = new OdfStyles(_document);
        _pictures = new OdfPictures(_package, "ppt/media/");
        _shapes = new OdfShapes(_document, _styles, _pictures, losses);
        _text = new OdfShapeText(_document, _styles, _shapes.Paint) { Link = a => Click(a, _part), Picture = p => _pictures.Link(_part, p), Field = Field, Inside = InText };
        _shapes.FitText = Fitted;
        _language = LanguageOf(options.Polish);
        _words = FileTexts.For(options.Polish ? "pl" : "en");
        _pages = [.. (_document.Body?.ChildrenNamed("draw:page") ?? []).Take(MaxSlides)];
    }

    public static byte[] Read(OdfPackage from, ForeignOptions options, OdfLosses losses)
    {
        if (from.Document.Body is not { Name: "office:presentation" }) throw new ForeignException(ForeignProblem.Damaged, "The presentation has no slides.");
        var reader = new DeckReader(from, options, losses);
        reader.Write();
        using var package = reader._package;
        return package.ToBytes();
    }

    private string LanguageOf(bool polish)
    {
        foreach (var family in new[] { "graphic", "paragraph" })
            if (_styles.Default(family)?.Element.Child("style:text-properties") is { } t && t["fo:language"] is { Length: > 1 } l && l != "none" && t["fo:country"] is { Length: > 1 } c && c != "none") return $"{l}-{c}";
        return polish ? "pl-PL" : "en-US";
    }

    // ───────────── the presentation ─────────────

    private void Write()
    {
        _package.AddRel("", "officeDocument", DeckXml.Main);
        var first = _styles.FindMaster(_pages.FirstOrDefault()?["draw:master-page-name"]) ?? _styles.MasterPages.FirstOrDefault();
        var paper = _styles.FindLayout(first?.LayoutName);
        _width = Math.Clamp(Units.PtToEmu(paper?.Length("fo:page-width") ?? 793.7), 914400, 51206400);
        _height = Math.Clamp(Units.PtToEmu(paper?.Length("fo:page-height") ?? 595.3), 914400, 51206400);
        foreach (var layer in _document.StylesRoot.Child("office:master-styles")?.Child("draw:layer-set")?.ChildrenNamed("draw:layer") ?? [])
            if (layer["draw:display"] is "none" or "printer" && layer["draw:name"] is { } name) _hiddenLayers.Add(name);
        foreach (var d in _document.Body!.Children)
            if (d.Name is "presentation:header-decl" or "presentation:footer-decl" or "presentation:date-time-decl" && d["presentation:name"] is { } name) _declared[d.Name + "|" + name] = d;
        _plain = new OdfLevels(Same(Whole(_styles.Find("graphic", "standard", OdfScope.Styles) ?? _styles.Default("graphic"))));

        for (var i = 0; i < _pages.Count; i++)
        {
            var part = $"ppt/slides/slide{i + 1}.xml";
            foreach (var name in new[] { _pages[i]["draw:name"], _pages[i]["xml:id"], _pages[i]["draw:id"] })
                if (name is not null) _slideParts.TryAdd(name, part);
        }
        PlanMasters();
        if (_masters.Count == 0) throw new InvalidDataException("The presentation has no master page.");
        foreach (var m in _masters) WriteMaster(m);

        var ids = new StringBuilder();
        for (var i = 0; i < _pages.Count; i++)
        {
            WriteSlide(_pages[i], i);
            ids.Append($"<p:sldId id=\"{256 + i}\" r:id=\"{_package.AddRel(DeckXml.Main, "slide", $"ppt/slides/slide{i + 1}.xml")}\"/>");
        }
        var masters = new StringBuilder();
        foreach (var m in _masters)
        {
            StandardLayouts(m);
            masters.Append(CultureInfo.InvariantCulture, $"<p:sldMasterId id=\"{_nextId++}\" r:id=\"{_package.AddRel(DeckXml.Main, "slideMaster", m.Part)}\"/>");
            var list = string.Concat(m.Layouts.Select(l => string.Create(CultureInfo.InvariantCulture, $"<p:sldLayoutId id=\"{_nextId++}\" r:id=\"{_package.AddRel(m.Part, "slideLayout", l.Part)}\"/>")));
            _package.SetText(m.Part, _package.ReadText(m.Part).Replace("<p:sldLayoutIdLst/>", $"<p:sldLayoutIdLst>{list}</p:sldLayoutIdLst>", StringComparison.Ordinal), ContentTypes.Master);
        }

        var from = int.TryParse(paper?.Element["style:first-page-number"] ?? paper?.Props?["style:first-page-number"], out var number) && number is >= 0 and < 10000 and not 1 ? $" firstSlideNum=\"{number}\"" : "";
        var notes = _package.Exists(NotesMaster) ? $"<p:notesMasterIdLst><p:notesMasterId r:id=\"{_package.AddRel(DeckXml.Main, "notesMaster", NotesMaster)}\"/></p:notesMasterIdLst>" : "";
        _package.SetText(DeckXml.Main, $"{DeckXml.Declaration}<p:presentation{DeckXml.Root}{from}><p:sldMasterIdLst>{masters}</p:sldMasterIdLst>{notes}{(ids.Length == 0 ? "" : $"<p:sldIdLst>{ids}</p:sldIdLst>")}<p:sldSz cx=\"{_width}\" cy=\"{_height}\"/>"
            + $"<p:notesSz cx=\"{NotesSize.Width}\" cy=\"{NotesSize.Height}\"/>{Shows()}<p:defaultTextStyle><a:defPPr><a:defRPr lang=\"{_language}\"/></a:defPPr>{_plain.Xml}</p:defaultTextStyle></p:presentation>", ContentTypes.Of(SlideFormat.Presentation));
        _package.SetText("ppt/presProps.xml", $"{DeckXml.Declaration}<p:presentationPr{DeckXml.Root}>{ShowSettings()}</p:presentationPr>", ContentTypes.Properties);
        _package.SetText("ppt/viewProps.xml", $"{DeckXml.Declaration}<p:viewPr{DeckXml.Root}/>", ContentTypes.ViewProperties);
        _package.SetText("ppt/tableStyles.xml", $"{DeckXml.Declaration}<a:tblStyleLst xmlns:a=\"{Namespaces.A}\" def=\"{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}\"/>", ContentTypes.TableStyles);
        foreach (var kind in new[] { "presProps", "viewProps", "tableStyles" }) _package.AddRel(DeckXml.Main, kind, $"ppt/{kind}.xml");
        _package.AddRel(DeckXml.Main, "theme", _masters[0].Theme);
        WriteAuthors();
        // a design of LibreOffice is one page: it becomes one again when the file is written
        var whole = string.Concat(_masters.Where(static m => m.Pages.Count == 0).Select(static m => $"{m.Part}\t{m.Page.DisplayName}\n"));
        if (whole.Length > 0) _package.SetText(DeckWriter.Origin, whole, "text/plain");
        OdfMeta.Read(_document, _package);
        OdfKept.Read(_from, _package);
    }

    private (long Width, long Height) NotesSize
    {
        get
        {
            var layout = _styles.MasterPages.Select(m => _styles.FindLayout(m.Element.Child("presentation:notes")?["style:page-layout-name"])).FirstOrDefault(l => l is not null);
            return layout?.Length("fo:page-width") is > 72 and var w && layout.Length("fo:page-height") is > 72 and var h ? (Units.PtToEmu(w), Units.PtToEmu(h)) : (6858000, 9144000);
        }
    }

    private XElem? Settings => _document.Body!.Child("presentation:settings");

    /// <summary>p:custShowLst.</summary>
    private string Shows()
    {
        var sb = new StringBuilder();
        var id = 0;
        foreach (var s in Settings?.ChildrenNamed("presentation:show") ?? [])
        {
            var slides = (s["presentation:pages"] ?? "").Split(',').Select(n => _slideParts.GetValueOrDefault(n.Trim())).OfType<string>().ToList();
            if (slides.Count > 0) sb.Append($"<p:custShow name=\"{XmlText.Attr(s["presentation:name"] ?? "")}\" id=\"{id++}\"><p:sldLst>{string.Concat(slides.Select(p => $"<p:sld r:id=\"{_package.AddRel(DeckXml.Main, "slide", p)}\"/>"))}</p:sldLst></p:custShow>");
        }
        return sb.Length == 0 ? "" : $"<p:custShowLst>{sb}</p:custShowLst>";
    }

    private string ShowSettings()
    {
        if (Settings is not { } s) return "";
        var shows = s.ChildrenNamed("presentation:show").Where(x => (x["presentation:pages"] ?? "").Split(',').Any(n => _slideParts.ContainsKey(n.Trim()))).ToList();
        var chosen = s["presentation:show"] is { } name ? shows.FindIndex(x => x["presentation:name"] == name) : -1;
        var range = chosen >= 0 ? $"<p:custShow id=\"{chosen}\"/>"
            : s["presentation:start-page"] is { } from && _slideParts.TryGetValue(from, out var part) && int.TryParse(part["ppt/slides/slide".Length..^4], out var n) && n > 1 ? $"<p:sldRg st=\"{n}\" end=\"{_pages.Count}\"/>" : "<p:sldAll/>";
        return $"<p:showPr{(s.Bool("presentation:endless") == true ? " loop=\"1\"" : "")} showNarration=\"1\"{(s["presentation:animations"] == "disabled" ? " showAnimation=\"0\"" : "")}{(s.Bool("presentation:force-manual") == true ? " useTimings=\"0\"" : "")}>{(s["presentation:full-screen"] == "false" ? "<p:browse/>" : "<p:present/>")}{range}</p:showPr>";
    }

    // ───────────── links ─────────────

    private static readonly Dictionary<string, string> Jumps = new(StringComparer.Ordinal) { ["next-page"] = "nextslide", ["previous-page"] = "previousslide", ["first-page"] = "firstslide", ["last-page"] = "lastslide", ["stop"] = "endshow", ["last-visited-page"] = "lastslideviewed" };

    /// <summary>a:hlinkClick for an address; "" for one that leads nowhere.</summary>
    private string Click(string address, string part)
    {
        if (address.Length == 0) return "";
        if (address[0] == '#')
        {
            var name = Uri.UnescapeDataString(address[1..]);
            if (name.StartsWith("page=", StringComparison.Ordinal)) name = name[5..];
            if (!_slideParts.TryGetValue(name, out var slide) && !_slideParts.TryGetValue(address[1..], out slide)) return "";
            return $"<a:hlinkClick xmlns:r=\"{Namespaces.R}\" r:id=\"{_package.AddRel(part, "slide", slide)}\" action=\"ppaction://hlinksldjump\"/>";
        }
        // LibreOffice writes files beside the presentation from inside of its package
        if (address.StartsWith("../", StringComparison.Ordinal)) address = address[3..];
        return Address(address) is { } a ? $"<a:hlinkClick xmlns:r=\"{Namespaces.R}\" r:id=\"{_package.AddRel(part, "hyperlink", a, true)}\"/>" : "";
    }

    private static string? Address(string target)
    {
        target = target.Trim();
        if (target.Length is 0 or > 8000 || target.StartsWith("vnd.sun.star.", StringComparison.OrdinalIgnoreCase) || target.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase)) return null;
        var sb = new StringBuilder(target.Length);
        foreach (var b in Encoding.UTF8.GetBytes(target.Replace('\\', '/')))
        {
            if (b is > 32 and < 127 && b is not ((byte)'"' or (byte)'<' or (byte)'>' or (byte)'^' or (byte)'`' or (byte)'{' or (byte)'|' or (byte)'}')) sb.Append((char)b);
            else sb.Append($"%{b:X2}");
        }
        return Uri.TryCreate(sb.ToString(), UriKind.RelativeOrAbsolute, out _) ? sb.ToString() : null;
    }

    /// <summary>What a click on a shape does.</summary>
    private string ClickOf(OdfShape s)
    {
        if (s.Link is { } link) return Click(link, _part);
        foreach (var e in s.Element.Child("office:event-listeners")?.ChildrenNamed("presentation:event-listener") ?? [])
        {
            if (e["script:event-name"] is not (null or "dom:click")) continue;
            var action = e["presentation:action"] ?? "";
            if (Jumps.TryGetValue(action, out var jump)) return $"<a:hlinkClick xmlns:r=\"{Namespaces.R}\" r:id=\"\" action=\"ppaction://hlinkshowjump?jump={jump}\"/>";
            if (action is "show" or "execute" && e["xlink:href"] is { } to) return Click(to, _part);
        }
        return "";
    }

    // ───────────── fields ─────────────

    private XElem? _page;

    private string? Field(XElem e)
    {
        string Declared(string kind)
        {
            if (_page?[$"presentation:use-{kind}-name"] is not { } name || !_declared.TryGetValue($"presentation:{kind}-decl|{name}", out var d)) return "";
            return kind == "date-time" && d["presentation:source"] == "current-date" ? $"{OdfDateFields.TypeOf(_styles.FindData(d["style:data-style-name"]))}|{DateTime.Today.ToString("d", CultureInfo.InvariantCulture)}" : "|" + d.Text;
        }
        return e.Name switch
        {
            "presentation:footer" => Declared("footer"), "presentation:header" => Declared("header"), "presentation:date-time" => Declared("date-time"),
            "text:page-count" => "|" + _pages.Count.ToString(CultureInfo.InvariantCulture), "text:page-name" or "text:sheet-name" => "|" + (_page?["draw:name"] ?? e.Text), _ => null,
        };
    }

    // ───────────── how much a text was shrunk ─────────────

    /// <summary>
    /// "Shrink to fit" says nothing about how much: every program counts it out when it opens the file. Counted here from the widths letters
    /// have on average, and only used when the text is clearly too long.
    /// </summary>
    private double Fitted(OdfShape s, double width, double height)
    {
        // PowerPoint writes the sizes that came out of it
        if (_shapes.Paint.IsOffice) return 1;
        var lines = new List<(double Size, int Letters, double Indent, double Space)>();
        var named = s.Look.Style;
        Collect(s.Text!, -1, 0);
        if (lines.Count == 0) return 1;
        double inside = Math.Max(10, width - s.Look.Points("fo:padding-left") - s.Look.Points("fo:padding-right")), room = height - s.Look.Points("fo:padding-top") - s.Look.Points("fo:padding-bottom");
        double Needed(double scale) => lines.Sum(l => Math.Max(1, Math.Ceiling(l.Letters * l.Size * scale * 0.49 / Math.Max(10, inside - l.Indent))) * l.Size * scale * 1.15 + l.Space * scale);
        if (room <= 0 || Needed(1) <= room * 1.12) return 1;
        for (var scale = 0.9; scale > 0.25; scale -= 0.1)
            if (Needed(scale) <= room * 1.05) return Math.Round(scale, 3);
        return 0.25;

        void Collect(XElem e, int level, int depth)
        {
            if (depth > 40 || lines.Count > 2000) return;
            foreach (var c in e.Children)
                if (c.Name is "text:p" or "text:h")
                {
                    var style = _styles.Find("paragraph", c["text:style-name"], s.Scope);
                    var groups = c.Child("text:span") is { } span ? _text.LettersOf(_styles.Find("text", span["text:style-name"], s.Scope)) : [];
                    groups.AddRange(_text.LettersOf(style));
                    groups.AddRange(_text.LettersOf(OfLevel(named, Math.Max(0, level)), withDefault: true));
                    var paragraph = _text.ParagraphsOf(style);
                    paragraph.AddRange(_text.ParagraphsOf(OfLevel(named, Math.Max(0, level))));
                    double Space(string side) => paragraph.Select(p => OdfUnits.Points(p["fo:margin-" + side])).FirstOrDefault(v => v is not null) ?? 0;
                    lines.Add((OdfShapeText.SizeOf(groups, 18) ?? 18, (s.Scope == OdfScope.Styles ? _document.StylesPart : _document.Content).PlainText(c).Length, 18 * (level + 1), Space("top") + Space("bottom")));
                }
                else if (c.Prefix == "text") Collect(c, c.Name == "text:list" ? level + 1 : level, depth + 1);
        }
    }

    // ───────────── comments ─────────────

    private readonly List<(string Name, string Initials, int Last)> _authors = [];

    private void WriteComments(XElem page, string slide, int number)
    {
        var sb = new StringBuilder();
        foreach (var a in page.ChildrenNamed("office:annotation").Take(10_000))
        {
            var name = a.Child("dc:creator")?.Text ?? "";
            var initials = a.Child("loext:sender-initials")?.Text ?? a.Child("meta:creator-initials")?.Text ?? string.Concat(name.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(3).Select(static w => char.ToUpperInvariant(w[0])));
            var author = _authors.FindIndex(x => x.Name == name && x.Initials == initials);
            if (author < 0)
            {
                author = _authors.Count;
                _authors.Add((name, initials, 0));
            }
            var index = _authors[author].Last + 1;
            _authors[author] = (name, initials, index);
            var time = OdfUnits.Date(a.Child("dc:date")?.Text) is { } d ? $" dt=\"{d.ToString("yyyy-MM-dd'T'HH:mm:ss.fff", CultureInfo.InvariantCulture)}\"" : "";
            var words = string.Join('\n', a.Children.Where(static c => c.Name is "text:p" or "text:list").Select(_document.Content.PlainText));
            // places of old comments are counted in 576ths of an inch
            int Place(string side) => (int)Math.Clamp(Math.Round((OdfUnits.Points(a["svg:" + side]) ?? 0) * 8), 0, 100000);
            sb.Append(CultureInfo.InvariantCulture, $"<p:cm authorId=\"{author}\"{time} idx=\"{index}\"><p:pos x=\"{Place("x")}\" y=\"{Place("y")}\"/><p:text>{XmlText.Content(words)}</p:text></p:cm>");
        }
        if (sb.Length == 0) return;
        var part = $"ppt/comments/comment{number}.xml";
        _package.SetText(part, $"{DeckXml.Declaration}<p:cmLst{DeckXml.Root}>{sb}</p:cmLst>", ContentTypes.OldComments);
        _package.AddRel(slide, "comments", part);
    }

    private void WriteAuthors()
    {
        if (_authors.Count == 0) return;
        _package.SetText("ppt/commentAuthors.xml", $"{DeckXml.Declaration}<p:cmAuthorLst{DeckXml.Root}>{string.Concat(_authors.Select(static (a, i) => $"<p:cmAuthor id=\"{i}\" name=\"{XmlText.Attr(a.Name)}\" initials=\"{XmlText.Attr(a.Initials)}\" lastIdx=\"{a.Last}\" clrIdx=\"{i}\"/>"))}</p:cmAuthorLst>", ContentTypes.OldAuthors);
        _package.AddRel(DeckXml.Main, "commentAuthors", "ppt/commentAuthors.xml");
    }

    [GeneratedRegex(@"^Master(\d+)-(?:Layout(\d+)-([A-Za-z]+)(?:-|$))?")]
    private static partial Regex OfficeName();
}
