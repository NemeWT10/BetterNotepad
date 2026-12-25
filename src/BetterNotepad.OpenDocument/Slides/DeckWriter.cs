using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>
/// Writes a .pptx as an OpenDocument presentation. Every layout becomes a master page with styles of its own, named the way PowerPoint names them;
/// a design that came from a file of LibreOffice goes back into the one master page it was.
/// </summary>
internal sealed partial class DeckWriter
{
    /// <summary>Names of master pages by the part of the master, kept from the file that was read.</summary>
    public const string Origin = ForeignFormats.KeepFolder + "masters.txt";

    /// <summary>A master page being written, and what shapes on its slides have from it.</summary>
    private sealed class Target
    {
        public required string Name { get; init; }
        public required string Display { get; init; }

        /// <summary>The master or layout it shows.</summary>
        public required SlidePage Page { get; init; }

        public required PageResolver Look { get; init; }

        /// <summary>Slides of all layouts use it; footers are switched on by the slide.</summary>
        public bool IsWhole { get; init; }

        /// <summary>The shape that gives a class ("title", "outline"…) its style.</summary>
        public Dictionary<string, AutoShape> Places { get; } = new(StringComparer.Ordinal);

        /// <summary>The look of that shape, to be left out where a slide has the same.</summary>
        public Dictionary<string, string> Looks { get; } = new(StringComparer.Ordinal);

        public string Background { get; set; } = "";
    }

    private readonly OfficePackage _package;
    private readonly Presentation _deck;
    private readonly OdfPackageWriter _to;
    private readonly OdfLosses _losses;
    private readonly bool _polish;
    private readonly OdfInk _ink;
    private readonly OdfAutoStyles _content = new(), _common = new("M");
    private readonly StringBuilder _named = new();
    private readonly Dictionary<string, Target> _targets = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _layoutNames = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _wholeMasters = new(StringComparer.Ordinal);
    private readonly SortedSet<string> _declared = new(StringComparer.Ordinal);
    private bool _hidesShapes;

    private DeckWriter(byte[] pptx, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        (_to, _losses, _polish) = (to, losses, options.Polish);
        _package = OfficePackage.Open(pptx);
        _deck = PresentationReader.Read(_package);
        PresentationReader.ReadAll(_deck);
        _ink = new OdfInk(to, Media) { ThemeSlot = Slot, Lost = k => losses.Add(k) };
        _auto = _content;
        if (_package.Exists(Origin))
            foreach (var line in _package.ReadText(Origin).Split('\n'))
                if (line.IndexOf('\t') is > 0 and var tab) _wholeMasters[line[..tab]] = line[(tab + 1)..].Trim();
    }

    public static void Write(byte[] pptx, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        var w = new DeckWriter(pptx, to, options, losses);
        using (w._package) w.Write();
    }

    private (byte[] Data, string Extension, string Type)? Media(string part, string id) =>
        _package.RelById(part, id) is { External: false } r && _package.Exists(r.Target) ? (_package.ReadBytes(r.Target), Path.GetExtension(r.Target), _package.ContentTypeOf(r.Target)) : null;

    // ───────────── colors of the theme ─────────────

    private IReadOnlyDictionary<string, string>? _map;

    private string? Slot(string name) => DeckTheme.Slot(_map?.GetValueOrDefault(name) ?? name switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", "bg2" => "lt2", _ => name });

    // ───────────── the whole ─────────────

    private void Write()
    {
        FindLosses();
        var masters = new StringBuilder();
        for (var m = 0; m < _deck.Masters.Length; m++) masters.Append(Master(_deck.Masters[m], m + 1));
        _auto = _content;
        var body = new StringBuilder();
        for (var i = 0; i < _deck.Slides.Length; i++) body.Append(Slide(_deck.Slides[i], i));
        var declared = string.Concat(_declared);

        var (width, height) = _deck.SlideSize;
        var (notesWidth, notesHeight) = _deck.NotesSize;
        // the size of a page has to come back to the last unit, or the slides count as resized
        static string Exact(long emu) => (emu / 360000.0).ToString("0.######", CultureInfo.InvariantCulture) + "cm";
        static string Paper(string name, long w, long h, string more) => $"<style:page-layout style:name=\"{name}\"><style:page-layout-properties fo:margin-top=\"0cm\" fo:margin-bottom=\"0cm\" fo:margin-left=\"0cm\" fo:margin-right=\"0cm\" fo:page-width=\"{Exact(w)}\" fo:page-height=\"{Exact(h)}\" style:print-orientation=\"{(w >= h ? "landscape" : "portrait")}\"{more}/></style:page-layout>";
        var papers = Paper("PM1", width, height, _deck.FirstNumber == 1 ? "" : $" style:first-page-number=\"{_deck.FirstNumber}\"") + Paper("PM0", notesWidth, notesHeight, "");
        var layers = "<draw:layer-set>" + string.Concat(new[] { "layout", "background", "backgroundobjects", "controls", "measurelines" }.Select(static l => $"<draw:layer draw:name=\"{l}\"/>"))
            + (_hidesShapes ? "<draw:layer draw:name=\"hidden\" draw:display=\"none\"/>" : "") + "</draw:layer-set>";
        _to.AddXml("content", $"<office:automatic-styles>{_content.Xml}</office:automatic-styles><office:body><office:presentation>{declared}{body}{Settings()}</office:presentation></office:body>");
        _to.AddXml("styles", $"<office:styles>{_ink.Named}{Defaults()}{_named}</office:styles><office:automatic-styles>{papers}{_common.Xml}</office:automatic-styles><office:master-styles>{layers}{masters}</office:master-styles>");
        _to.AddXml("meta", OdfMeta.Write(_package));
        OdfKept.Write(_package, _to);
        _to.AddXml("settings", "<office:settings/>");
    }

    private void FindLosses()
    {
        if (_package.PartNames.Any(static n => n.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))) _losses.Add(LossKind.Macros);
        if (_package.PartNames.Any(static n => n.StartsWith("_xmlsignatures/", StringComparison.Ordinal))) _losses.Add(LossKind.Signatures);
        if (_deck.Element.Child("p:embeddedFontLst") is { Children.Count: > 0 } fonts) _losses.Add(LossKind.Fonts, fonts.Children.Count);
        if (_deck.Element.Child("p:modifyVerifier") is not null) _losses.Add(LossKind.Protection);
        if (_deck.HandoutMaster is not null) _losses.Add(LossKind.HandoutMaster);
        _losses.Add(LossKind.Sections, _deck.Sections.Length);
    }

    /// <summary>What all shapes start from: the text of a new text box.</summary>
    private string Defaults()
    {
        var look = PlainLook;
        return $"<style:default-style style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\" fo:wrap-option=\"wrap\"/>{OdfShapeTextWriter.Paragraph(look.Paragraph, null, look.Letters.Size, false)}{_text.Letters(look.Letters, null)}</style:default-style>"
            + $"<style:style style:name=\"standard\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/>{OdfShapeTextWriter.Paragraph(look.Paragraph, null, look.Letters.Size, false)}{_text.Letters(look.Letters, null)}</style:style>";
    }

    private OdfShapeTextWriter.Under? _plainLook;

    private OdfShapeTextWriter.Under PlainLook
    {
        get
        {
            if (_plainLook is { } known) return known;
            var styles = PageResolver.Of(_deck, (SlidePage?)_deck.Masters.FirstOrDefault() ?? _deck.Slides[0]).PlainStyles;
            _plainLook = LookOf(styles, 0);
            return _plainLook.Value;
        }
    }

    private static OdfShapeTextWriter.Under LookOf(TextStyles styles, int level) => new(styles.Of(ParaProps.From(level == 0 ? "" : $"<a:pPr lvl=\"{level}\"/>")), styles.Of(RunProps.Empty, level));

    // ───────────── master pages ─────────────

    private string Master(SlideMaster master, int number)
    {
        var sb = new StringBuilder();
        var theme = DeckTheme.Write(master.Theme.Name.Length > 0 ? master.Theme.Name : "Office", master.Theme.Theme);
        if (_wholeMasters.TryGetValue(master.Part, out var kept))
        {
            var name = kept.Length == 0 ? "Default" : kept;
            var whole = new Target { Name = Unique(OdfStyle.Encode(name)), Display = name, Page = master, Look = PageResolver.Of(_deck, master), IsWhole = true };
            sb.Append(MasterPage(whole, null, theme));
            _targets[master.Part] = whole;
            var l = 0;
            foreach (var layout in master.Layouts)
            {
                l++;
                // a layout with something of its own to show needs a page
                if (layout.Background is not null || !layout.ShowsMasterShapes || layout.Shapes.Any(static s => s.Placeholder is null))
                {
                    var own = new Target { Name = Unique(OdfStyle.Encode($"{name} {layout.Name}")), Display = $"{name} {layout.Name}", Page = layout, Look = PageResolver.Of(_deck, layout), IsWhole = true };
                    sb.Append(MasterPage(own, null, theme));
                    _targets[layout.Part] = own;
                }
                else _targets[layout.Part] = whole;
                _layoutNames[layout.Part] = PageLayout($"AL{number * 100 + l}T{layout.LayoutType switch { "title" => 0, "obj" or "tx" => 1, "twoObj" or "twoTxTwoObj" => 3, "titleOnly" => 19, "blank" => 20, _ => 1 }}", "", layout);
            }
            return sb.ToString();
        }
        var top = new Target { Name = Unique($"Master{number}-{OdfStyle.Encode(Bare(master.Theme.Name))}"), Display = Distinct(master.Theme.Name.Length > 0 ? master.Theme.Name : "Master " + number), Page = master, Look = PageResolver.Of(_deck, master) };
        sb.Append(MasterPage(top, null, theme));
        _targets[master.Part] = top;
        var i = 0;
        foreach (var layout in master.Layouts)
        {
            i++;
            var type = layout.LayoutType.All(char.IsAsciiLetter) ? layout.LayoutType : "cust";
            var target = new Target { Name = $"Master{number}-Layout{i}-{type}-{OdfStyle.Encode(Bare(layout.Name))}", Display = Distinct(layout.Name.Length > 0 ? layout.Name : $"Layout {i}"), Page = layout, Look = PageResolver.Of(_deck, layout) };
            sb.Append(MasterPage(target, layout.ShowsMasterShapes ? master : null, theme, number));
            _targets[layout.Part] = target;
            _layoutNames[layout.Part] = PageLayout($"Master{number}-PPL{i}", layout.Name, layout);
        }
        return sb.ToString();
    }

    private static string Bare(string name) => string.Concat(name.Select(static c => char.IsLetterOrDigit(c) ? c : '-'));

    private readonly HashSet<string> _names = new(StringComparer.Ordinal), _displays = new(StringComparer.Ordinal);

    private string Unique(string name)
    {
        var free = name;
        for (var i = 2; !_names.Add(free); i++) free = $"{name}-{i}";
        return free;
    }

    private string Distinct(string name)
    {
        var free = name;
        for (var i = 2; !_displays.Add(free); i++) free = $"{name} {i}";
        return free;
    }

    /// <summary>style:presentation-page-layout: which places a slide has, and where.</summary>
    private string PageLayout(string name, string display, SlideLayout layout)
    {
        var look = PageResolver.Of(_deck, layout);
        var places = string.Concat(layout.AllShapes().Where(static s => s.Placeholder is not null).Select(s =>
        {
            var b = look.BoxOf(s);
            var kind = ClassOf(s.Placeholder!, null);
            return $"<presentation:placeholder presentation:object=\"{(kind == "outline" && s.Placeholder!.Type == "obj" ? "object" : kind)}\" svg:x=\"{OdfUnits.EmuToCm(b.X)}\" svg:y=\"{OdfUnits.EmuToCm(b.Y)}\" svg:width=\"{OdfUnits.EmuToCm(b.Width)}\" svg:height=\"{OdfUnits.EmuToCm(b.Height)}\"/>";
        }));
        _named.Append($"<style:presentation-page-layout style:name=\"{name}\"{(display.Length == 0 ? "" : $" style:display-name=\"{XmlText.Attr(display)}\"")}{(places.Length == 0 ? "/>" : $">{places}</style:presentation-page-layout>")}");
        return name;
    }

    /// <summary>The class a placeholder has here.</summary>
    private static string ClassOf(Placeholder p, Shape? shape) => p.Type switch
    {
        "title" or "ctrTitle" => "title", "subTitle" => "subtitle", "dt" => "date-time", "ftr" => "footer", "sldNum" => "page-number", "hdr" => "header", "sldImg" => "page",
        _ => shape switch { PictureShape => "graphic", TableShape => "table", ChartShape => "chart", DiagramShape => "orgchart", OleShape => "object", _ => p.Type switch { "pic" => "graphic", "chart" => "chart", "tbl" => "table", "dgm" => "orgchart", "media" => "object", _ => "outline" } },
    };

    /// <param name="behind">The master whose shapes show behind those of a layout.</param>
    private string MasterPage(Target t, SlideMaster? behind, string theme, int number = 0)
    {
        _auto = _common;
        _page = t;
        _map = (t.Page as SlideMaster ?? _deck.MasterOf(t.Page))?.ColorMap;
        var paint = t.Look.BackgroundOf(t.Page);
        t.Background = Paint(paint);
        // "visible" is the background of the master behind: PowerPoint shows one of the page itself only when that is off
        var follows = t.Page is not SlideLayout { Background: not null };
        // the kinds of text, each by the first place that has it, else by that of the master
        foreach (var page in new[] { t.Page, _deck.MasterOf(t.Page) })
            foreach (var s in page?.AllShapes() ?? [])
                if (s is AutoShape { Placeholder: { } p, Text: not null } a && ClassOf(p, null) is var kind && kind is "title" or "subtitle" or "outline") t.Places.TryAdd(kind, a);
        Kinds(t);

        var sb = new StringBuilder($"<style:master-page style:name=\"{t.Name}\" style:display-name=\"{XmlText.Attr(t.Display)}\" style:page-layout-name=\"PM1\" draw:style-name=\"{_common.Style("drawing-page", "dp", $"<style:drawing-page-properties draw:background-size=\"border\"{t.Background} presentation:background-visible=\"{(follows ? "true" : "false")}\" presentation:background-objects-visible=\"{(t.Page is SlideLayout { ShowsMasterShapes: false } ? "false" : "true")}\"/>")}\">{theme}");
        if (behind is not null)
        {
            var look = PageResolver.Of(_deck, behind, t.Page);
            var layer = $" draw:layer=\"Master{number}-bg\"";
            foreach (var s in behind.Shapes)
                if (s.Placeholder is null) sb.Append(Shape(s, new Place(look, behind.Part, null, layer)));
        }
        foreach (var s in t.Page.Shapes) sb.Append(Shape(s, new Place(t.Look, t.Page.Part, null, " draw:layer=\"backgroundobjects\"") { OnMaster = true }));
        return sb.Append(NotesOf(t)).Append("</style:master-page>").ToString();
    }

    private string Paint(BackgroundLook b) => _ink.Fill(b.Fill, null, b.Part, Units.EmuToPt(_deck.SlideSize.Width), Units.EmuToPt(_deck.SlideSize.Height)).Attributes;

    /// <summary>The styles "…-title", "…-outline1" to "…-outline9" of a master page, which text on its slides follows.</summary>
    private void Kinds(Target t)
    {
        void Style(string kind, string parent, OdfInk.Look graphic, string text) =>
            _named.Append($"<style:style style:name=\"{t.Name}-{kind}\" style:display-name=\"{XmlText.Attr($"{t.Display}-{kind}")}\" style:family=\"presentation\"{parent}>{graphic.Whole(text)}</style:style>");

        foreach (var kind in new[] { "title", "subtitle", "outline" })
        {
            var place = t.Places.GetValueOrDefault(kind) ?? t.Places.GetValueOrDefault("outline");
            if (place is null) continue;
            var styles = t.Look.StylesOf(place);
            var graphic = GraphicOf(place, t.Look, true);
            t.Looks[kind] = graphic.Whole();
            if (kind != "outline")
            {
                var look = LookOf(styles, 0);
                Style(kind, "", graphic, OdfShapeTextWriter.Paragraph(look.Paragraph, null, look.Letters.Size, false) + Letters(styles, look, null, 0));
                continue;
            }
            var levels = Enumerable.Range(0, 9).Select(i => LookOf(styles, i)).ToList();
            var list = string.Concat(levels.Select((l, i) => _text.ListLevel(l.Paragraph, l.Letters, i + 1)));
            // the first level brings the bullets of all
            graphic = graphic with { Children = graphic.Children + $"<text:list-style style:name=\"{t.Name}-outline1\" style:display-name=\"{XmlText.Attr(t.Display)}-outline1\">{list}</text:list-style>" };
            for (var i = 0; i < 9; i++)
            {
                OdfShapeTextWriter.Under? below = i == 0 ? null : levels[i - 1];
                Style($"outline{i + 1}", i == 0 ? "" : $" style:parent-style-name=\"{t.Name}-outline{i}\"", i == 0 ? graphic : OdfInk.Look.Nothing,
                    OdfShapeTextWriter.Paragraph(levels[i].Paragraph, below?.Paragraph, levels[i].Letters.Size, levels[i].Paragraph.Bullet is not NoBullet || i > 0, below?.Letters.Size ?? 0, true) + Letters(styles, levels[i], below, i));
            }
        }
        var bare = new OdfInk.Look(" draw:stroke=\"none\" draw:fill=\"none\"", "");
        var notes = PlainLook;
        Style("notes", "", bare, OdfShapeTextWriter.Paragraph(notes.Paragraph, null, 12, false) + _text.Letters(notes.Letters with { Size = 12 }, null));
        Style("background", "", new OdfInk.Look($" draw:stroke=\"none\"{t.Background}", ""), "");
        Style("backgroundobjects", "", bare, "");
    }

    private string Letters(TextStyles styles, OdfShapeTextWriter.Under look, OdfShapeTextWriter.Under? below, int level) => _text.Letters(look.Letters, below?.Letters, styles.Level(level).Run.Fill);

    private string NotesOf(Target t)
    {
        var (w, h) = _deck.NotesSize;
        var style = _common.Style("presentation", "pr", "", $" style:parent-style-name=\"{t.Name}-notes\"");
        return $"<presentation:notes style:page-layout-name=\"PM0\">{Thumbnail(w, h, "")}<draw:frame presentation:style-name=\"{style}\"{OdfShapeWriter.Place(new OdfBox(w / 10, h * 48 / 100, w * 8 / 10, h * 40 / 100))} presentation:class=\"notes\" presentation:placeholder=\"true\"><draw:text-box/></draw:frame></presentation:notes>";
    }

    private string Thumbnail(long w, long h, string page)
    {
        var (sw, sh) = _deck.SlideSize;
        var scale = Math.Min(w * 0.8 / sw, h * 0.34 / sh);
        return $"<draw:page-thumbnail{page}{OdfShapeWriter.Place(new OdfBox((long)((w - sw * scale) / 2), h / 8, (long)(sw * scale), (long)(sh * scale)))} presentation:class=\"page\"/>";
    }

    // ───────────── slides ─────────────

    private static string PageName(int index) => $"page{index + 1}";

    private string Slide(Slide slide, int index)
    {
        _auto = _content;
        var layout = _deck.LayoutOf(slide);
        var target = layout is not null && _targets.TryGetValue(layout.Part, out var t) ? t : _targets.Values.First();
        _page = target;
        _index = index;
        var look = PageResolver.Of(_deck, slide);
        _map = slide.ColorMap ?? layout?.ColorMap ?? (layout is null ? null : _deck.MasterOf(layout)?.ColorMap);
        _targetsOf = slide.Timing.Element is { } timing ? [.. timing.Descendants().Where(static d => d.Name == "p:spTgt").Select(static d => d.Int("spid") ?? 0)] : [];
        foreach (var c in slide.AllShapes().OfType<ConnectorShape>())
            foreach (var g in new[] { c.Start, c.End })
                if (g is { } glue) _targetsOf.Add(glue.Shape);
        _paragraphs = slide.Timing.Element?.Descendants().Where(static d => d.Name == "p:pRg").Any() == true;

        var place = new Place(look, slide.Part, target, " draw:layer=\"layout\"");
        _drawings.Clear();
        var shapes = new StringBuilder();
        var flags = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var s in slide.Shapes)
        {
            if (target.IsWhole && IsFooter(s, look, target, flags)) continue;
            shapes.Append(Shape(s, place));
        }

        var props = new StringBuilder();
        var background = Paint(look.BackgroundOf(slide));
        var own = background != target.Background;
        if (own) props.Append(background);
        props.Append($" draw:background-size=\"border\" presentation:background-visible=\"{(own ? "false" : "true")}\"").Append($" presentation:background-objects-visible=\"{(slide.ShowsMasterShapes ? "true" : "false")}\"");
        foreach (var name in new[] { "header", "footer", "page-number", "date-time" }) props.Append($" presentation:display-{name}=\"{(flags.ContainsKey(name) ? "true" : "false")}\"");
        if (slide.Hidden) props.Append(" presentation:visibility=\"hidden\"");
        var writer = new DeckTimingWriter(_losses, IdsOn(index), Sound, slide.Part, c => look.Theme.Color(c));
        var (transition, inside, filter) = writer.Transition(slide.Transition);
        props.Append(transition);
        var style = _content.Style("drawing-page", "dp", $"<style:drawing-page-properties{props}{(inside.Length == 0 ? "/>" : $">{inside}</style:drawing-page-properties>")}");
        var use = string.Concat(flags.Where(static f => f.Value.Length > 0).Select(f => $" presentation:use-{f.Key}-name=\"{f.Value}\""));
        var called = NameOfPage(index);
        return $"<draw:page draw:name=\"{XmlText.Attr(called)}\" xml:id=\"{PageName(index)}\" draw:id=\"{PageName(index)}\" draw:style-name=\"{style}\" draw:master-page-name=\"{target.Name}\"{(layout is not null && _layoutNames.TryGetValue(layout.Part, out var l) ? $" presentation:presentation-page-layout-name=\"{l}\"" : "")}{use}>"
            + $"{shapes}{writer.Write(slide.Timing, filter, PageName(index))}{Notes(slide, index)}{Comments(slide)}</draw:page>";
    }

    /// <summary>A date, footer or number that stands where the master has it is switched on instead of drawn.</summary>
    private bool IsFooter(Shape s, PageResolver look, Target target, Dictionary<string, string> flags)
    {
        if (s is not AutoShape { Placeholder: { IsFooter: true } p, OwnBox: null, Text: { Paragraphs: [var words] } } || !target.Page.AllShapes().Any(x => x.Placeholder?.Type == p.Type)) return false;
        var kind = ClassOf(p, null);
        if (kind == "page-number")
        {
            if (words.Text != TextParagraph.Object.ToString() || words.Objects is not [{ Object: FieldObject { IsSlideNumber: true } }]) return false;
            flags[kind] = "";
            return true;
        }
        if (kind is not ("footer" or "date-time")) return false;
        var field = words.Objects is [{ Object: FieldObject { IsDate: true } date }] && words.Length == 1 ? date : null;
        if (field is null && !words.Objects.IsEmpty) return false;
        if (words.Length == 0) return true;
        var text = XmlText.Content(field?.Shown ?? words.PlainText);
        var inside = kind == "footer" ? $">{text}</presentation:footer-decl>" : field is null ? $" presentation:source=\"fixed\">{text}</presentation:date-time-decl>"
            : $" presentation:source=\"current-date\" style:data-style-name=\"{_content.Add("D", OdfDateFields.CodeOf(field.Type), n => OdfNumbers.ToXml(OdfDateFields.CodeOf(field.Type), n))}\"/>";
        var key = kind + inside;
        if (!_declarations.TryGetValue(key, out var name)) _declarations[key] = name = (kind == "footer" ? "ftr" : "dtd") + (_declarations.Count + 1).ToString(CultureInfo.InvariantCulture);
        _declared.Add($"<presentation:{kind}-decl presentation:name=\"{name}\"{inside}");
        flags[kind] = name;
        return true;
    }

    private readonly Dictionary<string, string> _declarations = new(StringComparer.Ordinal);

    // ───────────── notes, comments, show ─────────────

    private string Notes(Slide slide, int index)
    {
        var (w, h) = _deck.NotesSize;
        if (slide.Notes is not { } notes) return $"<presentation:notes>{Thumbnail(w, h, $" draw:page-number=\"{index + 1}\"")}</presentation:notes>";
        var look = PageResolver.Of(_deck, notes);
        var before = (_page, _paragraphs);
        (_page, _paragraphs) = (null, false);
        var sb = new StringBuilder($"<presentation:notes>{Thumbnail(w, h, $" draw:page-number=\"{index + 1}\"")}");
        foreach (var s in notes.Shapes)
        {
            if (s.Placeholder is { } p)
            {
                if (p.Type != "body" || s is not AutoShape { Text: { } text } a) continue;
                var box = Box(look.BoxOf(s));
                if (box.Width == 0) box = new OdfBox(w / 10, h * 48 / 100, w * 8 / 10, h * 40 / 100);
                var style = _content.Style("presentation", "pr", "", $" style:parent-style-name=\"{before._page!.Name}-notes\"");
                var plain = PlainLook;
                var under = new OdfShapeTextWriter.Under(plain.Paragraph, plain.Letters with { Size = 12 });
                sb.Append($"<draw:frame presentation:style-name=\"{style}\"{OdfShapeWriter.Place(box)} presentation:class=\"notes\"><draw:text-box>{Text(text, look.StylesOf(a), _ => under, notes.Part)}</draw:text-box></draw:frame>");
            }
            else sb.Append(Shape(s, new Place(look, notes.Part, null, "")));
        }
        (_page, _paragraphs) = before;
        return sb.Append("</presentation:notes>").ToString();
    }

    private string Comments(Slide slide)
    {
        var sb = new StringBuilder();
        foreach (var c in slide.Comments)
        {
            var (x, y) = c.Position ?? (0, 0);
            void One(string author, DateTime? time, string text, bool resolved)
            {
                var who = _deck.Authors.FirstOrDefault(a => a.Id == author);
                sb.Append($"<office:annotation svg:x=\"{OdfUnits.EmuToCm(x)}\" svg:y=\"{OdfUnits.EmuToCm(y)}\"{(resolved ? " loext:resolved=\"true\"" : "")}><dc:creator>{XmlText.Content(who?.Name ?? "")}</dc:creator>{(who?.Initials is { Length: > 0 } i ? $"<meta:creator-initials>{XmlText.Content(i)}</meta:creator-initials>" : "")}"
                    + $"{(time is { } t ? $"<dc:date>{t.ToString("yyyy-MM-dd'T'HH:mm:ss.fff", CultureInfo.InvariantCulture)}</dc:date>" : "")}{string.Concat(text.Split('\n').Select(Plain))}</office:annotation>");
            }
            One(c.AuthorId, c.Time, c.Text, c.Resolved);
            // answers have no place of their own: they follow as comments
            foreach (var r in c.Replies) One(r.AuthorId, r.Time, r.Text, false);
            _losses.Add(LossKind.CommentReplies, c.Replies.Length);
        }
        return sb.ToString();
    }

    private static string Plain(string line)
    {
        var sb = new StringBuilder("<text:p>");
        var blank = true;
        OdfXml.AppendText(sb, line, ref blank);
        return sb.Append("</text:p>").ToString();
    }

    private string Settings()
    {
        var show = _deck.Show;
        var shows = new StringBuilder();
        var names = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var s in _deck.Element.Child("p:custShowLst")?.ChildrenNamed("p:custShow") ?? [])
        {
            var pages = (s.Child("p:sldLst")?.ChildrenNamed("p:sld") ?? []).Select(x => _package.RelById(_deck.Part, x["r:id"])?.Target).Select(p => p is null ? -1 : _deck.IndexOf(p)).Where(static i => i >= 0).Select(NameOfPage);
            names[s["id"] ?? ""] = s["name"] ?? "";
            shows.Append($"<presentation:show presentation:name=\"{XmlText.Attr(s["name"] ?? "")}\" presentation:pages=\"{XmlText.Attr(string.Join(',', pages))}\"/>");
        }
        var chosen = _deck.Properties.Element.Child("p:showPr")?.Child("p:custShow")?["id"];
        var sb = new StringBuilder("<presentation:settings");
        if (show.Loop) sb.Append(" presentation:endless=\"true\" presentation:pause=\"PT0S\"");
        if (show.Mode == "browse") sb.Append(" presentation:full-screen=\"false\"");
        if (show.WithoutAnimation) sb.Append(" presentation:animations=\"disabled\"");
        if (!show.UseTimings) sb.Append(" presentation:force-manual=\"true\"");
        if (chosen is not null && names.TryGetValue(chosen, out var custom)) sb.Append($" presentation:show=\"{XmlText.Attr(custom)}\"");
        else if (show.Range is { From: > 1 and var from } && from <= _deck.Slides.Length) sb.Append($" presentation:start-page=\"{XmlText.Attr(NameOfPage(from - 1))}\"");
        // a pen, a mouse pointer and the like keep their usual settings
        return sb.Length == "<presentation:settings".Length && shows.Length == 0 ? "" : sb.Append(shows.Length == 0 ? "/>" : $">{shows}</presentation:settings>").ToString();
    }

    private string NameOfPage(int index) => _deck.Slides[index].Name is { Length: > 0 } n && _deck.Slides.Take(index).All(s => s.Name != n) ? n : PageName(index);
}
