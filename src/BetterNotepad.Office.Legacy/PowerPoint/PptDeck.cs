using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Turns the objects of a .ppt into the parts of a .pptx: masters and layouts first, then slides and their notes.</summary>
internal sealed class PptDeck
{
    public const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private const string Types = "application/vnd.openxmlformats-officedocument.presentationml.", Main = "ppt/presentation.xml", ThemeType = "application/vnd.openxmlformats-officedocument.theme+xml";
    private const string Root = $" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";
    private const string Tree = "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>";
    private const string Map = " bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"";
    private const int MaxSlides = 20_000;

    private sealed record SlideEntry(int Id, int Persist, List<EscherRecord> Outline, string Part);

    private readonly PptFile _file;
    private readonly OfficePackage _package;
    private readonly EscherRecord _document;
    private readonly List<string> _fonts = [];
    private readonly List<EscherRecord> _blips;
    private readonly List<EscherRecord> _bullets;
    private readonly List<PptMaster> _masters = [];
    private readonly Dictionary<int, SlideEntry> _slides = [];
    private readonly Dictionary<string, string> _media = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string?> _pictures = new(StringComparer.Ordinal);
    private readonly Dictionary<int, string> _languages = [];
    private readonly PptProps[] _plain;
    private readonly PptWords _words;
    private readonly EscherRecord? _footers;
    private int _nextId = int.MinValue; // ids of masters and layouts share one range, from 2147483648

    private PptDeck(PptFile file, OfficePackage package, EscherRecord document)
    {
        (_file, _package, _document) = (file, package, document);
        var environment = document.Child(Ppt.Environment);
        foreach (var f in environment?.Child(Ppt.Fonts)?.All(Ppt.Font) ?? []) _fonts.Add(new EscherRecord { Data = f.Data[..Math.Min(64, f.Data.Length)] }.String());
        var added = document.Child(Ppt.List)?.Added("___PPT9") ?? [];
        _bullets = [.. added.Find(static r => r.Type == Ppt.Blips9)?.All(Ppt.Blip9) ?? []];
        _blips = [.. document.Child(Ppt.DrawingGroup)?.Child(EscherRecord.GroupStore)?.Child(EscherRecord.BlipStore)?.Children ?? []];
        var objects = document.Child(Ppt.ExternalObjects);
        Looks = new PptLooks(this);
        Links = new PptLinks(objects, added, id => _slides.GetValueOrDefault(id)?.Part);
        Media = new PptMedia(objects, document.Child(Ppt.Sounds));
        var plain = environment?.All(Ppt.MasterStyle).FirstOrDefault(static s => s.Instance == PptTextType.Other);
        _plain = PptStyles.Read(plain, null, null);
        var language = 0;
        if (environment?.Child(Ppt.SpecialDefaults) is { } special)
        {
            var r = new PptReader(special.Data);
            language = PptProps.Special(ref r);
        }
        MainLanguage = NameOf(language);
        _words = PptWords.For(MainLanguage);
        _footers = document.Children.Find(static r => r.Is(Ppt.HeadersFooters, 3));
    }

    public PptLooks Looks { get; }
    public PptLinks Links { get; }
    public PptMedia Media { get; }

    /// <summary>What text in shapes that are no placeholders gets from the presentation.</summary>
    public PptLook[] DefaultLevels { get; private set; } = [.. Enumerable.Range(0, 9).Select(static _ => new PptLook())];

    private string MainLanguage { get; }

    public static byte[] Convert(PptFile file, Action<OfficePackage> more)
    {
        if (file.Object(file.DocumentId) is not { Type: Ppt.Document } document) throw new InvalidDataException("The presentation has no document.");
        using var package = OfficePackage.CreateEmpty();
        package.AddRel("", "officeDocument", Main);
        new PptDeck(file, package, document).Write();
        more(package);
        return package.ToBytes();
    }

    // ───────────── small things others ask for ─────────────

    public string Font(int number) => number >= 0 && number < _fonts.Count ? _fonts[number] : "";

    /// <summary>The language as an attribute; the one of the presentation when the text says none.</summary>
    public string Language(int number)
    {
        if (!_languages.TryGetValue(number, out var name)) _languages[number] = name = number is 0 or 0x400 ? MainLanguage : NameOf(number);
        return name.Length == 0 ? "" : $" lang=\"{name}\"";
    }

    private static string NameOf(int number)
    {
        try
        {
            return number is <= 0 or 0x400 or 0x7F ? "en-US" : CultureInfo.GetCultureInfo(number).Name is { Length: > 0 } n ? n : "en-US";
        }
        catch (CultureNotFoundException)
        {
            return "en-US";
        }
    }

    public PptProps[] StylesOf(PptMaster? master, int type)
    {
        var styles = (master?.Main ?? master)?.Styles;
        return styles is { Length: > 8 } && type is >= 0 and <= 8 && type != 3 ? styles[type] : _plain;
    }

    /// <summary>Nine levels in the new format from the five of the old one.</summary>
    public PptLook[] LevelsOf(PptProps[] styles, PptPage page)
    {
        var levels = new PptLook[9];
        for (var i = 0; i < 9; i++)
        {
            levels[i] = Looks.All(styles[Math.Min(i, 4)], page);
            // PowerPoint pulls pairs of letters together in every text of 12 points or more; the old format does not say so
            levels[i]["r@kern"] = "1200";
            if (i > 4) levels[i]["@marL"] = (Ppt.Emu(Math.Max(0, styles[4].Left ?? 0)) + (i - 4) * 457200L).S();
        }
        return levels;
    }

    /// <summary>What version 2000 added to a text in the outline of a slide.</summary>
    public EscherRecord? AddedToOutline(int slide, int text)
    {
        if (slide <= 0 || _document.Child(Ppt.List)?.Added("___PPT9").Find(static r => r.Type == Ppt.OutlineProps9) is not { } all) return null;
        var id = _slides.Values.ElementAtOrDefault(slide - 1)?.Id ?? 0;
        var ours = false;
        foreach (var r in all.Children)
        {
            if (r.Type == Ppt.OutlineHeader9) ours = r.Int(0) == id && text-- == 0;
            else if (r.Type == Ppt.TextStyle9 && ours) return r;
        }
        return null;
    }

    // ───────────── pictures ─────────────

    /// <summary>Stores a file once, however often it is used.</summary>
    public string AddMedia(byte[] data, string extension, string type)
    {
        var key = System.Convert.ToHexString(SHA256.HashData(data)) + extension;
        if (_media.TryGetValue(key, out var part)) return part;
        part = $"ppt/media/{(type.StartsWith("audio", StringComparison.Ordinal) ? "media" : "image")}{(_media.Count + 1).S()}.{extension}";
        _package.SetPart(part, data, type);
        return _media[key] = part;
    }

    private EscherPicture? Stored(int number) => number >= 1 && number <= _blips.Count ? EscherPicture.Entry(_blips[number - 1], _file.Pictures) : null;

    /// <summary>The relationship of a stored picture; null when there is none that can be shown.</summary>
    public string? Picture(int number, PptPage page) => Part("p" + number.S(), () => Stored(number)) is { } part ? page.Link("image", part) : null;

    public string? BulletPicture(int number, PptPage page) =>
        Part("b" + number.S(), () => number >= 0 && number < _bullets.Count && EscherRecord.Read(_bullets[number].Data[Math.Min(2, _bullets[number].Data.Length)..], one: true).FirstOrDefault() is { } r ? EscherPicture.Entry(r) : null) is { } part ? page.Link("image", part) : null;

    /// <summary>A small pattern of two colors, in those of the shape.</summary>
    public string? Pattern(int number, uint front, uint back, PptPage page) => Part($"m{number.S()}-{front:X}-{back:X}", () =>
    {
        if (Stored(number) is not { } p) return null;
        // the picture only says where the front color goes: white
        return PptPattern.Read(p) is { } bits ? PptPattern.Write(bits, back, front) : p;
    }) is { } part ? page.Link("image", part) : null;

    private string? Part(string key, Func<EscherPicture?> read)
    {
        if (_pictures.TryGetValue(key, out var part)) return part;
        return _pictures[key] = read() is { } p ? AddMedia(p.Data, p.Extension[1..], p.ContentType) : null;
    }

    // ───────────── the presentation ─────────────

    private void Write()
    {
        var atom = _document.Child(Ppt.DocumentAtom) ?? throw new InvalidDataException("The presentation has no settings.");
        long width = Size(atom.Int(0), 5760), height = Size(atom.Int(4), 4320);
        ReadSlides();
        ReadMasters();
        if (_masters.Count == 0) throw new InvalidDataException("The presentation has no master.");

        foreach (var m in _masters.Where(static m => m.Main is null)) WriteMaster(m, width, height);
        foreach (var m in _masters.Where(static m => m.Main is not null)) WriteTitleMaster(m);
        foreach (var m in _masters.Where(static m => m.Main is null)) StandardLayouts(m, width, height);

        var notes = NotesOf(atom);
        var ids = new StringBuilder();
        var number = 0;
        var first = atom.Short(32);
        var written = new List<(PptPage Page, EscherRecord Slide)>();
        foreach (var s in _slides.Values)
        {
            number++;
            var record = _file.Object(s.Persist);
            WriteSlide(s, record is { Type: Ppt.Slide } ? record : new EscherRecord(), first + number - 1, number, atom.Byte(37) != 0, notes);
            ids.Append($"<p:sldId id=\"{(number + 255).S()}\" r:id=\"{_package.AddRel(Main, "slide", s.Part)}\"/>");
        }

        var masters = new StringBuilder();
        foreach (var m in _masters.Where(static m => m.Main is null))
        {
            FinishMaster(m);
            masters.Append(CultureInfo.InvariantCulture, $"<p:sldMasterId id=\"{(uint)_nextId++}\" r:id=\"{_package.AddRel(Main, "slideMaster", m.Part)}\"/>");
            var list = new StringBuilder();
            foreach (var l in m.Layouts) list.Append(CultureInfo.InvariantCulture, $"<p:sldLayoutId id=\"{(uint)_nextId++}\" r:id=\"{_package.AddRel(m.Part, "slideLayout", l.Part)}\"/>");
            _package.SetText(m.Part, _package.ReadText(m.Part).Replace("<p:sldLayoutIdLst/>", $"<p:sldLayoutIdLst>{list}</p:sldLayoutIdLst>", StringComparison.Ordinal), Types + "slideMaster+xml");
        }
        var plain = string.Concat(DefaultLevels.Select(static (l, i) => l.Level(i)));
        _package.SetText(Main, Declaration + $"<p:presentation{Root}{(first != 1 ? $" firstSlideNum=\"{first.S()}\"" : "")}{(atom.Byte(37) != 0 ? " showSpecialPlsOnTitleSld=\"0\"" : "")}{(atom.Byte(38) != 0 ? " rtl=\"1\"" : "")}>"
            + $"<p:sldMasterIdLst>{masters}</p:sldMasterIdLst>{(notes is null ? "" : $"<p:notesMasterIdLst><p:notesMasterId r:id=\"{_package.AddRel(Main, "notesMaster", notes.Part)}\"/></p:notesMasterIdLst>")}"
            + (ids.Length == 0 ? "" : $"<p:sldIdLst>{ids}</p:sldIdLst>") + $"<p:sldSz cx=\"{width.S()}\" cy=\"{height.S()}\"/><p:notesSz cx=\"{Size(atom.Int(8), 4320).S()}\" cy=\"{Size(atom.Int(12), 5760).S()}\"/>"
            + $"<p:defaultTextStyle><a:defPPr><a:defRPr lang=\"{MainLanguage}\"/></a:defPPr>{plain}</p:defaultTextStyle></p:presentation>", Types + "presentation.main+xml");
        WriteSettings();
        WriteAuthors();
    }

    private static long Size(int units, int usual) => Math.Clamp(Ppt.Emu(units > 0 ? units : usual), 914400, 51206400);

    private void WriteSettings()
    {
        var show = "";
        if (_document.Child(Ppt.ShowDocInfo) is { Data.Length: >= 80 } info)
        {
            var flags = info.Short(76);
            int from = info.I16(8), to = info.I16(10);
            show = $"<p:showPr{((flags & 0x80) != 0 ? " loop=\"1\"" : "")}{((flags & 0x40) != 0 ? "" : " showNarration=\"1\"")}{((flags & 2) != 0 ? " showAnimation=\"0\"" : "")}{((flags & 1) == 0 ? " useTimings=\"0\"" : "")}>"
                + ((flags & 0x20) != 0 ? "<p:kiosk/>" : (flags & 0x10) != 0 ? "<p:browse/>" : "<p:present/>") + ((flags & 4) != 0 && from >= 1 && to >= from ? $"<p:sldRg st=\"{from.S()}\" end=\"{to.S()}\"/>" : "<p:sldAll/>") + "</p:showPr>";
        }
        _package.SetText("ppt/presProps.xml", Declaration + $"<p:presentationPr{Root}{(show.Length == 0 ? "/>" : $">{show}</p:presentationPr>")}", Types + "presProps+xml");
        _package.SetText("ppt/viewProps.xml", Declaration + $"<p:viewPr{Root}/>", Types + "viewProps+xml");
        var styles = _document.Child(Ppt.NewTableStyles) is { } own ? PptModern.Read(own.Data, "tableStyles")?.Alone("a:tblStyleLst") : null;
        _package.SetText("ppt/tableStyles.xml", styles ?? Declaration + $"<a:tblStyleLst xmlns:a=\"{Namespaces.A}\" def=\"{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}\"/>", Types + "tableStyles+xml");
        foreach (var kind in new[] { "presProps", "viewProps", "tableStyles" }) _package.AddRel(Main, kind, $"ppt/{kind}.xml");
        _package.AddRel(Main, "theme", "ppt/theme/theme1.xml");
        _package.SetText("docProps/app.xml", Declaration + $"<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>BetterNotepad</Application><Slides>{_slides.Count.S()}</Slides></Properties>",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml");
        _package.AddRel("", "extended-properties", "docProps/app.xml");
    }

    // ───────────── reading what there is ─────────────

    private void ReadSlides()
    {
        SlideEntry? entry = null;
        foreach (var r in _document.Children.Find(static c => c.Is(Ppt.SlideList, 0))?.Children ?? [])
        {
            if (r.Type != Ppt.SlidePersist) entry?.Outline.Add(r);
            else if (_slides.Count < MaxSlides)
            {
                entry = new SlideEntry(r.Int(12), r.Int(0), [], $"ppt/slides/slide{(_slides.Count + 1).S()}.xml");
                if (!_slides.TryAdd(entry.Id, entry)) entry = null;
            }
        }
    }

    private void ReadMasters()
    {
        foreach (var r in _document.Children.Find(static c => c.Is(Ppt.SlideList, 1))?.All(Ppt.SlidePersist) ?? [])
        {
            if (_masters.Count >= 1000 || _file.Object(r.Int(0)) is not { Type: Ppt.MainMaster or Ppt.Slide } record) continue;
            var m = new PptMaster { Id = r.Int(12), Record = record, Colors = PptPage.ReadColors(record.Children.Find(static c => c.Is(Ppt.ColorScheme, 1))) };
            m.ReadOptions();
            if (record.Type == Ppt.MainMaster)
            {
                var added = record.Added("___PPT9");
                PptProps[] Of(int type, PptProps[]? below) => PptStyles.Read(record.All(Ppt.MasterStyle).FirstOrDefault(s => s.Instance == type), added.Find(s => s.Is(Ppt.MasterStyle9, type)), below);
                PptProps[] title = Of(0, null), body = Of(1, null), other = record.All(Ppt.MasterStyle).Any(static s => s.Instance == 4) ? Of(4, null) : _plain;
                m.Styles = [title, body, Of(2, null), body, other, Of(5, body), Of(6, title), Of(7, body), Of(8, body)];
                if (title[0].Font is { } major && Font(major) is { Length: > 0 } a) m.MajorFont = a;
                if (body[0].Font is { } minor && Font(minor) is { Length: > 0 } b) m.MinorFont = b;
            }
            _masters.Add(m);
        }
        foreach (var m in _masters.Where(static m => m.Record.Type == Ppt.Slide))
        {
            var id = m.Record.Child(Ppt.SlideAtom)?.Int(12) ?? 0;
            m.Main = _masters.Find(o => o.Id == id && o.Record.Type == Ppt.MainMaster) ?? _masters.Find(static o => o.Record.Type == Ppt.MainMaster);
        }
        _masters.RemoveAll(static m => m.Record.Type == Ppt.Slide && m.Main is null);
    }

    // ───────────── masters and layouts ─────────────

    private string Page(string root, string attributes, string name, string background, string shapes, string rest) =>
        Declaration + $"<{root}{Root}{attributes}><p:cSld{(name.Length == 0 ? "" : $" name=\"{XmlText.Attr(name)}\"")}>{background}{Tree}{shapes}</p:spTree></p:cSld>{rest}</{root}>";

    private const string Inherit = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

    /// <summary>The paint of a page: the shape behind all others.</summary>
    private static string Background(EscherRecord record, PptPage page)
    {
        if (record.Child(Ppt.Drawing)?.Child(EscherRecord.Drawing)?.Child(EscherRecord.Shape) is not { } shape) return "";
        var fill = new PptInk(page).Fill(new EscherOptions(shape));
        if (fill is "" or "<a:noFill/>") return "";
        page.Background = fill;
        return $"<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg>";
    }

    private void WriteTheme(PptMaster m, string part, string name)
    {
        string? theme = null;
        if (m.Record.Child(Ppt.NewTheme) is { } stored && PptModern.Read(stored.Data, "theme/") is { } modern)
        {
            var page = new PptPage(this, _package, part, m.Colors);
            theme = modern.Whole(page, "a:theme");
            var elements = modern.Root.Child("a:themeElements");
            var colors = elements?.Child("a:clrScheme");
            uint? Of(string slot) => colors?.Child("a:" + slot)?.Children.FirstOrDefault() is { } c && uint.TryParse(c.Name == "a:srgbClr" ? c["val"] : c["lastClr"], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb) ? rgb : null;
            // the map says which slot is the background and so on; the colors must be those the old format has
            var map = MapOf(m);
            var slots = new[] { "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "hlink", "folHlink" };
            for (var i = 0; i < 8 && theme is not null; i++)
                if (Of(map.GetValueOrDefault(slots[i], slots[i])) != m.Colors[i]) theme = null;
            if (theme is not null)
            {
                string? Face(string kind) => elements?.Path("a:fontScheme", kind, "a:latin")?["typeface"] is { Length: > 0 } f ? f : null;
                m.MajorFont = Face("a:majorFont") ?? m.MajorFont;
                m.MinorFont = Face("a:minorFont") ?? m.MinorFont;
                UsesMap.Add(m);
            }
        }
        _package.SetText(part, theme ?? PptTheme.Write(name, m.Colors, m.MajorFont, m.MinorFont), ThemeType);
    }

    private HashSet<PptMaster> UsesMap { get; } = [];

    /// <summary>The color map of a master stored by a newer version.</summary>
    private static Dictionary<string, string> MapOf(PptMaster m)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal) { ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2" };
        if (m.Record.Child(Ppt.NewColorMap) is not { } stored) return map;
        var text = Encoding.UTF8.GetString(stored.Data.Span).Trim('\0', '\uFEFF');
        if (!text.StartsWith('<') || text.Contains("<!", StringComparison.Ordinal)) return map;
        foreach (var a in XmlParser.Parse(text).Attrs)
            if (!a.Name.StartsWith("xmlns", StringComparison.Ordinal) && a.Value.All(char.IsAsciiLetterOrDigit) && a.Name.All(char.IsAsciiLetterOrDigit)) map[a.Name] = a.Value;
        return map;
    }

    private void WriteMaster(PptMaster m, long width, long height)
    {
        var n = _masters.Count(static o => o.Part.StartsWith("ppt/slideMasters/", StringComparison.Ordinal)) + 1;
        m.Part = $"ppt/slideMasters/slideMaster{n.S()}.xml";
        var theme = $"ppt/theme/theme{n.S()}.xml";
        var name = m.Record.String(2) is { Length: > 0 } own ? own : _words.Theme;
        WriteTheme(m, theme, name);
        _package.AddRel(m.Part, "theme", theme);
        var page = new PptPage(this, _package, m.Part, m.Colors) { Master = m };

        PptLook[] title = LevelsOf(m.Styles[0], page), body = LevelsOf(m.Styles[1], page), other = LevelsOf(m.Styles[4], page);
        if (n == 1) DefaultLevels = LevelsOf(_plain, page);
        static string List(PptLook[] levels) => string.Concat(levels.Select(static (l, i) => l.Level(i)));
        string Themed(string list, string slot, string face) => list.Replace($"<a:latin typeface=\"{XmlText.Attr(face)}\"/>", $"<a:latin typeface=\"{slot}\"/>", StringComparison.Ordinal);
        var styles = $"<p:txStyles><p:titleStyle>{Themed(List(title), "+mj-lt", m.MajorFont)}</p:titleStyle><p:bodyStyle>{Themed(List(body), "+mn-lt", m.MinorFont)}</p:bodyStyle><p:otherStyle>{Themed(List(other), "+mn-lt", m.MinorFont)}</p:otherStyle></p:txStyles>";
        // newer versions keep the styles with everything the old format cannot say
        if (m.Record.Child(Ppt.NewTextStyles) is { } stored && PptModern.Read(stored.Data) is { Root.Name: "p:txStyles" } modern)
        {
            PptLook[] t = PptLook.Read(modern.Root.Child("p:titleStyle"), m.FontOf), b = PptLook.Read(modern.Root.Child("p:bodyStyle"), m.FontOf), o = PptLook.Read(modern.Root.Child("p:otherStyle"), m.FontOf);
            static bool Same(PptLook[] a, PptLook[] b, int count) => Enumerable.Range(0, count).All(i => a[i].GetValueOrDefault("r@sz", "1800") == b[i].GetValueOrDefault("r@sz", "1800"));
            if (Same(t, title, 1) && Same(b, body, 5) && modern.Alone("p:txStyles") is { } text)
            {
                styles = text[modern.Root.Start..modern.Root.End];
                (title, body, other) = (t, b, o);
            }
        }

        var background = Background(m.Record, page);
        if (background.Length == 0) background = "<p:bg><p:bgPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>";
        var index = 1u;
        var shapes = new PptShapes(page, (type, upright, box) =>
        {
            var levels = PptPlace.IsTitle(type) ? title : PptPlace.IsFooter(type) ? other : body;
            var kind = PptPlace.IsTitle(type) ? "title" : PptPlace.IsFooter(type) ? type : "body";
            // a master has one of each
            return m.Places.Exists(p => p.Type == kind) ? null : new PptPlace(kind, kind == "title" ? 0 : index++, upright, box, levels, []);
        }, static _ => null) { Making = m.Places }.Write(m.Record.Child(Ppt.Drawing));
        var map = UsesMap.Contains(m) ? string.Concat(MapOf(m).Select(static p => $" {p.Key}=\"{p.Value}\"")) : Map;
        _package.SetText(m.Part, Page("p:sldMaster", "", "", background, shapes, $"<p:clrMap{map}/><p:sldLayoutIdLst/>{styles}"), Types + "slideMaster+xml");

        foreach (var l in m.Record.All(Ppt.NewLayout))
        {
            if (m.NewLayouts.ContainsKey(l.Instance) || PptModern.Read(l.Data) is not { Root.Name: "p:sldLayout" } layout) continue;
            var part = NewLayoutPart(m);
            if (layout.Whole(new PptPage(this, _package, part, m.Colors) { Master = m }, "p:sldLayout") is not { } text) continue;
            var places = new List<PptPlace>();
            var most = 1;
            foreach (var s in layout.Root.Descendants())
            {
                if (s.Name == "p:cNvPr") most = Math.Max(most, s.Int("id") ?? 0);
                if (s.Name is not ("p:sp" or "p:pic") || s.Children.FirstOrDefault()?.Path("p:nvPr", "p:ph") is not { } ph) continue;
                var type = ph["type"] is null or "obj" ? "" : ph["type"]!;
                var under = m.Places.Find(p => p.Suits(type));
                var frame = s.Path("p:spPr", "a:xfrm");
                var box = frame is null ? under?.Box ?? default : new PptBox(frame.Child("a:off")?.Long("x") ?? 0, frame.Child("a:off")?.Long("y") ?? 0, frame.Child("a:ext")?.Long("cx") ?? 0, frame.Child("a:ext")?.Long("cy") ?? 0);
                var added = PptLook.Read(s.Path("p:txBody", "a:lstStyle"), m.FontOf);
                var levels = under?.Levels ?? body;
                places.Add(new PptPlace(type, uint.TryParse(ph["idx"], CultureInfo.InvariantCulture, out var i) ? i : 0, ph["orient"] == "vert", box, [.. levels.Select((v, k) => v.With(added[k]))], ReadBody(s, under)));
            }
            // dates, footers and numbers are left out there
            var footers = new StringBuilder();
            foreach (var p in m.Places.Where(p => PptPlace.IsFooter(p.Type) && !places.Exists(o => o.Type == p.Type)))
            {
                var place = p with { Index = 1000 + p.Index };
                footers.Append(FooterXml(++most, place, "", ""));
                places.Add(place);
            }
            text = text.Replace("</p:spTree>", footers + "</p:spTree>", StringComparison.Ordinal);
            _package.SetText(part, text, Types + "slideLayout+xml");
            Add(m, part, "new" + l.Instance.S(), places, l.Instance);
        }
    }

    private static Dictionary<string, string> ReadBody(XElem shape, PptPlace? under) => PptShapes.ReadBody(shape.Path("p:txBody", "a:bodyPr"), under?.Body);

    private int _layouts;

    private string NewLayoutPart(PptMaster m)
    {
        var part = $"ppt/slideLayouts/slideLayout{(++_layouts).S()}.xml";
        _package.AddRel(part, "slideMaster", m.Part);
        return part;
    }

    private static PptLayout Add(PptMaster m, string part, string key, List<PptPlace> places, int number = -1)
    {
        var layout = new PptLayout(part, key, places);
        m.Layouts.Add(layout);
        if (number >= 0) m.NewLayouts[number] = layout;
        return layout;
    }

    private void WriteTitleMaster(PptMaster t)
    {
        var m = t.Main!;
        var part = NewLayoutPart(m);
        t.Part = part;
        var page = new PptPage(this, _package, part, t.Colors) { Master = t, OwnColors = !t.Colors.SequenceEqual(m.Colors) };
        var flags = t.Record.Child(Ppt.SlideAtom)?.Short(20) ?? 0;
        var background = (flags & 4) != 0 ? "" : Background(t.Record, page);
        var places = new List<PptPlace>();
        var used = new HashSet<string>(StringComparer.Ordinal);
        var index = 1u;
        var shapes = new PptShapes(page, (type, upright, box) =>
        {
            if (m.Places.Find(p => p.Suits(type)) is not { } under || !used.Add(type)) return null;
            var kind = type == "title" ? "ctrTitle" : type == "body" ? "subTitle" : type;
            return under with { Type = kind, Index = kind == "ctrTitle" ? 0 : PptPlace.IsFooter(kind) ? 10 + index++ : index++, Upright = upright, Box = default };
        }, static _ => null) { Making = places }.Write(t.Record.Child(Ppt.Drawing));
        _package.SetText(part, Page("p:sldLayout", " type=\"title\" preserve=\"1\"" + ((flags & 1) != 0 ? "" : " showMasterSp=\"0\""), _words.TitleSlide, background, shapes, Inherit), Types + "slideLayout+xml");
        t.TitleLayout = Add(m, part, "ctrTitle|subTitle", places);
        t.Places = places;
    }

    private void StandardLayouts(PptMaster m, long width, long height)
    {
        if (m.NewLayouts.Count > 0) return;
        var title = m.Places.Find(static p => p.Type == "title")?.Box ?? new PptBox(width / 20, height / 25, width * 9 / 10, height / 6);
        var body = m.Places.Find(static p => p.Type == "body")?.Box ?? new PptBox(width / 20, height / 4, width * 9 / 10, height * 2 / 3);
        var half = (body.Width - width / 60) / 2;
        if (!m.Layouts.Exists(static l => l.Key == "ctrTitle|subTitle"))
            MakeLayout(m, "ctrTitle|subTitle", "title", _words.TitleSlide, [("ctrTitle", false, new PptBox(width * 3 / 40, height * 31 / 100, width * 17 / 20, height * 21 / 100)), ("subTitle", false, new PptBox(width * 3 / 20, height * 57 / 100, width * 7 / 10, height / 4))]);
        MakeLayout(m, "title|", "obj", _words.TitleContent, [("title", false, title), ("", false, body)]);
        MakeLayout(m, "title||", "twoObj", _words.TwoContent, [("title", false, title), ("", false, body with { Width = half }), ("", false, body with { X = body.X + body.Width - half, Width = half })]);
        MakeLayout(m, "title", "titleOnly", _words.TitleOnly, [("title", false, title)]);
        MakeLayout(m, "", "blank", _words.Blank, []);
    }

    private PptLayout MakeLayout(PptMaster m, string key, string type, string name, List<(string Type, bool Upright, PptBox Box)> wanted)
    {
        var part = NewLayoutPart(m);
        var places = new List<PptPlace>();
        var sb = new StringBuilder();
        var (id, index) = (1, 0u);
        foreach (var (kind, upright, box) in wanted)
        {
            if (m.Places.Find(p => p.Suits(kind)) is not { } under) continue;
            // centered titles have styles of their own
            var styles = kind == "ctrTitle" ? m.Styles[6] : kind == "subTitle" ? m.Styles[5] : null;
            var levels = under.Levels;
            var list = "";
            if (styles is not null)
            {
                var own = LevelsOf(styles, new PptPage(this, _package, part, m.Colors) { Master = m }).Select((l, i) => l.Without(under.Levels[i])).ToArray();
                list = string.Concat(own.Select(static (l, i) => l.Level(i)));
                levels = [.. under.Levels.Select((l, i) => l.With(own[i]))];
            }
            var place = new PptPlace(kind, PptPlace.IsTitle(kind) ? 0 : ++index, upright, box, levels, under.Body);
            places.Add(place);
            var frame = box.Near(under.Box) ? "" : $"<a:xfrm><a:off x=\"{box.X.S()}\" y=\"{box.Y.S()}\"/><a:ext cx=\"{box.Width.S()}\" cy=\"{box.Height.S()}\"/></a:xfrm>";
            var words = PptPlace.IsTitle(kind) ? _words.Title : kind == "subTitle" ? _words.Subtitle : _words.Text;
            sb.Append($"<p:sp><p:nvSpPr><p:cNvPr id=\"{(++id).S()}\" name=\"Placeholder {(id - 1).S()}\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{place.Xml()}</p:nvPr></p:nvSpPr><p:spPr>{frame}</p:spPr><p:txBody><a:bodyPr{(upright ? " vert=\"eaVert\"" : "")}/>"
                + $"{(list.Length == 0 ? "<a:lstStyle/>" : $"<a:lstStyle>{list}</a:lstStyle>")}<a:p><a:r><a:rPr{Language(0)}/><a:t>{XmlText.Content(words)}</a:t></a:r></a:p></p:txBody></p:sp>");
        }
        var footer = 10u;
        foreach (var p in m.Places.Where(static p => PptPlace.IsFooter(p.Type)))
        {
            var place = p with { Index = footer++ };
            places.Add(place);
            sb.Append(FooterXml(++id, place, "", ""));
        }
        _package.SetText(part, Page("p:sldLayout", (type.Length == 0 ? "" : $" type=\"{type}\"") + " preserve=\"1\"", name, "", sb.ToString(), Inherit), Types + "slideLayout+xml");
        return Add(m, part, key, places);
    }

    /// <summary>A date, footer or number that looks like that of the master.</summary>
    private string FooterXml(int id, PptPlace place, string text, string shown)
    {
        var content = place.Type switch
        {
            "sldNum" => $"<a:fld id=\"{PptFields.Id("slidenum")}\" type=\"slidenum\"><a:rPr{Language(0)}/><a:t>{(shown.Length == 0 ? "‹#›" : shown)}</a:t></a:fld>",
            "dt" when text.StartsWith("datetime", StringComparison.Ordinal) => $"<a:fld id=\"{PptFields.Id(text)}\" type=\"{text}\"><a:rPr{Language(0)}/><a:t>{XmlText.Content(shown)}</a:t></a:fld>",
            _ => text.Length == 0 ? "" : $"<a:r><a:rPr{Language(0)}/><a:t>{XmlText.Content(text)}</a:t></a:r>",
        };
        return $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id.S()}\" name=\"Placeholder {(id - 1).S()}\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{place.Xml()}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{content}<a:endParaRPr{Language(0)}/></a:p></p:txBody></p:sp>";
    }

    private static void FinishMaster(PptMaster m)
    {
        if (m.Layouts.Count == 0) throw new InvalidDataException("A master without layouts.");
    }

    // ───────────── slides ─────────────

    private void WriteSlide(SlideEntry s, EscherRecord record, int shownNumber, int number, bool noFootersOnTitles, NotesMaster? notes)
    {
        var atom = record.Child(Ppt.SlideAtom);
        var masterId = atom?.Int(12) ?? 0;
        var master = _masters.Find(m => m.Id == masterId) ?? _masters.First(static m => m.Main is null);
        var main = master.Main ?? master;
        var flags = atom?.Short(20) ?? 7;
        var colors = (flags & 2) != 0 ? master.Colors : PptPage.ReadColors(record.Children.Find(static c => c.Is(Ppt.ColorScheme, 1)));
        var footers = record.Child(Ppt.HeadersFooters) ?? _footers;
        var page = new PptPage(this, _package, s.Part, colors) { Master = master, OwnColors = !colors.SequenceEqual(main.Colors), Number = shownNumber, Footer = footers?.String(2) ?? "", Header = footers?.String(1) ?? "" };

        var drawing = record.Child(Ppt.Drawing);
        var wanted = new List<(string Type, bool Upright, PptBox Box)>();
        var hasFooters = false;
        Scan(drawing?.Child(EscherRecord.Drawing), 0);
        var layout = LayoutFor(master, record, wanted);
        _package.AddRel(s.Part, "slideLayout", layout.Part);

        var free = layout.Places.ToList();
        var shapes = new PptShapes(page, (type, upright, box) =>
        {
            var place = free.Where(p => p.Suits(type)).OrderBy(p => p.Type == type ? 0 : 1).ThenBy(p => p.Box.Distance(box)).FirstOrDefault();
            if (place is not null)
            {
                free.Remove(place);
                return place;
            }
            // more of them than the layout has: it follows the master alone
            return main.Places.Find(p => p.Suits(type)) is { } under ? under with { Type = PptPlace.IsTitle(type) || PptPlace.IsFooter(type) ? type : "", Index = PptPlace.None } : null;
        }, i => Outline(s.Outline, i));
        var background = (flags & 4) != 0 ? "" : Background(record, page);
        var body = shapes.Write(drawing);

        // files from before 2007: the footers of the master show, filled with what the slide says
        if (!hasFooters && footers?.Child(Ppt.HeadersFootersAtom) is { } f && !(noFootersOnTitles && layout.Key.StartsWith("ctrTitle", StringComparison.Ordinal)))
        {
            var what = f.Short(2);
            var (field, today) = PptFields.Date(f.Short(0));
            foreach (var (type, on) in new[] { ("dt", (what & 1) != 0), ("ftr", (what & 0x20) != 0), ("sldNum", (what & 8) != 0) })
            {
                if (!on || free.Find(p => p.Type == type) is not { } place) continue;
                body += type switch
                {
                    "dt" => FooterXml(page.NewId(), place, (what & 2) != 0 ? field : footers.String(0), (what & 2) != 0 ? today : ""), "ftr" => FooterXml(page.NewId(), place, page.Footer, ""), _ => FooterXml(page.NewId(), place, "", shownNumber.S()),
                };
            }
        }

        var info = record.Child(Ppt.ShowInfo);
        var rest = Inherit + PptTransition.Write(info, page) + new PptTiming(page).Write(record);
        _package.SetText(s.Part, Page("p:sld", ((flags & 1) != 0 ? "" : " showMasterSp=\"0\"") + (PptTransition.IsHidden(info) ? " show=\"0\"" : ""), "", background, body, rest), Types + "slide+xml");
        WriteComments(record, page, number);
        if (notes is not null && atom?.Int(16) is { } notesId and not 0) WriteNotes(notes, notesId, page, number);

        void Scan(EscherRecord? r, int depth)
        {
            if (r is null || depth > 40) return;
            foreach (var c in r.Children)
            {
                if (c.Type == EscherRecord.Group) Scan(c, depth + 1);
                else if (c.Type == EscherRecord.Shape && c.Child(EscherRecord.ClientData) is { } data)
                {
                    if (data.Child(Ppt.NewFooterPlace) is not null) hasFooters = true;
                    if (data.Child(Ppt.Placeholder) is { } p && PptPlace.Of(p.Byte(4)) is { Type: { } type } found)
                    {
                        if (PptPlace.IsFooter(type)) hasFooters = true;
                        else if (type != "sldImg") wanted.Add((type, found.Upright, PptShapes.BoxOf(c)));
                    }
                }
            }
        }
    }

    /// <summary>The records of one text in the outline: from its header to the next one.</summary>
    private static List<EscherRecord>? Outline(List<EscherRecord> all, int number)
    {
        var from = -1;
        for (var i = 0; i < all.Count; i++)
        {
            if (all[i].Type != Ppt.TextHeader || number-- > 0) continue;
            from = i;
            break;
        }
        if (from < 0) return null;
        var to = all.FindIndex(from + 1, static r => r.Type == Ppt.TextHeader);
        return all[from..(to < 0 ? all.Count : to)];
    }

    /// <summary>The layout a slide belongs to: the one a newer version names, one with the same placeholders, or a new one.</summary>
    private PptLayout LayoutFor(PptMaster master, EscherRecord slide, List<(string Type, bool Upright, PptBox Box)> wanted)
    {
        var main = master.Main ?? master;
        if (slide.Child(Ppt.NewLayoutId) is { } named && main.NewLayouts.TryGetValue(named.Short(4), out var known)) return known;
        // a slide of the master for titles shows what that has, whatever its placeholders are
        if (master.TitleLayout is { } title) return title;
        var kinds = wanted.Select(static w => (Type: PptPlace.IsTitle(w.Type) || w.Type == "subTitle" ? w.Type : "", w.Upright, w.Box)).OrderBy(static w => w.Type switch { "title" or "ctrTitle" => 0, _ => 1 }).ToList();
        var key = string.Join('|', kinds.Select(static k => k.Type + (k.Upright ? "^" : "")));
        if (main.Layouts.Find(l => l.Key == key) is { } same) return same;
        if (main.Layouts.Count < 500) return MakeLayout(main, key, "", $"{_words.Own} {(main.Layouts.Count + 1).S()}", kinds);
        return main.Layouts[0];
    }

    // ───────────── notes ─────────────

    private sealed record NotesMaster(string Part, List<PptPlace> Places, uint[] Colors, Dictionary<int, int> Persist);

    private NotesMaster? NotesOf(EscherRecord atom)
    {
        var persist = new Dictionary<int, int>();
        foreach (var r in _document.Children.Find(static c => c.Is(Ppt.SlideList, 2))?.All(Ppt.SlidePersist) ?? []) persist.TryAdd(r.Int(12), r.Int(0));
        var record = _file.Object(atom.Int(24));
        if (record?.Type != Ppt.Notes) return null;
        const string part = "ppt/notesMasters/notesMaster1.xml";
        var first = _masters.First(static m => m.Main is null);
        var colors = PptPage.ReadColors(record.Children.Find(static c => c.Is(Ppt.ColorScheme, 1)));
        var master = new PptMaster { Id = 0, Record = record, Colors = colors, Styles = first.Styles };
        master.ReadOptions();
        var page = new PptPage(this, _package, part, colors) { Master = master };
        var levels = LevelsOf(StylesOf(first, PptTextType.Notes), page);
        var places = new List<PptPlace>();
        var index = 0u;
        var shapes = new PptShapes(page, (type, upright, box) => places.Exists(p => p.Type == type) ? null : new PptPlace(type, index++, upright, box, type == "body" ? levels : DefaultLevels, []), static _ => null) { Making = places }.Write(record.Child(Ppt.Drawing));
        var background = Background(record, page);
        var theme = $"ppt/theme/theme{(_masters.Count(static m => m.Main is null) + 1).S()}.xml";
        _package.SetText(theme, PptTheme.Write(_words.Theme, colors, first.MajorFont, first.MinorFont), ThemeType);
        _package.AddRel(part, "theme", theme);
        _package.SetText(part, Page("p:notesMaster", "", "", background, shapes, $"<p:clrMap{Map}/><p:notesStyle>{string.Concat(levels.Select(static (l, i) => l.Level(i)))}</p:notesStyle>"), Types + "notesMaster+xml");
        return new NotesMaster(part, places, colors, persist);
    }

    private void WriteNotes(NotesMaster notes, int id, PptPage slide, int number)
    {
        if (!notes.Persist.TryGetValue(id, out var persist) || _file.Object(persist) is not { Type: Ppt.Notes } record) return;
        var part = $"ppt/notesSlides/notesSlide{number.S()}.xml";
        var page = new PptPage(this, _package, part, notes.Colors) { Master = slide.Master, Number = slide.Number };
        _package.AddRel(part, "notesMaster", notes.Part);
        _package.AddRel(part, "slide", slide.Part);
        var free = notes.Places.ToList();
        var shapes = new PptShapes(page, (type, _, _) =>
        {
            var place = free.Find(p => p.Type == type);
            if (place is not null) free.Remove(place);
            return place;
        }, static _ => null).Write(record.Child(Ppt.Drawing));
        _package.SetText(part, Page("p:notes", "", "", "", shapes, Inherit), Types + "notesSlide+xml");
        _package.AddRel(slide.Part, "notesSlide", part);
    }

    // ───────────── comments ─────────────

    private readonly List<(string Name, string Initials, int Last)> _authors = [];

    private void WriteComments(EscherRecord slide, PptPage page, int number)
    {
        var sb = new StringBuilder();
        foreach (var c in slide.Added("___PPT10").Where(static r => r.Type == Ppt.Comment).Take(10_000))
        {
            if (c.Child(Ppt.CommentAtom) is not { } atom) continue;
            string name = c.String(0), initials = c.String(2);
            var author = _authors.FindIndex(a => a.Name == name && a.Initials == initials);
            if (author < 0)
            {
                author = _authors.Count;
                _authors.Add((name, initials, 0));
            }
            var index = _authors[author].Last + 1;
            _authors[author] = (name, initials, index);
            int year = atom.Short(4), month = atom.Short(6), day = atom.Short(10), hour = atom.Short(12), minute = atom.Short(14), second = atom.Short(16);
            var time = year is >= 1980 and < 3000 && month is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(year, month) && hour < 24 && minute < 60 && second < 60
                ? $" dt=\"{new DateTime(year, month, day, hour, minute, second):yyyy-MM-ddTHH:mm:ss}\"" : "";
            sb.Append($"<p:cm authorId=\"{author.S()}\"{time} idx=\"{index.S()}\"><p:pos x=\"{atom.Int(20).S()}\" y=\"{atom.Int(24).S()}\"/><p:text>{XmlText.Content(c.String(1))}</p:text></p:cm>");
        }
        if (sb.Length == 0) return;
        var part = $"ppt/comments/comment{number.S()}.xml";
        _package.SetText(part, Declaration + $"<p:cmLst{Root}>{sb}</p:cmLst>", Types + "comments+xml");
        _package.AddRel(page.Part, "comments", part);
    }

    private void WriteAuthors()
    {
        if (_authors.Count == 0) return;
        _package.SetText("ppt/commentAuthors.xml", Declaration + $"<p:cmAuthorLst{Root}>{string.Concat(_authors.Select(static (a, i) => $"<p:cmAuthor id=\"{i.S()}\" name=\"{XmlText.Attr(a.Name)}\" initials=\"{XmlText.Attr(a.Initials)}\" lastIdx=\"{a.Last.S()}\" clrIdx=\"{i.S()}\"/>"))}</p:cmAuthorLst>", Types + "commentAuthors+xml");
        _package.AddRel(Main, "commentAuthors", "ppt/commentAuthors.xml");
    }
}
