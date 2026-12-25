using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>One slide being written.</summary>
public sealed class Slide(Deck deck, Links links, LayoutSpec layout) : ShapeTree(deck, links)
{
    public LayoutSpec Layout { get; } = layout;

    /// <summary>The creation id of the slide, which threaded comments point at.</summary>
    public int CreationValue { get; } = deck.NewNumber();

    /// <summary>Ready p:bg element, null = the background of the layout.</summary>
    public string? Background { get; set; }

    public bool Hidden { get; set; }

    public bool HideMasterShapes { get; set; }

    /// <summary>a:overrideClrMapping attributes, null = the colors of the master.</summary>
    public string? ColorMap { get; set; }

    public string Transition { get; set; } = "";

    public string Timing { get; set; } = "";

    /// <summary>Speaker notes as marked-up lines.</summary>
    public string? Notes { get; set; }

    public List<Comment> Comments { get; } = [];

    private Holder Find(uint? idx, params string[] types) => Layout.Holders.FirstOrDefault(h => types.Contains(h.Type) || (idx is not null && h.Idx == idx)) ?? throw new InvalidOperationException($"Layout {Layout.En} has no placeholder {idx} {string.Join(',', types)}.");

    /// <summary>The title; an empty text leaves an empty placeholder.</summary>
    public int Title(string text, string bodyPr = "<a:bodyPr/>", (double X, double Y, double W, double H)? box = null) => Fill(Find(null, "title", "ctrTitle"), text.StartsWith("<a:p", StringComparison.Ordinal) ? text : Txt.P(text), bodyPr, box);

    /// <summary>Text in the placeholder with this index: marked-up lines or ready paragraphs.</summary>
    public int Body(uint idx, string text, string bodyPr = "<a:bodyPr/>", (double X, double Y, double W, double H)? box = null, string list = "<a:lstStyle/>", string look = "") => Fill(Find(idx), text.StartsWith("<a:p", StringComparison.Ordinal) ? text : Txt.Lines(text), bodyPr, box, list, look);

    private int Fill(Holder h, string text, string bodyPr, (double X, double Y, double W, double H)? box, string list = "<a:lstStyle/>", string look = "") => Add(id =>
        $"<p:sp><p:nvSpPr>{CNvPr(id, $"{(Polish ? h.Pl : h.En)} {id - 1}")}<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{(h with { Prompt = null }).Ph}</p:nvPr></p:nvSpPr><p:spPr>{(box is { } b ? Xt.Xfrm(b.X, b.Y, b.W, b.H) : "")}{look}</p:spPr><p:txBody>{bodyPr}{list}{text}</p:txBody></p:sp>");

    /// <summary>p:nvPr naming a placeholder, for a picture, table or chart that fills it.</summary>
    public string In(uint idx) => $"<p:nvPr>{Find(idx).Ph}</p:nvPr>";

    /// <summary>A picture in the picture placeholder: place and size come from the layout.</summary>
    public int PictureIn(uint idx, byte[] data, string extension, string alt, string crop = "")
    {
        var rid = Links.Add("image", Deck.Parts.Media(data, extension));
        return Add(id => $"<p:pic><p:nvPicPr>{CNvPr(id, $"{(Polish ? Find(idx).Pl : Find(idx).En)} {id - 1}", alt)}<p:cNvPicPr><a:picLocks noGrp=\"1\" noChangeAspect=\"1\"/></p:cNvPicPr>{In(idx)}</p:nvPicPr>{BlipFill(rid, "", crop)}<p:spPr/></p:pic>");
    }

    /// <summary>Date (null = none, "auto" = a field), footer text and slide number.</summary>
    public void Footer(string? date, string? footer, bool number)
    {
        if (date is not null)
            Foot("dt", 10, "half", "Symbol zastępczy daty", "Date Placeholder", date == "auto" ? $"<a:p><a:fld id=\"{Deck.NewGuid()}\" type=\"datetime1\"><a:rPr lang=\"{Txt.Lang}\"/><a:t>23.12.2026</a:t></a:fld><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>" : Txt.P(date));
        if (footer is not null) Foot("ftr", 11, "quarter", "Symbol zastępczy stopki", "Footer Placeholder", Txt.P(footer));
        if (number) Foot("sldNum", 12, "quarter", "Symbol zastępczy numeru slajdu", "Slide Number Placeholder", $"<a:p><a:fld id=\"{Deck.NewGuid()}\" type=\"slidenum\"><a:rPr lang=\"{Txt.Lang}\"/><a:t>{Deck.FirstNumber + Deck.Slides.IndexOf(this)}</a:t></a:fld><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
    }

    private void Foot(string type, uint idx, string size, string pl, string en, string text) =>
        MasterXml.AddHolder(this, new Holder(type, idx, pl, en) { Size = size }, Polish, text);

    public string ToXml() => $"{Ns.Head}<p:sld {Ns.Apr}{(HideMasterShapes ? " showMasterSp=\"0\"" : "")}{(Hidden ? " show=\"0\"" : "")}><p:cSld>{Background}<p:spTree>{MasterXml.TreeHead}{Content}</p:spTree>{Deck.CreationId(CreationValue)}</p:cSld><p:clrMapOvr>{(ColorMap is null ? "<a:masterClrMapping/>" : $"<a:overrideClrMapping {ColorMap}/>")}</p:clrMapOvr>{Transition}{Timing}</p:sld>";
}

/// <summary>A comment with answers. Modern files keep it as a thread on a shape or the slide, old ones as separate notes.</summary>
public sealed record Comment(int Author, string Text, double X, double Y, (int Author, string Text)[] Replies)
{
    /// <summary>The commented shape, 0 = the whole slide.</summary>
    public int Shape { get; init; }

    public bool Resolved { get; init; }
}

/// <summary>A whole presentation: masters, slides and everything around them.</summary>
public sealed class Deck
{
    private readonly Random _random;
    private readonly List<(MasterSpec Spec, LayoutSpec[] Layouts, int FirstLayout)> _masters = [];
    private int _charts, _arts;

    public Deck(string name, string title, string lang = "pl-PL", double width = 960, double height = 540, params MasterSpec[] masters)
    {
        (Name, Title, Lang, Width, Height) = (name, title, lang, width, height);
        Txt.Lang = lang;
        var seed = 17;
        foreach (var c in name) seed = unchecked(seed * 31 + c);
        _random = new Random(seed);
        var next = 1;
        foreach (var m in masters.Length > 0 ? masters : [new MasterSpec()])
        {
            var layouts = m.Layouts ?? MasterXml.Usual(width, height);
            _masters.Add((m, layouts, next));
            next += layouts.Length;
        }
    }

    public string Name { get; }

    public string Title { get; }

    public string Lang { get; }

    public double Width { get; }

    public double Height { get; }

    /// <summary>What the deck is for, one line of the index.</summary>
    public string About { get; init; } = "";

    /// <summary>File name extension: pptx, potx, ppsx, pptm.</summary>
    public string Kind { get; init; } = "pptx";

    /// <summary>Written like PowerPoint 2007: no extensions of later versions.</summary>
    public bool Legacy { get; init; }

    public int FirstNumber { get; init; } = 1;

    public bool HideNumberOnTitle { get; init; }

    public bool Rtl { get; init; }

    public bool ModernComments { get; init; }

    public bool WithHandout { get; init; }

    public string[] Authors { get; init; } = ["Autor Testowy", "Test Author"];

    public Parts Parts { get; } = new();

    public List<Slide> Slides { get; } = [];

    /// <summary>Sections: name and number of slides; together they hold every slide.</summary>
    public List<(string Name, int Count)> Sections { get; } = [];

    /// <summary>Ids of the table styles used, written into tableStyles.xml with their definition when it is known.</summary>
    public HashSet<string> TableStyles { get; } = [];

    /// <summary>Slide show settings, a ready p:showPr.</summary>
    public string Show { get; init; } = "";

    public string NewGuid()
    {
        var b = new byte[16];
        _random.NextBytes(b);
        b[7] = (byte)((b[7] & 0x0F) | 0x40);
        b[8] = (byte)((b[8] & 0x3F) | 0x80);
        return "{" + new Guid(b).ToString().ToUpperInvariant() + "}";
    }

    public int NewNumber() => _random.Next(1, int.MaxValue);

    public string CreationId(int? value = null) => Legacy ? "" : $"<p:extLst><p:ext uri=\"{{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}}\"><p14:creationId xmlns:p14=\"{Ns.P14}\" val=\"{value ?? NewNumber()}\"/></p:ext></p:extLst>";

    /// <summary>A new slide on a layout given by its type ("obj") or English name.</summary>
    public Slide Slide(string layout, int master = 0)
    {
        var (_, layouts, first) = _masters[master];
        var at = Array.FindIndex(layouts, l => l.Type == layout || l.En == layout);
        if (at < 0) throw new InvalidOperationException($"No layout {layout}.");
        var links = new Links();
        links.Add("slideLayout", $"ppt/slideLayouts/slideLayout{first + at}.xml");
        var slide = new Slide(this, links, layouts[at]);
        Slides.Add(slide);
        return slide;
    }

    public string AddChart(ChartSpec chart)
    {
        var n = ++_charts;
        var part = $"ppt/charts/chart{n}.xml";
        var links = new Links();
        var book = $"ppt/embeddings/Microsoft_Excel_Worksheet{(n == 1 ? "" : (n - 1).ToString())}.xlsx";
        Parts.Add(book, chart.Workbook(), null);
        var rid = links.Add("package", book);
        Parts.Add(part, chart.ToXml(rid), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", links);
        return part;
    }

    public (string Dm, string Lo, string Qs, string Cs) AddSmartArt(ShapeTree on, SmartArtSpec art, double w, double h)
    {
        var n = ++_arts;
        const string type = "application/vnd.openxmlformats-officedocument.drawingml.";
        // The drawing is linked from the slide; the data part names that link.
        var drawing = on.Links.Add("http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", $"ppt/diagrams/drawing{n}.xml");
        var (data, picture) = art.Write(this, drawing, w, h);
        Parts.Add($"ppt/diagrams/data{n}.xml", data, type + "diagramData+xml");
        Parts.Add($"ppt/diagrams/layout{n}.xml", art.LayoutXml(), type + "diagramLayout+xml");
        Parts.Add($"ppt/diagrams/quickStyle{n}.xml", SmartArtSpec.StyleXml(), type + "diagramStyle+xml");
        Parts.Add($"ppt/diagrams/colors{n}.xml", SmartArtSpec.ColorsXml(), type + "diagramColors+xml");
        Parts.Add($"ppt/diagrams/drawing{n}.xml", picture, "application/vnd.ms-office.drawingml.diagramDrawing+xml");
        return (on.Links.Add("diagramData", $"ppt/diagrams/data{n}.xml"), on.Links.Add("diagramLayout", $"ppt/diagrams/layout{n}.xml"), on.Links.Add("diagramQuickStyle", $"ppt/diagrams/quickStyle{n}.xml"), on.Links.Add("diagramColors", $"ppt/diagrams/colors{n}.xml"));
    }

    public byte[] Build()
    {
        var root = new Links();
        root.Add("officeDocument", "ppt/presentation.xml");
        root.Add("http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
        root.Add("extended-properties", "docProps/app.xml");
        Parts.AddLinks("", root);

        var main = new Links();
        var themes = 0;
        var masterIds = new StringBuilder();
        var id = 2147483648u;
        for (var m = 0; m < _masters.Count; m++)
        {
            var (spec, layouts, first) = _masters[m];
            var masterPart = $"ppt/slideMasters/slideMaster{m + 1}.xml";
            masterIds.Append($"<p:sldMasterId id=\"{id++}\" r:id=\"{main.Add("slideMaster", masterPart)}\"/>");
            var links = new Links();
            var listed = new List<(uint, string)>();
            for (var i = 0; i < layouts.Length; i++)
            {
                var part = $"ppt/slideLayouts/slideLayout{first + i}.xml";
                var own = new Links();
                own.Add("slideMaster", masterPart);
                Parts.Add(part, MasterXml.Layout(this, layouts[i], own), Ns.Pml + "slideLayout+xml", own);
                listed.Add((id++, links.Add("slideLayout", part)));
            }
            links.Add("theme", $"ppt/theme/theme{++themes}.xml");
            Parts.Add(masterPart, MasterXml.Master(this, spec, links, listed), Ns.Pml + "slideMaster+xml", links);
            Parts.Add($"ppt/theme/theme{themes}.xml", ThemeXml.Write(spec.Theme), "application/vnd.openxmlformats-officedocument.theme+xml");
        }

        var slideIds = new StringBuilder();
        for (var i = 0; i < Slides.Count; i++) slideIds.Append($"<p:sldId id=\"{256 + i}\" r:id=\"{main.Add("slide", SlidePart(i))}\"/>");

        // Parts shared by the notes of all slides.
        string notesIds = "", handoutIds = "";
        if (Slides.Any(s => s.Notes is not null))
        {
            notesIds = $"<p:notesMasterIdLst><p:notesMasterId r:id=\"{main.Add("notesMaster", "ppt/notesMasters/notesMaster1.xml")}\"/></p:notesMasterIdLst>";
            WithTheme("ppt/notesMasters/notesMaster1.xml", MasterXml.Notes(this), Ns.Pml + "notesMaster+xml", ref themes);
        }
        if (WithHandout)
        {
            handoutIds = $"<p:handoutMasterIdLst><p:handoutMasterId r:id=\"{main.Add("handoutMaster", "ppt/handoutMasters/handoutMaster1.xml")}\"/></p:handoutMasterIdLst>";
            WithTheme("ppt/handoutMasters/handoutMaster1.xml", MasterXml.Handout(this), Ns.Pml + "handoutMaster+xml", ref themes);
        }

        var authors = Slides.Any(s => s.Comments.Count > 0);
        var notes = 0;
        for (var i = 0; i < Slides.Count; i++)
        {
            var s = Slides[i];
            if (s.Notes is { } text)
            {
                var part = $"ppt/notesSlides/notesSlide{++notes}.xml";
                var own = new Links();
                own.Add("notesMaster", "ppt/notesMasters/notesMaster1.xml");
                own.Add("slide", SlidePart(i));
                Parts.Add(part, NotesXml(text, FirstNumber + i), Ns.Pml + "notesSlide+xml", own);
                s.Links.Add("notesSlide", part);
            }
            if (s.Comments.Count > 0)
            {
                var part = ModernComments ? $"ppt/comments/modernComment_{256 + i:X}_{_random.Next(0x10000, int.MaxValue):X}.xml" : $"ppt/comments/comment{i + 1}.xml";
                Parts.Add(part, ModernComments ? CommentXml.Modern(this, s, 256 + i) : CommentXml.Classic(this, s, i), ModernComments ? "application/vnd.ms-powerpoint.comments+xml" : Ns.Pml + "comments+xml");
                s.Links.Add(ModernComments ? "http://schemas.microsoft.com/office/2018/10/relationships/comments" : "comments", part);
            }
            Parts.Add(SlidePart(i), s.ToXml(), Ns.Pml + "slide+xml", s.Links);
        }
        if (authors)
        {
            var part = ModernComments ? "ppt/authors.xml" : "ppt/commentAuthors.xml";
            Parts.Add(part, ModernComments ? CommentXml.ModernAuthors(this) : CommentXml.ClassicAuthors(this), ModernComments ? "application/vnd.ms-powerpoint.authors+xml" : Ns.Pml + "commentAuthors+xml");
            main.Add(ModernComments ? "http://schemas.microsoft.com/office/2018/10/relationships/authors" : "commentAuthors", part);
        }

        main.Add("presProps", "ppt/presProps.xml");
        main.Add("viewProps", "ppt/viewProps.xml");
        main.Add("theme", "ppt/theme/theme1.xml");
        main.Add("tableStyles", "ppt/tableStyles.xml");
        if (Kind == "pptm")
        {
            Parts.Add("ppt/vbaProject.bin", Art.DummyVba(), null);
            main.Add("http://schemas.microsoft.com/office/2006/relationships/vbaProject", "ppt/vbaProject.bin");
        }

        var ext = new StringBuilder();
        if (Sections.Count > 0)
        {
            ext.Append($"<p:ext uri=\"{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}\"><p14:sectionLst xmlns:p14=\"{Ns.P14}\">");
            var at = 256;
            foreach (var (name, count) in Sections)
                ext.Append($"<p14:section name=\"{Xt.Esc(name)}\" id=\"{NewGuid()}\"><p14:sldIdLst>{string.Concat(Enumerable.Range(0, count).Select(_ => $"<p14:sldId id=\"{at++}\"/>"))}</p14:sldIdLst></p14:section>");
            ext.Append("</p14:sectionLst></p:ext>");
        }
        if (!Legacy) ext.Append($"<p:ext uri=\"{{EFAFB233-063F-42B5-8137-9DF3F51BA10A}}\"><p15:sldGuideLst xmlns:p15=\"{Ns.P15}\"><p15:guide id=\"1\" orient=\"horz\" pos=\"{(int)(Height * 4)}\" userDrawn=\"1\"><p15:clr><a:srgbClr val=\"A4A3A4\"/></p15:clr></p15:guide><p15:guide id=\"2\" pos=\"{(int)(Width * 4)}\" userDrawn=\"1\"><p15:clr><a:srgbClr val=\"A4A3A4\"/></p15:clr></p15:guide></p15:sldGuideLst></p:ext>");
        var sizeType = (Width, Height) switch { (720, 540) => " type=\"screen4x3\"", _ => "" };
        var levels = MasterXml.PlainLevels(" algn=\"l\" defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"");
        var content = Kind switch { "potx" => "template", "ppsx" => "slideshow", _ => "presentation" };
        Parts.Add("ppt/presentation.xml", $"{Ns.Head}<p:presentation {Ns.Apr}{(FirstNumber == 1 ? "" : $" firstSlideNum=\"{FirstNumber}\"")}{(HideNumberOnTitle ? " showSpecialPlsOnTitleSld=\"0\"" : "")}{(Rtl ? " rtl=\"1\"" : "")} saveSubsetFonts=\"1\"{(Legacy ? "" : " autoCompressPictures=\"0\"")}><p:sldMasterIdLst>{masterIds}</p:sldMasterIdLst>{notesIds}{handoutIds}{(Slides.Count == 0 ? "" : $"<p:sldIdLst>{slideIds}</p:sldIdLst>")}<p:sldSz cx=\"{Xt.Emu(Width)}\" cy=\"{Xt.Emu(Height)}\"{sizeType}/><p:notesSz cx=\"6858000\" cy=\"9144000\"/><p:defaultTextStyle>{levels}</p:defaultTextStyle>{(ext.Length == 0 ? "" : $"<p:extLst>{ext}</p:extLst>")}</p:presentation>",
            Kind == "pptm" ? "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml" : $"{Ns.Pml}{content}.main+xml", main);

        Parts.Add("ppt/presProps.xml", $"{Ns.Head}<p:presentationPr {Ns.Apr}>{Show}{(Legacy ? "" : $"<p:extLst><p:ext uri=\"{{E76CE94A-603C-4142-B9EB-6D1370010A27}}\"><p14:discardImageEditData xmlns:p14=\"{Ns.P14}\" val=\"0\"/></p:ext><p:ext uri=\"{{D31A062A-798A-4329-ABDD-BBA856620510}}\"><p14:defaultImageDpi xmlns:p14=\"{Ns.P14}\" val=\"32767\"/></p:ext><p:ext uri=\"{{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}}\"><p15:chartTrackingRefBased xmlns:p15=\"{Ns.P15}\" val=\"1\"/></p:ext></p:extLst>")}</p:presentationPr>", Ns.Pml + "presProps+xml");
        Parts.Add("ppt/viewProps.xml", $"{Ns.Head}<p:viewPr {Ns.Apr}><p:normalViewPr><p:restoredLeft sz=\"15620\"/><p:restoredTop sz=\"94660\"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr snapToGrid=\"0\"><p:cViewPr varScale=\"1\"><p:scale><a:sx n=\"104\" d=\"100\"/><a:sy n=\"104\" d=\"100\"/></p:scale><p:origin x=\"114\" y=\"252\"/></p:cViewPr><p:guideLst/></p:cSldViewPr></p:slideViewPr><p:notesTextViewPr><p:cViewPr><p:scale><a:sx n=\"1\" d=\"1\"/><a:sy n=\"1\" d=\"1\"/></p:scale><p:origin x=\"0\" y=\"0\"/></p:cViewPr></p:notesTextViewPr><p:gridSpacing cx=\"72008\" cy=\"72008\"/></p:viewPr>", Ns.Pml + "viewProps+xml");
        Parts.Add("ppt/tableStyles.xml", $"{Ns.Head}<a:tblStyleLst xmlns:a=\"{Ns.A}\" def=\"{TableSpec.Medium2}\">{string.Concat(TableStyles.Select(TableStyleXml.Definition))}</a:tblStyleLst>", Ns.Pml + "tableStyles+xml");

        Parts.Add("docProps/core.xml", $"{Ns.Head}<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:title>{Xt.Esc(Title)}</dc:title><dc:creator>{Authors[0]}</dc:creator><cp:lastModifiedBy>{Authors[0]}</cp:lastModifiedBy><cp:revision>1</cp:revision><dcterms:created xsi:type=\"dcterms:W3CDTF\">2026-12-01T08:00:00Z</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">2026-12-23T10:00:00Z</dcterms:modified></cp:coreProperties>", "application/vnd.openxmlformats-package.core-properties+xml");
        var format = (Width, Height) switch { (960, 540) => Lang.StartsWith("pl", StringComparison.Ordinal) ? "Panoramiczny" : "Widescreen", (720, 540) => "On-screen Show (4:3)", _ => "Custom" };
        Parts.Add("docProps/app.xml", $"{Ns.Head}<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><TotalTime>12</TotalTime><Words>0</Words><Application>Microsoft Office PowerPoint</Application><PresentationFormat>{format}</PresentationFormat><Paragraphs>0</Paragraphs><Slides>{Slides.Count}</Slides><Notes>{notes}</Notes><HiddenSlides>{Slides.Count(s => s.Hidden)}</HiddenSlides><MMClips>0</MMClips><ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>{(Legacy ? "12.0000" : "16.0000")}</AppVersion></Properties>", "application/vnd.openxmlformats-officedocument.extended-properties+xml");
        return Parts.ToZip();
    }

    public static string SlidePart(int index) => $"ppt/slides/slide{index + 1}.xml";

    private void WithTheme(string part, string xml, string type, ref int themes)
    {
        var links = new Links();
        links.Add("theme", $"ppt/theme/theme{++themes}.xml");
        Parts.Add(part, xml, type, links);
        Parts.Add($"ppt/theme/theme{themes}.xml", ThemeXml.Write(ThemeSpec.Office2013), "application/vnd.openxmlformats-officedocument.theme+xml");
    }

    private string NotesXml(string text, int number)
    {
        var pl = Lang.StartsWith("pl", StringComparison.Ordinal);
        var tree = new ShapeTree(this, new Links());
        tree.Add(id => $"<p:sp><p:nvSpPr>{tree.CNvPr(id, (pl ? "Symbol zastępczy obrazu slajdu " : "Slide Image Placeholder ") + (id - 1))}<p:cNvSpPr><a:spLocks noGrp=\"1\" noRot=\"1\" noChangeAspect=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"sldImg\"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>");
        MasterXml.AddHolder(tree, new Holder("body", 1, "Symbol zastępczy notatek", "Notes Placeholder"), pl, Txt.Lines(text));
        MasterXml.AddHolder(tree, new Holder("sldNum", 5, "Symbol zastępczy numeru slajdu", "Slide Number Placeholder") { Size = "quarter" }, pl, $"<a:p><a:fld id=\"{NewGuid()}\" type=\"slidenum\"><a:rPr lang=\"{Txt.Lang}\"/><a:t>{number}</a:t></a:fld><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
        return $"{Ns.Head}<p:notes {Ns.Apr}><p:cSld><p:spTree>{MasterXml.TreeHead}{tree.Content}</p:spTree>{CreationId()}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>";
    }
}
