using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>
/// Slide sizes, placeholders of layouts and footers of new slides next to what PowerPoint makes of the same deck. The deck is made here
/// (BN_SLIDES_OUT, "setup-base"), PowerPoint's results come from powerpoint-ref.ps1 -Setup.
/// </summary>
public sealed class PowerPointSetupTests
{
    internal static byte[] Base()
    {
        using var package = NewPresentation.Create();
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        var layouts = e.Presentation.Masters[0].Layouts;
        void Write(string part, int shape, string text)
        {
            e.Select(new TextPosition(new TextRef(part, shape), 0, 0));
            e.TypeText(text);
        }
        var first = e.Presentation.Slides[0].Part;
        Write(first, 2, "Title of the deck");
        Write(first, 3, "Subtitle");
        // placeholders: one follows its layout, one has a place and a size of letters of its own
        var second = e.AddSlide(1, layouts.First(static l => l.LayoutType == "obj").Part);
        Write(second, 2, "Follows the layout");
        Write(second, 3, "First\rSecond");
        e.SelectShapes(3);
        e.Format(new TextFormat { Size = 20 });
        e.SetBoxes(new Dictionary<int, ShapeBox> { [3] = new(2000000, 2000000, 6000000, 3000000) });
        // shapes of every kind, places easy to calculate with
        e.AddSlide(2, layouts.First(static l => l.LayoutType == "blank").Part);
        var box = e.AddShape("roundRect", new ShapeBox(1000000, 1000000, 2000000, 1000000));
        e.TypeText("Box");
        e.SelectShapes(box);
        e.Format(new TextFormat { Size = 24 });
        e.SetLine(new LineSpec { Width = 6 });
        var turned = e.AddShape("rect", new ShapeBox(4000000, 1000000, 2000000, 1000000));
        e.SelectShapes(turned);
        e.RotateShapes(90);
        var a = e.AddShape("ellipse", new ShapeBox(8000000, 500000, 1000000, 1000000));
        var b = e.AddShape("ellipse", new ShapeBox(10000000, 1500000, 1000000, 500000));
        e.SelectShapes(a, b);
        e.GroupShapes();
        e.AddPicture(TestPicture.Png(400, 200), new ShapeBox(1000000, 3000000, 3000000, 1500000));
        e.AddConnector("straightConnector1", (5000000, 3000000), (7000000, 4000000));
        e.AddTable(new TableData([[new CellData("a"), new CellData("b")], [new CellData("c"), new CellData("d")]]), new ShapeBox(7500000, 3000000, 4000000, 800000));
        e.AddTextBox(new ShapeBox(1000000, 5500000, 3000000, 0));
        e.TypeText("Free text");
        // a chart and a picture over the whole slide
        e.AddSlide(3, layouts.First(static l => l.LayoutType == "titleOnly").Part);
        e.AddChart(new BetterNotepad.Office.Charts.ChartSpec(), new ShapeBox(2000000, 2000000, 6000000, 4000000));
        e.AddSlide(4, layouts.First(static l => l.LayoutType == "blank").Part);
        e.AddPicture(TestPicture.Png(320, 180), new ShapeBox(0, 0, 12192000, 6858000));
        return SlideDump.RoundTrip(e);
    }

    /// <summary>The same on a slide of half the size: from there everything grows.</summary>
    internal static byte[] Small()
    {
        using var package = OfficePackage.Open(Base());
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        e.SetSlideSize(6096000, 3429000, SizeScaling.EnsureFit);
        return SlideDump.RoundTrip(e);
    }

    [Fact]
    public void TheDecksForPowerPoint()
    {
        Handout.Give("setup-base", Base());
        Handout.Give("setup-small", Small());
    }

    /// <summary>Where PowerPoint's results are: in the corpus, or in the folder BN_SLIDES_SETUP.</summary>
    private static string? References => Environment.GetEnvironmentVariable("BN_SLIDES_SETUP") is { Length: > 0 } own ? own
        : Path.GetDirectoryName(SlideSamples.CorpusFiles().FirstOrDefault()) is { } pptx && Path.Combine(pptx, "..", "ref", "setup") is var f && Directory.Exists(f) ? f : null;

    /// <summary>PowerPoint's result of one try with a deck; null where there is none.</summary>
    internal static string? Reference(string deck, string what) => References is { } folder && Path.Combine(folder, deck, $"{deck}-{what}.pptx") is var f && File.Exists(f) ? f : null;

    public static TheoryData<string, string> Sizes()
    {
        var data = new TheoryData<string, string>();
        foreach (var deck in new[] { "setup-base", "setup-small", "08-text-stress", "09-themes-masters" })
            foreach (var size in new[] { "4x3", "a4", "16x9", "16x10", "narrower", "wider", "lower" }) data.Add(deck, size);
        return data;
    }

    /// <summary>
    /// Every place and size of letters after "ensure fit". Not taken over: text of tables (PowerPoint makes 13.5 pt to 10 pt) and free text
    /// when both sides change (it is scaled twice there, 18 to 10.1 pt). Boxes as large as their text PowerPoint measures itself.
    /// </summary>
    [Theory, MemberData(nameof(Sizes))]
    public void AnotherSizeAsInPowerPoint(string deck, string size)
    {
        if (References is not { } folder || !File.Exists(Path.Combine(folder, deck, $"{deck}-size-{size}.pptx"))) return;
        var file = deck == "setup-base" ? Base() : deck == "setup-small" ? Small() : File.ReadAllBytes(SlideSamples.CorpusFiles().First(f => Path.GetFileNameWithoutExtension(f) == deck));
        using var package = OfficePackage.Open(file);
        using var theirs = OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, deck, $"{deck}-size-{size}.pptx")));
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var wanted = PresentationReader.Read(theirs);
        var was = editor.Presentation.SlideSize;
        editor.SetSlideSize(wanted.SlideSize.Width, wanted.SlideSize.Height, SizeScaling.EnsureFit);
        var ours = editor.Presentation;
        var bothSides = was.Width != wanted.SlideSize.Width && was.Height != wanted.SlideSize.Height;
        var different = new List<string>();
        foreach (var (a, b) in Pages(ours).Zip(Pages(wanted)))
        {
            var (mine, its) = (BetterNotepad.Slides.Resolve.PageResolver.Of(ours, a), BetterNotepad.Slides.Resolve.PageResolver.Of(wanted, b));
            foreach (var x in b.Shapes)
            {
                if (a.Find(x.Id) is not { } s) { different.Add($"{a.Part} {x.Id} is missing"); continue; }
                var grows = x is AutoShape { Text.Properties: { } body } && body.Child("a:spAutoFit") is not null;
                if (x.OwnBox is { } wants && s.OwnBox is var box && (box is not { } has || Far(has.X, wants.X) || Far(has.Y, wants.Y) || (!(grows && x is AutoShape { Text.Properties: { } b1 } && b1["wrap"] == "none") && Far(has.Width, wants.Width)) || (!grows && Far(has.Height, wants.Height)) || has.Rotation != wants.Rotation)) different.Add($"{a.Part} {x.Id} {x.Name}: {wants} here {box}");
                foreach (var (m, t) in s.Descendants().OfType<AutoShape>().Zip(x.Descendants().OfType<AutoShape>()))
                {
                    if (m.Text is null || t.Text is null || (t.Placeholder is null && bothSides)) continue;
                    foreach (var (p, q) in m.Text.Paragraphs.Zip(t.Text.Paragraphs))
                        if (q.Length > 0 && mine.StylesOf(m).Of(p, p.PropsAt(0)).Size is var here && its.StylesOf(t).Of(q, q.PropsAt(0)).Size is var there && Math.Abs(here - there) > 0.011) different.Add($"{a.Part} {t.Id} {t.Name} \"{q.Text}\": {there} pt here {here}");
                }
            }
        }
        Assert.True(different.Count == 0, $"{different.Count}\n" + string.Join('\n', different.Take(12)));

        static IEnumerable<SlidePage> Pages(Presentation p) => p.Slides.Cast<SlidePage>().Concat(p.Masters).Concat(p.Masters.SelectMany(static m => m.Layouts));

        static bool Far(long a, long b) => Math.Abs(a - b) > 3;
    }

    // ───────────── layouts ─────────────

    /// <summary>What a placeholder says, without what is different every time: ids, dates, numbers of fields.</summary>
    private static string Said(Shape s) => System.Text.RegularExpressions.Regex.Replace(AnimationEditTests.Plain(System.Text.RegularExpressions.Regex.Replace(s.Xml, "<a:extLst>.*?</a:extLst>| smtClean=\"0\"| lang=\"[^\"]*\"| id=\"\\{[^\"]*\"|(?<=<a:t>)[\\d/.]+(?=<)", "")), "<a:lstStyle >|</>", "");

    private static SlideLayout Named(Presentation p, string name) => p.Masters[0].Layouts.First(l => l.Name == name);

    /// <summary>A new layout and every kind of placeholder on it, letter for letter as PowerPoint (in Polish) writes them.</summary>
    [Fact]
    public void LayoutsAreMadeAsInPowerPoint()
    {
        if (References is not { } folder) return;
        using var theirs = OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, "setup-base", "setup-base-layouts.pptx")));
        var wanted = PresentationReader.Read(theirs);
        using var package = OfficePackage.Open(Base());
        var editor = new PresentationEditor(PresentationReader.Read(package), package) { Language = "pl-PL" };
        var made = editor.AddLayout(editor.Presentation.Masters[0].Layouts[^1].Part);
        Assert.Equal("Układ niestandardowy", ((SlideLayout)editor.Page!).Name);
        Assert.Equal("1_Układ niestandardowy", NameOf(editor.AddLayout(made)));
        editor.SelectPage(made);
        Same("new");
        // (the vertical ones have odd names in PowerPoint's Polish, a picture takes the proportions of its automation)
        foreach (var (number, type) in new[] { (2, "body"), (7, "obj"), (8, "chart"), (10, "media"), (11, "dgm"), (12, "tbl") })
        {
            editor.AddPlaceholder(type, new ShapeBox(1270000, 1905000, 3810000, 2540000));
            Same("placeholder." + number);
            SlideDump.RoundTrip(editor);
            editor.Undo();
        }
        editor.AddPlaceholder("obj", new ShapeBox(635000, 1905000, 3810000, 2540000));
        editor.AddPlaceholder("pic", new ShapeBox(5080000, 1905000, 6138254, 2540000));
        Assert.Equal(Named(wanted, "placeholders.two").Shapes[^1].Placeholder, editor.Page!.Shapes[^1].Placeholder);
        editor.Undo();
        editor.Undo();
        Assert.True(editor.LayoutHasTitle && editor.LayoutHasFooters);
        editor.SetLayoutTitle(false);
        Same("title.off");
        editor.SetLayoutTitle(true);
        Assert.Equal(Named(wanted, "title.on").Shapes.Select(static s => s.Placeholder), editor.Page!.Shapes.Select(static s => s.Placeholder));
        editor.SetLayoutFooters(false);
        Assert.Equal(["title"], editor.Page!.Shapes.Select(static s => s.Placeholder!.Type));
        Assert.False(editor.LayoutHasFooters);
        editor.SetLayoutFooters(true);
        Assert.Equal(["title", "dt", "ftr", "sldNum"], editor.Page!.Shapes.Select(static s => s.Placeholder!.Type));
        Assert.Equal(Named(wanted, "new").Shapes.Skip(1).Select(Said).Select(static s => System.Text.RegularExpressions.Regex.Replace(s, "<p:cNvPr [^>]*>", "")), editor.Page.Shapes.Skip(1).Select(Said).Select(static s => System.Text.RegularExpressions.Regex.Replace(s, "<p:cNvPr [^>]*>", "")));
        foreach (var type in new[] { "body", "obj" }) editor.AddPlaceholder(type, new ShapeBox(1270000, 1905000, 3810000, 2540000), vertical: true);
        editor.AddSlide(1, made);
        Assert.Equal(["title", "body", "obj"], editor.Page!.Shapes.Select(static s => s.Placeholder!.Type));
        Handout.Give("setup-layouts", SlideDump.RoundTrip(editor));

        string NameOf(string part) => ((SlideLayout)editor.Presentation.Page(part)!).Name;

        void Same(string name) => Assert.Equal(Named(wanted, name).Shapes.Select(Said), editor.Page!.Shapes.Select(Said));
    }

    // ───────────── footers of new slides ─────────────

    /// <summary>What the layout switches on comes with new slides, in PowerPoint's file and after our own "apply to all".</summary>
    [Fact]
    public void NewSlidesTakeTheFootersOfTheirLayout()
    {
        static string[] Texts(SlidePage page) => [.. new[] { "dt", "ftr", "sldNum" }.Select(t => (page.FindPlaceholder(t) as AutoShape)?.Text?.PlainText ?? "-")];
        if (References is { } folder)
        {
            using var theirs = OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, "setup-base", "setup-base-footers.pptx")));
            var p = PresentationReader.Read(theirs);
            var editor = new PresentationEditor(p, theirs);
            var last = p.Slides[^1];
            editor.AddSlide(p.Slides.Length, last.LayoutPart);
            var ours = editor.Page!;
            Assert.Equal(Texts(last)[1], Texts(ours)[1]);
            Assert.Equal((p.Slides.Length + 1).ToString(), Texts(ours)[2]);
            Assert.Equal("datetime1", ((FieldObject)((AutoShape)ours.FindPlaceholder("dt")!).Text!.Paragraphs[0].Objects[0].Object).Type);
            SlideDump.RoundTrip(editor);
        }
        using var package = OfficePackage.Open(Base());
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        var obj = e.Presentation.Slides[1].LayoutPart;
        e.SelectSlides([e.Presentation.Slides[1].Part]);
        e.SetHeaderFooter(new HeaderFooter { Number = true, Footer = true, FooterText = "For all" }, all: true, exceptTitleSlides: false);
        // even where the slide in front has none
        e.SelectSlides([e.Presentation.Slides[1].Part]);
        e.SetHeaderFooter(new HeaderFooter(), all: false, exceptTitleSlides: false);
        Assert.Equal(["-", "For all", "3"], Added());
        Handout.Give("setup-footers-all", SlideDump.RoundTrip(e));
        // switched off for all: none, even where the slide in front has some
        e.SetHeaderFooter(new HeaderFooter(), all: true, exceptTitleSlides: false);
        e.SelectSlides([e.Presentation.Slides[1].Part]);
        e.SetHeaderFooter(new HeaderFooter { Number = true }, all: false, exceptTitleSlides: false);
        Assert.Equal(["-", "-", "-"], Added());
        e.SetNumbersStartAfterTitle(true);
        Assert.Equal(["-", "-", "2"], Added());
        SlideDump.RoundTrip(e);

        string[] Added()
        {
            e.AddSlide(2, obj);
            return Texts(e.Page!);
        }
    }
}
