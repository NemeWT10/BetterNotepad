using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Operations that reach over the whole presentation or from one to another.</summary>
public sealed class WholeDeckTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public WholeDeckTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private Presentation P => _editor.Presentation;

    private static string Layout(PresentationEditor e, string type) => e.Presentation.Masters[0].Layouts.First(l => l.LayoutType == type).Part;

    private static void Fill(PresentationEditor e, string part, int shape, string text)
    {
        e.Select(new TextPosition(new TextRef(part, shape), 0, 0));
        e.TypeText(text);
    }

    // ───────────── find ─────────────

    [Fact]
    public void FindGoesThroughSlidesAndNotes()
    {
        Fill(_editor, P.Slides[0].Part, 2, "One fish two fish");
        _editor.EnsureNotes(P.Slides[0].Part);
        _editor.TypeText("A fish in the notes");
        var second = _editor.AddSlide(1, Layout(_editor, "obj"));
        Fill(_editor, second, 3, "Fishing");
        var fish = new FindOptions("fish");
        Assert.Equal(4, _editor.Find(fish).Count);
        Assert.Equal(3, _editor.Find(fish with { WholeWords = true }).Count);
        Assert.Equal(3, _editor.Find(fish with { MatchCase = true }).Count);
        _editor.SelectPage(P.Slides[0].Part);
        var seen = new List<(string, int)>();
        for (var i = 0; i < 5; i++)
        {
            Assert.True(_editor.FindNext(fish));
            seen.Add((_editor.Selection.Page, _editor.Selection.Text!.Value.Start.Offset));
        }
        var notes = P.Slides[0].Notes!.Part;
        Assert.Equal([(P.Slides[0].Part, 4), (P.Slides[0].Part, 13), (notes, 2), (second, 0), (P.Slides[0].Part, 4)], seen);
        _editor.FindNext(fish, back: true);
        Assert.Equal(second, _editor.Selection.Page);
        Assert.Equal(4, _editor.ReplaceAll(fish, "cat"));
        Assert.Equal("One cat two cat", P.Slides[0].TitleText);
        Assert.Equal("cating", ((AutoShape)P.Slides[1].Find(3)!).Text!.PlainText);
        _editor.Undo();
        Assert.Equal("One fish two fish", P.Slides[0].TitleText);
        Assert.Equal(2, _editor.ReplaceAll(new FindOptions(@"(\w+) fish") { Regex = true, MatchCase = true, Notes = false }, "$1 dog"));
        Assert.Equal("One dog two dog", P.Slides[0].TitleText);
        SlideDump.RoundTrip(_editor);
    }

    // ───────────── language and fonts ─────────────

    [Fact]
    public void OneLanguageForEverything()
    {
        var chart = _editor.AddChart(new BetterNotepad.Office.Charts.ChartSpec());
        _editor.ChangeChart(chart, static c => c.SetTitle("A title to be spelled"));
        Fill(_editor, P.Slides[0].Part, 2, "Title");
        _editor.EnsureNotes(P.Slides[0].Part);
        _editor.TypeText("notes");
        _editor.SetLanguageEverywhere("pl-PL");
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        foreach (var n in saved.PartNames.Where(static n => n.StartsWith("ppt/", StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal))) Assert.DoesNotContain("lang=\"en-US\"", saved.ReadText(n));
        Assert.Contains("lang=\"pl-PL\"", saved.ReadText(Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/charts/chart", StringComparison.Ordinal))));
        Handout.Give("language", SlideDump.RoundTrip(_editor));
        _editor.Select(new TextPosition(new TextRef(P.Slides[0].Part, 3), 0, 0));
        _editor.TypeText("x");
        Assert.Equal("pl-PL", _editor.GetFormat().Language);
    }

    [Fact]
    public void AFontIsFoundAndReplacedEverywhere()
    {
        Fill(_editor, P.Slides[0].Part, 2, "Title");
        _editor.SelectShapes(2);
        _editor.Format(new TextFormat { Font = "Papyrus" });
        _editor.AddChart(new BetterNotepad.Office.Charts.ChartSpec());
        var fonts = PresentationEditor.Fonts(P, _package);
        Assert.Contains(fonts.Single(static f => f.Name == "Papyrus").Places, p => p == new FontPlace(P.Slides[0].Part, 2, "text"));
        Assert.Equal(["minor"], fonts.Single(static f => f.Name == "Aptos").ThemeSlots);
        _editor.ReplaceFont("Papyrus", "Arial");
        _editor.ReplaceFont("Aptos", "Verdana");
        fonts = PresentationEditor.Fonts(P, _package);
        Assert.DoesNotContain(fonts, static f => f.Name is "Papyrus" or "Aptos");
        Assert.Equal("Verdana", P.Masters[0].Theme.Theme.MinorLatin);
        SlideDump.RoundTrip(_editor);
        _editor.Undo();
        _editor.Undo();
        Assert.Contains(PresentationEditor.Fonts(P, _package), static f => f.Name == "Papyrus");
    }

    // ───────────── links and painter ─────────────

    [Fact]
    public void LinksLeadToAddressesAndSlides()
    {
        var second = _editor.AddSlide(1, Layout(_editor, "obj"));
        var first = P.Slides[0].Part;
        Fill(_editor, first, 2, "Go there now");
        _editor.Select(new TextPosition(new TextRef(first, 2), 0, 4));
        _editor.SetLink(new LinkSpec { Address = "https://example.org/?a=1&b=2", Tip = "Tip" });
        Assert.Equal("there", ((AutoShape)P.Slides[0].Find(2)!).Text!.Paragraphs[0] is var p ? p.Text[p.Spans[0].End..p.Spans[1].End] : "");
        Assert.Equal(new LinkSpec { Address = "https://example.org/?a=1&b=2", Tip = "Tip" }, _editor.GetFormat().Link);
        _editor.Select(new TextPosition(new TextRef(first, 2), 0, 9));
        _editor.TypeText("!");
        Assert.Null(((AutoShape)P.Slides[0].Find(2)!).Text!.Paragraphs[0].PropsAt(9).Values.Click); // a link does not go on
        _editor.Select(new TextPosition(new TextRef(first, 2), 0, 6));
        _editor.SetLink(new LinkSpec { Slide = second });
        _editor.SelectShapes(3);
        _editor.SetLink(new LinkSpec { Jump = "viewed" });
        Assert.Equal("viewed", _editor.LinkOf(first, P.Slides[0].Find(3)!.Click)!.Jump);
        SlideDump.RoundTrip(_editor);
        // the slide a link leads to goes: so does the link
        _editor.SelectSlides([second]);
        _editor.DeleteSlides();
        SlideDump.RoundTrip(_editor);
        Assert.All(((AutoShape)P.Slides[0].Find(2)!).Text!.Paragraphs[0].Spans, static s => Assert.Null(s.Props.Values.Click));
    }

    [Fact]
    public void ThePainterCarriesLooksOver()
    {
        var a = _editor.AddShape("rect", new ShapeBox(0, 0, 1000000, 500000));
        _editor.TypeText("red");
        _editor.SetFill(FillSpec.Of(new ObjectColor(Rgba.Parse("FF0000"))));
        _editor.SelectShapes(a);
        _editor.ToggleBold();
        var painter = _editor.CopyFormat();
        var b = _editor.AddShape("ellipse", new ShapeBox(2000000, 0, 1000000, 500000));
        _editor.TypeText("plain");
        _editor.SelectShapes(b);
        _editor.PasteFormat(painter);
        var look = _editor.Resolver(P.Slides[0]).LookOf(P.Slides[0].Find(b)!);
        Assert.Equal(("ellipse", "FF0000"), (look.Preset, ((SolidFill)look.Fill).Color.Hex));
        Assert.True(_editor.GetFormat().Bold);
        SlideDump.RoundTrip(_editor);
    }

    // ───────────── notes and comments ─────────────

    [Fact]
    public void NotesAreMadeWithTheirMasterAndJoinTheTyping()
    {
        var text = _editor.EnsureNotes(P.Slides[0].Part);
        _editor.TypeText("S");
        _editor.TypeText("ay it");
        Assert.Equal("Say it", P.Slides[0].Notes!.Text);
        Assert.Equal(text, _editor.EnsureNotes(P.Slides[0].Part));
        Assert.NotNull(P.NotesMaster);
        SlideDump.RoundTrip(_editor);
        _editor.Undo();
        Assert.Null(P.Slides[0].Notes);
        Assert.Null(P.NotesMaster);
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        Assert.DoesNotContain(saved.PartNames, static n => n.Contains("notes", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CommentsOfTheNewKind()
    {
        var slide = P.Slides[0].Part;
        var id = _editor.AddComment(slide, "First\nline two", "Autor Testowy", "AT", shape: 2);
        _editor.ReplyToComment(slide, id, "Answer", "Ktoś Inny", "KI");
        _editor.AddComment(slide, "Second <b>", "Autor Testowy", "AT", (1000000, 2000000));
        _editor.ResolveComment(slide, id, true);
        Assert.Equal(2, P.Authors.Length);
        SlideDump.RoundTrip(_editor);
        var c = P.Slides[0].Comments[0];
        Assert.Equal((true, true, 2, "First\nline two", "Answer"), (c.Modern, c.Resolved, c.Shape, c.Text, c.Replies[0].Text));
        _editor.EditComment(slide, c.Replies[0].Id, "Better answer");
        _editor.DeleteComment(slide, P.Slides[0].Comments[1].Id);
        Handout.Give("comments", SlideDump.RoundTrip(_editor));
        _editor.DeleteComment(slide, id);
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        Assert.DoesNotContain(saved.PartNames, static n => n.Contains("comments/", StringComparison.Ordinal));
    }

    /// <summary>A file with old comments gets more of the old kind.</summary>
    [Fact]
    public void CommentsOfTheOldKindStayOld()
    {
        var found = SlideSamples.CorpusFiles().Select(SlideSamples.Open).FirstOrDefault(static x => x.Presentation.Authors.Any(static a => !a.Modern) && !x.Presentation.Authors.Any(static a => a.Modern));
        if (found.Package is null) return;
        using (found.Package)
        {
            var editor = new PresentationEditor(found.Presentation, found.Package);
            var slide = editor.Presentation.Slides.First(static s => !s.Comments.IsEmpty);
            var before = slide.Comments.Length;
            var id = editor.AddComment(slide.Part, "One more", "Autor Testowy", "AT");
            editor.ReplyToComment(slide.Part, id, "Reply", "Autor Testowy", "AT");
            editor.EditComment(slide.Part, slide.Comments[0].Id, "Changed");
            using var saved = OfficePackage.Open(SlideDump.RoundTrip(editor));
            var again = PresentationReader.Read(saved).Slides.First(s => s.Part == slide.Part);
            Assert.Equal(before + 1, again.Comments.Length);
            Assert.All(again.Comments, static c => Assert.False(c.Modern));
            Assert.Equal(("Changed", "Reply"), (again.Comments[0].Text, again.Comments[^1].Replies[0].Text));
        }
    }

    // ───────────── design ─────────────

    [Fact]
    public void FootersAndNumbersOfAllSlides()
    {
        _editor.AddSlide(1, Layout(_editor, "obj"));
        _editor.AddSlide(2, Layout(_editor, "blank"));
        _editor.SetHeaderFooter(new HeaderFooter { Number = true, Footer = true, FooterText = "Foot & note", Date = true, DateType = "datetime1" }, all: true, exceptTitleSlides: true);
        Assert.Null(P.Slides[0].FindPlaceholder("sldNum"));
        Assert.Equal("2", ((AutoShape)P.Slides[1].FindPlaceholder("sldNum")!).Text!.PlainText);
        Assert.Equal((true, "Foot & note", "datetime1"), (_editor.GetHeaderFooter().Footer, _editor.GetHeaderFooter().FooterText, _editor.GetHeaderFooter().DateType));
        SlideDump.RoundTrip(_editor);
        // a new slide goes on with them
        var next = _editor.AddSlide(3, Layout(_editor, "obj"));
        Assert.NotNull(((Slide)P.Page(next)!).FindPlaceholder("ftr"));
        _editor.SetHeaderFooter(new HeaderFooter { Date = true, DateText = "Some day" }, all: false, exceptTitleSlides: false);
        Assert.Null(((Slide)P.Page(next)!).FindPlaceholder("ftr"));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void TheTitleSlideHasNoNumberAndTheNextIsOne()
    {
        _editor.AddSlide(1, Layout(_editor, "obj"));
        _editor.AddSlide(2, Layout(_editor, "obj"));
        _editor.SetNumbersStartAfterTitle(true);
        Assert.True(_editor.NumbersStartAfterTitle);
        Assert.Equal((0, "1", "2"), (P.FirstNumber, ((AutoShape)P.Slides[1].FindPlaceholder("sldNum")!).Text!.PlainText, ((AutoShape)P.Slides[2].FindPlaceholder("sldNum")!).Text!.PlainText));
        SlideDump.RoundTrip(_editor);
        _editor.Undo();
        Assert.False(_editor.NumbersStartAfterTitle);
        _editor.Redo();
        _editor.SetNumbersStartAfterTitle(false);
        Assert.Equal((1, false), (P.FirstNumber, _editor.NumbersStartAfterTitle));
        Assert.NotNull(P.Slides[0].FindPlaceholder("sldNum"));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void BackgroundsAndThemes()
    {
        _editor.AddSlide(1, Layout(_editor, "obj"));
        _editor.SetBackground(new PictureFillSpec(TestPicture.Png(20, 10)));
        SlideDump.RoundTrip(_editor);
        _editor.SetBackgroundForAll(FillSpec.Of(new ObjectColor(null, "accent1")));
        Assert.Null(P.Slides[1].Background);
        Assert.Equal("156082", ((SolidFill)_editor.Resolver(P.Slides[0]).BackgroundOf(P.Slides[0]).Fill).Color.Hex);
        _editor.ShowMasterShapes(false);
        foreach (var design in ThemeGallery.All)
            for (var v = 0; v < design.Variants.Length; v++)
            {
                _editor.SetTheme(design.ToXml(v));
                Assert.Equal((design.Variants[v].Colors[4], design.Fonts.Minor), (P.Masters[0].Theme.Theme.Color("accent1")!.Value, P.Masters[0].Theme.Theme.MinorLatin));
            }
        SlideDump.RoundTrip(_editor);
        _editor.SetColors(ThemeGallery.All[1].Variants[0]);
        _editor.SetFonts(new FontScheme("Mine", "Georgia", "Arial"));
        Handout.Give("theme", SlideDump.RoundTrip(_editor));
        Assert.Equal(("Slate", "Mine"), (P.Masters[0].Theme.ColorsName, P.Masters[0].Theme.FontsName));
    }

    /// <summary>A theme whose third background is a picture comes from another file with it, once, and goes again with undo.</summary>
    [Fact]
    public void AThemeBringsItsPictures()
    {
        using var other = NewPresentation.Create();
        other.SetPart("ppt/media/ground.png", TestPicture.Png(64, 48).Bytes, "image/png");
        const string theme = "ppt/theme/theme1.xml";
        var id = other.AddRel(theme, "image", "ppt/media/ground.png");
        var text = ThemeGallery.All[2].ToXml();
        var end = text.LastIndexOf("<a:gradFill", text.IndexOf("</a:bgFillStyleLst>", StringComparison.Ordinal), StringComparison.Ordinal);
        text = text[..end] + $"<a:blipFill xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><a:blip r:embed=\"{id}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>" + text[text.IndexOf("</a:bgFillStyleLst>", StringComparison.Ordinal)..];
        other.SetText(theme, text);
        var before = P.Masters[0].Theme.Fragment.Xml;
        _editor.SetTheme(other, theme);
        // and one more change after it
        _editor.SelectPage(P.Masters[0].Part);
        _editor.AddTextBox(new ShapeBox(0, 0, 1000000, 500000));
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor)))
        {
            var p = PresentationReader.Read(saved);
            var blip = p.Masters[0].Theme.Element.Descendants().Single(static e => e.Name == "a:blip");
            Assert.Equal(TestPicture.Png(64, 48).Bytes, saved.ReadBytes(saved.RelById(p.Masters[0].Theme.Part, blip["r:embed"])!.Target));
            Handout.Give("theme-picture", SlideDump.RoundTrip(_editor));
        }
        _editor.SetTheme(other, theme);
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor))) Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/media/", StringComparison.Ordinal));
        while (_editor.Undo()) ;
        Assert.Equal(before, P.Masters[0].Theme.Fragment.Xml);
        // only the text of such a theme: the picture is missing, the file is still whole
        _editor.SetTheme(text);
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor)))
        {
            Assert.DoesNotContain(saved.PartNames, static n => n.StartsWith("ppt/media/", StringComparison.Ordinal));
            Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/theme/theme", StringComparison.Ordinal));
        }
    }

    [Theory, InlineData(9144000, 6858000, SizeScaling.EnsureFit), InlineData(9144000, 6858000, SizeScaling.Maximize), InlineData(7560000, 10692000, SizeScaling.EnsureFit), InlineData(9144000, 6858000, SizeScaling.None)]
    public void AnotherSlideSizeKeepsProportions(long width, long height, SizeScaling scaling)
    {
        var id = _editor.AddPicture(TestPicture.Png(400, 200), new ShapeBox(4096000, 2429000, 4000000, 2000000));
        _editor.SetSlideSize(width, height, scaling);
        var box = P.Slides[0].Find(id)!.OwnBox!.Value;
        Assert.Equal((width, height), P.SlideSize);
        Assert.Equal(2, box.Width / (double)box.Height, 4);
        Assert.InRange(box.CenterX, width / 2.0 - 2, width / 2.0 + 2);
        if (scaling == SizeScaling.EnsureFit) Assert.InRange(box.Right, 0, width);
        var title = _editor.Resolver(P.Slides[0]).BoxOf(P.Slides[0].Find(2)!);
        Assert.InRange(title.Right, 0, width);
        Handout.Give($"size-{width}-{scaling}", SlideDump.RoundTrip(_editor));
        _editor.Undo();
        Assert.Equal((12192000, 6858000), P.SlideSize);
    }

    // ───────────── from one presentation to another ─────────────

    [Fact]
    public void ACopiedPlaceholderLooksTheSameAsAnOrdinaryShape()
    {
        Fill(_editor, P.Slides[0].Part, 2, "Title");
        _editor.SelectShapes(2);
        var copy = _editor.Copy()!;
        Assert.Equal("Title", copy.PlainText);
        _editor.Paste(copy);
        var pasted = Assert.IsType<AutoShape>(_editor.SelectedShapes.Single());
        Assert.Null(pasted.Placeholder);
        var look = _editor.Resolver(P.Slides[0]);
        var original = (AutoShape)P.Slides[0].Find(2)!;
        Assert.Equal(look.StylesOf(original).Of(original.Text!.Paragraphs[0], original.Text.Paragraphs[0].Spans[0].Props) with { ThemeFont = null }, look.StylesOf(pasted).Of(pasted.Text!.Paragraphs[0], pasted.Text.Paragraphs[0].Spans[0].Props) with { ThemeFont = null });
        Assert.Equal(look.StylesOf(original).Of(original.Text.Paragraphs[0]).Align, look.StylesOf(pasted).Of(pasted.Text.Paragraphs[0]).Align);
        Assert.Equal(look.BodyOf(original).Anchor, look.BodyOf(pasted).Anchor);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void ShapesKeepOrChangeTheirColors()
    {
        using var other = NewPresentation.Create();
        var source = new PresentationEditor(PresentationReader.Read(other), other);
        source.SetTheme(ThemeGallery.All[3].ToXml());
        source.AddShape("rect", new ShapeBox(0, 0, 1000000, 500000));
        source.TypeText("text");
        source.SelectShapes(source.Selection.Shapes[0]);
        var copy = source.Copy()!;
        _editor.Paste(copy);
        Assert.Equal("156082", Accent());
        _editor.Paste(copy, new PasteOptions { Look = PasteLook.Source, Language = "pl-PL", At = (3000000, 3000000) });
        Assert.Equal("D1495B", Accent());
        Assert.Equal(("Trebuchet MS", "pl-PL", 3000000L), (_editor.GetFormat().Font, _editor.GetFormat().Language, _editor.SelectedShapes[0].OwnBox!.Value.X));
        SlideDump.RoundTrip(_editor);

        string Accent() => ((SolidFill)_editor.Resolver(P.Slides[0]).LookOf(_editor.SelectedShapes[0]).Fill).Color.Hex;
    }

    /// <summary>The master of the other presentation comes along once, however often its slides are pasted, and not at all when it is equal to ours.</summary>
    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void PastedSlidesBringTheirMasterOnce(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var source = new PresentationEditor(p, package);
            source.SelectSlides([.. p.Slides.Take(5).Select(static s => s.Part)]);
            var copy = source.Copy()!;
            var used = p.Slides.Take(5).Select(s => p.MasterOf(s)!.Part).Distinct().Count();
            _editor.Paste(copy, new PasteOptions { Look = PasteLook.Source });
            Assert.InRange(P.Masters.Length, 1, 1 + used);
            var masters = P.Masters.Length;
            var layouts = P.Masters.Sum(static m => m.Layouts.Length);
            _editor.Paste(copy, new PasteOptions { Look = PasteLook.Source });
            Assert.Equal((masters, layouts), (P.Masters.Length, P.Masters.Sum(static m => m.Layouts.Length)));
            Assert.Equal(1 + 2 * copy.Slides.Length, P.Slides.Length);
            var bytes = SlideDump.RoundTrip(_editor);
            Handout.Give("pasted-source-" + Path.GetFileNameWithoutExtension(path), bytes);
            // into a copy of its own file: nothing new comes
            using var same = OfficePackage.Open(File.ReadAllBytes(path));
            var twin = new PresentationEditor(PresentationReader.Read(same), same);
            twin.Paste(copy, new PasteOptions { Look = PasteLook.Source });
            Assert.Equal((p.Masters.Length, p.Masters.Sum(static m => m.Layouts.Length)), (twin.Presentation.Masters.Length, twin.Presentation.Masters.Sum(static m => m.Layouts.Length)));
            SlideDump.RoundTrip(twin);
        }
    }

    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void PastedSlidesTakeOurLook(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var source = new PresentationEditor(p, package);
            source.SelectSlides([.. p.Slides.Select(static s => s.Part)]);
            var copy = source.Copy()!;
            _editor.Paste(copy, new PasteOptions { Language = "de-DE" });
            Assert.Single(P.Masters);
            foreach (var (a, b) in p.Slides.Where(static s => s.Problem is null).Zip(P.Slides.Skip(1))) Assert.Equal(a.TitleText, b.TitleText);
            Handout.Give("pasted-target-" + Path.GetFileNameWithoutExtension(path), SlideDump.RoundTrip(_editor));
            _editor.Undo();
            Assert.Single(P.Slides);
        }
    }

    /// <summary>With a second master in the deck already, the look is that of the slide the new one stands behind.</summary>
    [Fact]
    public void OurLookIsThatOfTheSlideInFront()
    {
        using var other = NewPresentation.Create();
        var source = new PresentationEditor(PresentationReader.Read(other), other);
        source.SetTheme(ThemeGallery.All[3].ToXml());
        source.SelectSlides([source.Presentation.Slides[0].Part]);
        var copy = source.Copy()!;
        var first = P.Slides[0].Part;
        _editor.Paste(copy, new PasteOptions { Look = PasteLook.Source });
        var second = _editor.Selection.Page;
        Assert.Equal(2, P.Masters.Length);
        _editor.SelectSlides([first]);
        _editor.Paste(copy);
        Assert.Equal(P.Masters[0].Part, P.MasterOf(_editor.Page!)!.Part);
        _editor.SelectSlides([second]);
        _editor.Paste(copy);
        Assert.Equal(P.Masters[1].Part, P.MasterOf(_editor.Page!)!.Part);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void CellsArePastedOverCells()
    {
        _editor.AddTable(new TableData([[new CellData("a"), new CellData("b")], [new CellData("c"), new CellData("d")]]));
        var id = _editor.Selection.Shapes[0];
        _editor.SelectCells(id, new CellRange(0, 0, 0, 1));
        var copy = _editor.Copy()!;
        Assert.Equal("a\tb", copy.PlainText);
        _editor.SelectCells(id, new CellRange(1, 0));
        _editor.Paste(copy);
        Assert.Equal("b", ((TableShape)P.Slides[0].Find(id)!).Table[1, 1].Text.PlainText);
        _editor.SelectPage(P.Slides[0].Part);
        _editor.Paste(copy);
        Assert.Equal((1, 2), (((TableShape)_editor.SelectedShapes[0]).Table.Rows.Length, ((TableShape)_editor.SelectedShapes[0]).Table.Columns.Length));
        SlideDump.RoundTrip(_editor);
    }

    // ───────────── masters ─────────────

    [Fact]
    public void LayoutsAreCopiedChangedAndDeleted()
    {
        var part = _editor.DuplicateLayout(Layout(_editor, "obj"));
        Assert.Equal((part, 12), (_editor.Selection.Page, P.Masters[0].Layouts.Length));
        _editor.RenamePage(part, "My layout");
        var pic = _editor.AddPlaceholder("pic", new ShapeBox(7000000, 2000000, 3000000, 3000000));
        _editor.SelectPage(P.Slides[0].Part);
        _editor.AddSlide(1, part);
        Assert.Equal(["title", "obj", "pic"], P.Slides[1].Shapes.Select(static s => s.Placeholder!.Type));
        Assert.Equal(new ShapeBox(7000000, 2000000, 3000000, 3000000), _editor.BoxOnPage(P.Slides[1].Shapes[2].Id));
        Assert.Equal(SlideEditProblem.LayoutInUse, Assert.Throws<SlideEditException>(() => _editor.DeleteLayout(part)).Problem);
        // moving the pattern moves the slide's placeholder
        _editor.SelectPage(part);
        _editor.SelectShapes(pic);
        _editor.MoveShapes(100000, 0);
        _editor.SelectPage(P.Slides[1].Part);
        Assert.Equal(7100000, _editor.BoxOnPage(P.Slides[1].Shapes[2].Id).X);
        SlideDump.RoundTrip(_editor);
        _editor.DeleteLayout(Layout(_editor, "vertTx"));
        Handout.Give("layouts", SlideDump.RoundTrip(_editor));
        Assert.Equal(11, P.Masters[0].Layouts.Length);
    }
}
