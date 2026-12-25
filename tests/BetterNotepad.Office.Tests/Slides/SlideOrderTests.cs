using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class SlideOrderTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public SlideOrderTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private Presentation P => _editor.Presentation;

    private string Layout(string type) => P.Masters[0].Layouts.First(l => l.LayoutType == type).Part;

    private void Fill(string part, int shape, string text)
    {
        _editor.Select(new TextPosition(new TextRef(part, shape), 0, 0));
        _editor.TypeText(text);
    }

    [Fact]
    public void ANewSlideHasTheLayoutsPlaceholders()
    {
        var part = _editor.AddSlide(1, Layout("twoTxTwoObj"));
        Assert.Equal((part, 2), (_editor.Selection.Page, P.Slides.Length));
        var slide = P.Slides[1];
        Assert.Equal([("title", 0u), ("body", 1u), ("obj", 2u), ("body", 3u), ("obj", 4u)], slide.Shapes.Select(static s => (s.Placeholder!.Type, s.Placeholder.Index)));
        Assert.Equal(["Title 1", "Text Placeholder 2", "Content Placeholder 3", "Text Placeholder 4", "Content Placeholder 5"], slide.Shapes.Select(static s => s.Name));
        Assert.Equal(new ShapeBox(839788, 2505075, 5157787, 3684588), _editor.BoxOnPage(4));
        SlideDump.RoundTrip(_editor);
        _editor.Undo();
        Assert.Single(P.Slides);
        // what undo took back does not stay in the file
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        Assert.DoesNotContain("ppt/slides/slide2.xml", saved.PartNames);
    }

    [Fact]
    public void AnotherLayoutTakesTheTextAlong()
    {
        var part = _editor.AddSlide(1, Layout("obj"));
        Fill(part, 2, "Heading");
        Fill(part, 3, "First");
        _editor.SetLayout(Layout("twoObj"));
        var s = P.Slides[1];
        Assert.Equal(["Heading", "First", ""], s.Shapes.Select(static x => ((AutoShape)x).Text!.PlainText));
        Fill(part, s.Shapes[2].Id, "Second");
        _editor.SetLayout(Layout("titleOnly"));
        s = P.Slides[1];
        // text without a place in the new layout stays where it was
        Assert.Equal(["Heading", "First", "Second"], s.Shapes.Select(static x => ((AutoShape)x).Text!.PlainText));
        Assert.Equal(new ShapeBox(6172200, 1825625, 5181600, 4351338), _editor.BoxOnPage(s.Shapes[2].Id));
        SlideDump.RoundTrip(_editor);
        _editor.SetLayout(Layout("twoObj"));
        Assert.Null(P.Slides[1].Shapes[1].OwnBox);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void ResetGivesTheLayoutsLookBack()
    {
        Fill(P.Slides[0].Part, 2, "Title");
        _editor.SelectShapes(2);
        _editor.MoveShapes(100000, 100000);
        _editor.Format(new TextFormat { Size = 11, Bold = true });
        _editor.SelectShapes(3);
        _editor.DeleteShapes();
        _editor.SelectPage(P.Slides[0].Part);
        _editor.ResetSlides();
        var title = (AutoShape)P.Slides[0].Find(2)!;
        Assert.Null(title.OwnBox);
        Assert.Equal("<a:rPr lang=\"en-US\"/>", title.Text!.Paragraphs[0].Spans[0].Props.Xml);
        Assert.Equal("subTitle", P.Slides[0].Shapes[^1].Placeholder!.Type);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void SectionsHoldEverySlideOnce()
    {
        for (var i = 1; i < 6; i++) _editor.AddSlide(i, Layout("titleOnly"));
        var parts = P.Slides.Select(static s => s.Part).ToList();
        var second = _editor.AddSection(2, "Middle");
        var third = _editor.AddSection(4, "End");
        Assert.Equal([2, 2, 2], P.Sections.Select(static s => s.Slides.Length));
        SlideDump.RoundTrip(_editor);
        _editor.SelectSlides([parts[0]]);
        _editor.MoveSlides(4);
        Assert.Equal([1, 3, 2], P.Sections.Select(static s => s.Slides.Length));
        Assert.Equal([parts[1], parts[2], parts[3], parts[0], parts[4], parts[5]], P.Slides.Select(static s => s.Part));
        _editor.MoveSection(third, 0);
        Assert.Equal([parts[4], parts[5], parts[1], parts[2], parts[3], parts[0]], P.Slides.Select(static s => s.Part));
        SlideDump.RoundTrip(_editor);
        _editor.RemoveSection(second);
        Assert.Equal([2, 4], P.Sections.Select(static s => s.Slides.Length));
        _editor.RemoveSection(third, withSlides: true);
        Assert.Equal(4, P.Slides.Length);
        SlideDump.RoundTrip(_editor);
        _editor.RenameSection(P.Sections[0].Id, "<Wstęp>");
        _editor.HideSlides(true);
        SlideDump.RoundTrip(_editor);
        while (_editor.Undo()) ;
        Assert.Empty(P.Sections);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void TheLastSlideStays()
    {
        Assert.Equal(SlideEditProblem.LastSlide, Assert.Throws<SlideEditException>(_editor.DeleteSlides).Problem);
        _editor.DuplicateSlides();
        _editor.DeleteSlides();
        Assert.Single(P.Slides);
    }

    /// <summary>Every slide of the corpus twice, then the originals deleted: charts, diagrams, notes and links have to come along and be each copy's own.</summary>
    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void CopiesStandOnTheirOwn(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var editor = new PresentationEditor(p, package);
            var originals = p.Slides.Select(static s => s.Part).ToList();
            editor.SelectSlides(originals);
            editor.DuplicateSlides();
            using (var both = OfficePackage.Open(SlideDump.RoundTrip(editor)))
            {
                foreach (var kind in new[] { "charts/chart", "embeddings/", "diagrams/data", "diagrams/drawing", "notesSlides/notesSlide", "comments/" })
                    Assert.Equal((kind, 2 * Count(package, kind)), (kind, Count(both, kind)));
                foreach (var kind in new[] { "media/", "slideLayouts/slideLayout" }) Assert.Equal((kind, Count(package, kind)), (kind, Count(both, kind)));
            }
            editor.SelectSlides(originals);
            editor.DeleteSlides();
            var bytes = SlideDump.RoundTrip(editor);
            Handout.Give("copies-" + Path.GetFileNameWithoutExtension(path), bytes);
            using var copies = OfficePackage.Open(bytes);
            foreach (var kind in new[] { "slides/slide", "charts/chart", "embeddings/", "diagrams/data", "diagrams/drawing", "notesSlides/notesSlide", "comments/", "media/" })
                Assert.Equal((kind, Count(package, kind)), (kind, Count(copies, kind)));
        }

        // only what was in the file from the start: the package also holds what editing added
        static int Count(OfficePackage package, string kind) => package.PartNames.Count(n => n.StartsWith("ppt/" + kind, StringComparison.Ordinal) && !n.Contains("_rels", StringComparison.Ordinal) && !package.IsAddedPart(n));
    }
}
