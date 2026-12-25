using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class SaveTests
{
    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void AnUntouchedPresentationIsSavedByteForByte(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            PresentationReader.ReadAll(p);
            var saved = PresentationWriter.Save(p, package);
            using var again = OfficePackage.Open(saved);
            Assert.Equal(package.PartNames.Order(), again.PartNames.Order());
            foreach (var n in package.PartNames) Assert.True(package.ReadBytes(n).AsSpan().SequenceEqual(again.ReadBytes(n)), n);
            PptxCheck.Valid(saved);
        }
    }

    [Theory, InlineData("en-US", "Title Slide", "Title and Content"), InlineData("pl-PL", "Slajd tytułowy", "Tytuł i zawartość")]
    public void ANewPresentationIsComplete(string language, string first, string second)
    {
        using var package = NewPresentation.Create(language, "Somebody");
        PptxCheck.Valid(package.ToBytes());
        Handout.Give("new-" + language, package.ToBytes());
        var p = PresentationReader.Read(package);
        Assert.Equal((12192000, 6858000), p.SlideSize);
        var master = Assert.Single(p.Masters);
        Assert.Equal(["title", "obj", "secHead", "twoObj", "twoTxTwoObj", "titleOnly", "blank", "objTx", "picTx", "vertTx", "vertTitleAndTx"], master.Layouts.Select(static l => l.LayoutType));
        Assert.Equal([first, second], master.Layouts.Take(2).Select(static l => l.Name));
        var slide = Assert.Single(p.Slides);
        var look = BetterNotepad.Slides.Resolve.PageResolver.Of(p, slide);
        var title = (AutoShape)slide.FindPlaceholder("title")!;
        Assert.Equal(new ShapeBox(1524000, 1122363, 9144000, 2387600), look.BoxOf(title));
        var run = look.StylesOf(title).OfEnd(title.Text!.Paragraphs[0]);
        Assert.Equal((60, "Aptos Display", language), (run.Size, run.Latin, run.Language));
        Assert.Equal((TextAlign.Center, "b"), (look.StylesOf(title).Of(title.Text.Paragraphs[0]).Align, look.BodyOf(title).Anchor));
    }

    [Theory, InlineData(SlideFormat.Template), InlineData(SlideFormat.Show), InlineData(SlideFormat.MacroPresentation), InlineData(SlideFormat.Presentation)]
    public void SaveAsChangesTheKind(SlideFormat format)
    {
        using var package = NewPresentation.Create();
        using var saved = OfficePackage.Open(PresentationWriter.Save(PresentationReader.Read(package), package, format: format));
        Assert.Equal(ContentTypes.Of(format), saved.ContentTypeOf(saved.MainPart));
    }
}
