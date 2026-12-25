using System.IO.Compression;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Files in the strict form of the standard and files with broken parts: they open, and what we cannot read is not lost by saving.</summary>
public sealed class RoughFileTests
{
    /// <summary>The file with some parts changed; null takes a part out.</summary>
    private static byte[] Changed(byte[] file, Func<string, byte[], byte[]?> change)
    {
        using var made = new MemoryStream();
        using (var from = new ZipArchive(new MemoryStream(file)))
        using (var to = new ZipArchive(made, ZipArchiveMode.Create, true))
            foreach (var entry in from.Entries)
            {
                using var s = entry.Open();
                using var m = new MemoryStream();
                s.CopyTo(m);
                if (change(entry.FullName, m.ToArray()) is not { } bytes) continue;
                using var o = to.CreateEntry(entry.FullName).Open();
                o.Write(bytes);
            }
        return made.ToArray();
    }

    private static byte[] Strict(byte[] file) => Changed(file, static (name, bytes) => !name.EndsWith(".xml", StringComparison.Ordinal) && !name.EndsWith(".rels", StringComparison.Ordinal) || name == "[Content_Types].xml" ? bytes : Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(bytes)
        .Replace("http://schemas.openxmlformats.org/presentationml/2006/main", "http://purl.oclc.org/ooxml/presentationml/main", StringComparison.Ordinal)
        .Replace("http://schemas.openxmlformats.org/drawingml/2006/", "http://purl.oclc.org/ooxml/drawingml/", StringComparison.Ordinal)
        .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships", StringComparison.Ordinal)
        .Replace("http://schemas.openxmlformats.org/officeDocument/2006/math", "http://purl.oclc.org/ooxml/officeDocument/math", StringComparison.Ordinal)));

    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void StrictFilesReadEditAndSave(string path)
    {
        if (path.Length == 0) return;
        var file = File.ReadAllBytes(path);
        using var usual = OfficePackage.Open(file);
        using var package = OfficePackage.Open(Strict(file));
        var wanted = PresentationReader.Read(usual);
        var p = PresentationReader.Read(package);
        Assert.Equal(wanted.Slides.Length, p.Slides.Length);
        foreach (var (a, b) in wanted.Slides.Zip(p.Slides))
        {
            Assert.Equal(a.Problem, b.Problem);
            Assert.Equal(PresentationEditor.TextsOf(a).Select(static t => t.Body.PlainText), PresentationEditor.TextsOf(b).Select(static t => t.Body.PlainText));
            Assert.Equal(a.AllShapes().Select(static s => (s.Id, s.GetType(), s.OwnBox)), b.AllShapes().Select(static s => (s.Id, s.GetType(), s.OwnBox)));
            Assert.Equal((wanted.LayoutOf(a)?.Name, a.Notes?.Text, a.Comments.Length), (p.LayoutOf(b)?.Name, b.Notes?.Text, b.Comments.Length));
        }
        var editor = new PresentationEditor(p, package);
        editor.SelectSlides([p.Slides[0].Part]);
        editor.DuplicateSlides();
        editor.AddShape("rect", new ShapeBox(0, 0, 1000000, 1000000));
        editor.TypeText("typed into a strict file");
        Handout.Give("strict-" + Path.GetFileNameWithoutExtension(path), SlideDump.RoundTrip(editor));
    }

    private static byte[] ThreeSlides()
    {
        using var package = NewPresentation.Create();
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var layout = editor.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "obj").Part;
        for (var i = 1; i < 4; i++)
        {
            editor.AddSlide(i, layout);
            editor.AddPicture(TestPicture.Png(20, 20, (byte)(i * 40)));
        }
        return SlideDump.RoundTrip(editor);
    }

    public static TheoryData<string> Damages => ["cut", "empty", "other root", "zeros"];

    [Theory, MemberData(nameof(Damages))]
    public void ABrokenSlideStaysAsItIsAndTheOthersWork(string damage)
    {
        var good = ThreeSlides();
        const string part = "ppt/slides/slide2.xml";
        byte[] broken = [];
        var file = Changed(good, (name, bytes) => name != part ? bytes : broken = damage switch { "cut" => bytes[..(bytes.Length / 2)], "empty" => [], "other root" => "<?xml version=\"1.0\"?><html><body/></html>"u8.ToArray(), _ => new byte[bytes.Length] });
        using var package = OfficePackage.Open(file);
        var p = PresentationReader.Read(package);
        Assert.Equal(4, p.Slides.Length);
        Assert.NotNull(p.Slides[1].Problem);
        Assert.All(p.Slides.Where(static (_, i) => i != 1), static s => Assert.Null(s.Problem));
        var editor = new PresentationEditor(p, package);
        editor.SelectPage(p.Slides[0].Part);
        editor.Select(new TextPosition(new TextRef(p.Slides[0].Part, 2), 0, 0));
        editor.TypeText("still works");
        editor.SelectSlides([p.Slides[2].Part]);
        editor.MoveSlides(0);
        editor.SetHeaderFooter(new HeaderFooter { Number = true }, all: true, exceptTitleSlides: false);
        editor.SetLanguageEverywhere("pl-PL");
        editor.SelectSlides([part]);
        Assert.Equal(SlideEditProblem.DamagedPage, Assert.Throws<SlideEditException>(() => editor.AddTextBox(new ShapeBox(0, 0, 100, 100))).Problem);
        Assert.Empty(editor.Find(new FindOptions("nothing like this")));
        using var saved = OfficePackage.Open(PresentationWriter.Save(editor.Presentation, package));
        var again = PresentationReader.Read(saved);
        Assert.Equal(4, again.Slides.Length);
        Assert.Equal("still works", again.Slides.First(static s => s.Problem is null && s.TitleText.Length > 0).TitleText);
        Assert.Equal(part, Assert.Single(again.Slides, static s => s.Problem is not null).Part);
        Assert.Equal(broken, saved.ReadBytes(part));
        // and it can be thrown away
        editor.DeleteSlides();
        SlideDump.RoundTrip(editor);
    }

    /// <summary>A slide the list names but the file does not have: there is nothing to show or keep, the others stay.</summary>
    [Fact]
    public void ASlideThatIsNotInTheFileIsLeftOut()
    {
        using var package = OfficePackage.Open(Changed(ThreeSlides(), static (name, bytes) => name == "ppt/slides/slide2.xml" ? null : bytes));
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        Assert.Equal(3, editor.Presentation.Slides.Length);
        editor.AddTextBox(new ShapeBox(0, 0, 1000000, 1000000));
        SlideDump.RoundTrip(editor);
    }

    [Theory, InlineData("ppt/theme/theme1.xml"), InlineData("ppt/tableStyles.xml"), InlineData("ppt/presProps.xml"), InlineData("ppt/viewProps.xml"), InlineData("docProps/app.xml"), InlineData("ppt/media/image1.png"), InlineData("ppt/slideLayouts/slideLayout2.xml"), InlineData("ppt/slideMasters/slideMaster1.xml")]
    public void AMissingOrBrokenPartDoesNotStopTheRest(string part)
    {
        foreach (var gone in new[] { true, false })
        {
            var hit = false;
            var file = Changed(ThreeSlides(), (name, bytes) =>
            {
                if (name != part) return bytes;
                hit = true;
                return gone ? null : bytes[..(bytes.Length / 3)];
            });
            Assert.True(hit);
            using var package = OfficePackage.Open(file);
            var p = PresentationReader.Read(package);
            Assert.Equal(4, p.Slides.Length);
            var editor = new PresentationEditor(p, package);
            foreach (var s in p.Slides) Assert.NotNull(editor.Resolver(s).BackgroundOf(s));
            editor.Select(new TextPosition(new TextRef(p.Slides[0].Part, 2), 0, 0));
            editor.TypeText("still works");
            using var saved = OfficePackage.Open(PresentationWriter.Save(editor.Presentation, package));
            Assert.Equal("still works", PresentationReader.Read(saved).Slides[0].TitleText);
        }
    }
}
