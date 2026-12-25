using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>SVG drawings, which the app draws while the user goes on working, and themes out of other files.</summary>
public sealed class FromFilesTests
{
    private static readonly byte[] Svg = Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"200\" height=\"100\"/>");

    private static (byte[], double, double)? Drawn => (TestPicture.Png(64, 32).Bytes, 150, 75);

    /// <summary>One slide with a whole theme, as real files have it.</summary>
    private static SlidesHarness Deck1() => SlidesHarness.Of([""], before: static e => e.SetTheme(ThemeGallery.All[0].ToXml()));

    [Fact]
    public void An_svg_goes_in_with_a_picture_for_older_programs() => SlidesHarness.Run(() =>
    {
        using var h = Deck1();
        h.DrawSvg = static _ => Task.FromResult(Drawn);
        h.Picked = [new PickedFile("Logo.svg", Svg)];
        h.View.RunCommand("slides.picture");
        var picture = Assert.IsType<PictureShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Equal(2, picture.OwnBox!.Value.Width / (double)picture.OwnBox!.Value.Height, 2);
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(h.Editor));
        Assert.Contains(saved.PartNames, static n => n.EndsWith(".svg", StringComparison.Ordinal));
        Assert.Contains(saved.PartNames, static n => n.EndsWith(".png", StringComparison.Ordinal));
    });

    [Fact]
    public void While_it_is_drawn_the_user_goes_on_and_it_still_lands_on_its_slide() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of(["", ""]);
        var waiting = new TaskCompletionSource<(byte[], double, double)?>();
        h.DrawSvg = _ => waiting.Task;
        h.Picked = [new PickedFile("Logo.svg", Svg), new PickedFile("b.png", TestPicture.Png(20, 20).Bytes)];
        var first = h.Document.Slides[0].Part;
        int before = h.Document.Slides[0].Shapes.Length, other = h.Document.Slides[1].Shapes.Length;
        h.View.RunCommand("slides.picture");
        Assert.Equal(before, h.Document.Slides[0].Shapes.Length);
        h.View.GoToSlide(1);
        waiting.SetResult(Drawn);
        SlidesHarness.Pump();
        Assert.Equal((before + 2, other), (h.Document.Slides[0].Shapes.Length, h.Document.Slides[1].Shapes.Length));
        Assert.Equal(first, h.Editor.Selection.Page);
        Assert.True(h.Editor.Undo());
        Assert.Equal(before, h.Document.Slides[0].Shapes.Length);
    });

    [Fact]
    public void When_its_slide_is_gone_nothing_comes() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of(["", ""]);
        var waiting = new TaskCompletionSource<(byte[], double, double)?>();
        h.DrawSvg = _ => waiting.Task;
        h.Picked = [new PickedFile("Logo.svg", Svg)];
        h.View.RunCommand("slides.picture");
        h.Editor.SelectSlides([h.Document.Slides[0].Part]);
        h.Editor.DeleteSlides();
        var after = h.Document;
        waiting.SetResult(Drawn);
        SlidesHarness.Pump();
        Assert.Same(after, h.Document);
    });

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void A_drawing_that_cannot_be_drawn_changes_nothing(bool throws) => SlidesHarness.Run(() =>
    {
        using var h = Deck1();
        h.DrawSvg = _ => throws ? Task.FromException<(byte[], double, double)?>(new InvalidOperationException()) : Task.FromResult<(byte[], double, double)?>(null);
        h.Picked = [new PickedFile("Logo.svg", Svg)];
        var before = h.Document;
        h.View.RunCommand("slides.picture");
        SlidesHarness.Pump();
        Assert.Same(before, h.Document);
    });

    /// <summary>A theme file as PowerPoint writes it: the theme hangs on a manager.</summary>
    private static byte[] Thmx(string theme)
    {
        using var p = OfficePackage.CreateEmpty();
        p.SetText("theme/theme/themeManager.xml", "<a:themeManager xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>", "application/vnd.openxmlformats-officedocument.themeManager+xml");
        p.SetText("theme/theme/theme1.xml", theme, "application/vnd.openxmlformats-officedocument.theme+xml");
        p.AddRel("", "officeDocument", "theme/theme/themeManager.xml");
        p.AddRel("theme/theme/themeManager.xml", "theme", "theme/theme/theme1.xml");
        return p.ToBytes();
    }

    private static byte[] FileWith(ThemeDesign design)
    {
        using var p = NewPresentation.Create();
        p.SetText("ppt/theme/theme1.xml", design.ToXml());
        return p.ToBytes();
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void The_look_of_another_file(bool themeFile) => SlidesHarness.Run(() =>
    {
        var design = ThemeGallery.All[2];
        using var h = Deck1();
        var own = h.Document.Masters[0].Theme.Fragment.Xml;
        h.PickedTheme = new PickedFile(themeFile ? "look.thmx" : "other.pptx", themeFile ? Thmx(design.ToXml()) : FileWith(design));
        h.View.RunCommand("slides.theme.file");
        Assert.Equal(design.Fonts.Major, h.Editor.Resolver(h.Editor.Page!).Theme.MajorLatin);
        SlideDump.RoundTrip(h.Editor);
        // the look the file came with is still the first choice
        h.View.RunCommand("slides.theme", "own");
        Assert.Equal(own, h.Document.Masters[0].Theme.Fragment.Xml);
    });

    [Fact]
    public void A_file_without_a_theme_changes_nothing() => SlidesHarness.Run(() =>
    {
        using var h = Deck1();
        var before = h.Document;
        foreach (var bytes in new[] { [], "no package"u8.ToArray(), [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0], Thmx("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"x\"/>"), Thmx("<a:theme"), TestPicture.Png(4, 4).Bytes })
        {
            Assert.Null(ThemeFile.Open(bytes));
            h.PickedTheme = new PickedFile("x.thmx", bytes);
            h.View.RunCommand("slides.theme.file");
            Assert.Same(before, h.Document);
        }
    });
}
