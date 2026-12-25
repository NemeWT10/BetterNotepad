using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>How the show runs: read, changed, saved.</summary>
public sealed class ShowSettingsTests
{
    private static string Properties(byte[] file)
    {
        using var package = OfficePackage.Open(file);
        return package.ReadText("ppt/presProps.xml");
    }

    private static ShowSettings Read(byte[] file)
    {
        using var package = OfficePackage.Open(file);
        return PresentationReader.Read(package).Show;
    }

    [Fact]
    public void EverySettingIsWrittenAndTakenBack()
    {
        using var package = NewPresentation.Create();
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        for (var i = 0; i < 4; i++) editor.AddSlide(1, editor.Presentation.Masters[0].Layouts[1].Part);
        var steps = 0;
        var usual = editor.Presentation.Show;
        Assert.Equal(new ShowSettings(), usual);
        editor.SetShow(usual);
        foreach (var next in new[]
                 {
                     usual with { Loop = true }, usual with { UseTimings = false }, usual with { WithoutAnimation = true }, usual with { WithoutNarration = true }, usual with { Mode = "kiosk", Loop = true }, usual with { Mode = "browse" }, usual with { Range = (2, 3) },
                 })
        {
            editor.SetShow(next);
            Assert.Equal(next, editor.Presentation.Show);
            Assert.Equal(next, Read(SlideDump.RoundTrip(editor)));
            Handout.Give($"show-{++steps}", SlideDump.RoundTrip(editor));
            editor.SetShow(usual);
            Assert.Contains("<p:showPr showNarration=\"1\"><p:present/><p:sldAll/></p:showPr>", Properties(SlideDump.RoundTrip(editor)));
            editor.Undo();
            editor.Undo();
            Assert.DoesNotContain("showPr", Properties(SlideDump.RoundTrip(editor)));
        }
        editor.SetShow(usual.WithPen(new ObjectColor(Rgba.Parse("00AA55"))) with { Range = (3, 99) });
        Assert.Equal((3, 5), editor.Presentation.Show.Range);
        Assert.Equal("00AA55", editor.Presentation.Show.PenColor!["val"]);
        Assert.Contains("<p:sldRg st=\"3\" end=\"5\"/><p:penClr><a:srgbClr val=\"00AA55\"/></p:penClr>", Properties(SlideDump.RoundTrip(editor)));
        Handout.Give("show-pen", SlideDump.RoundTrip(editor));
    }

    /// <summary>
    /// The file counts from the first slide, whatever number that has. PowerPoint 16 on five slides with the numbers 5 to 9: its window and
    /// its programs take only 5 to 9 and make st="2" end="3" of the slides 6 to 7; from a file with st="2" end="3" it reads 6 to 7.
    /// </summary>
    [Fact]
    public void TheRangeIsCountedFromTheFirstSlide()
    {
        using var package = OfficePackage.Open(RangeDeck(2, 3));
        var p = PresentationReader.Read(package);
        Assert.Equal(((2, 3), 6, 7), (p.Show.Range, p.NumberOf(p.Show.Range!.Value.From - 1), p.NumberOf(p.Show.Range.Value.To - 1)));
        var editor = new PresentationEditor(p, package);
        editor.SetShow(p.Show with { Range = null });
        editor.SetShow(editor.Presentation.Show with { Range = (2, 3) });
        Assert.Contains("<p:sldRg st=\"2\" end=\"3\"/>", Properties(SlideDump.RoundTrip(editor)));
        // another first number moves nothing, as in PowerPoint
        editor.SetFirstNumber(1);
        Assert.Contains("<p:sldRg st=\"2\" end=\"3\"/>", Properties(SlideDump.RoundTrip(editor)));
    }

    /// <summary>Five slides, the first with the number 5, and a range in the file; for asking PowerPoint how it counts.</summary>
    internal static byte[] RangeDeck(int from, int to)
    {
        using var package = NewPresentation.Create();
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        for (var i = 0; i < 4; i++) editor.AddSlide(1, editor.Presentation.Masters[0].Layouts[1].Part);
        editor.SetFirstNumber(5);
        editor.SetShow(editor.Presentation.Show with { Range = (1, 2) });
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(editor));
        saved.SetText("ppt/presProps.xml", System.Text.RegularExpressions.Regex.Replace(saved.ReadText("ppt/presProps.xml"), "<p:sldRg [^>]*/>", $"<p:sldRg st=\"{from}\" end=\"{to}\"/>"));
        return saved.ToBytes();
    }

    [Fact]
    public void TheDecksForPowerPoint()
    {
        Handout.Give("range-2-3", RangeDeck(2, 3));
        Handout.Give("range-6-7", RangeDeck(6, 7));
    }

    /// <summary>What we have no setting for stays.</summary>
    [Fact]
    public void TheRestStays()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.EndsWith("23-show.ppsx", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            Assert.Equal(("kiosk", true, false, "FF0000"), (p.Show.Mode, p.Show.Loop, p.Show.WithoutNarration, p.Show.PenColor!["val"]));
            package.SetText("ppt/presProps.xml", package.ReadText("ppt/presProps.xml").Replace("<p:sldAll/>", "<p:custShow id=\"0\"/>", StringComparison.Ordinal).Replace("</p:penClr>", "</p:penClr><p:extLst><p:ext uri=\"{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}\"><p14:laserClr xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\"><a:srgbClr val=\"00FF00\"/></p14:laserClr></p:ext></p:extLst>", StringComparison.Ordinal));
            var editor = new PresentationEditor(PresentationReader.Read(package), package);
            editor.SetShow(editor.Presentation.Show with { Loop = false, UseTimings = false });
            var text = Properties(PresentationWriter.Save(editor.Presentation, package));
            Assert.Contains("<p:showPr showNarration=\"1\" useTimings=\"0\"><p:kiosk/><p:custShow id=\"0\"/><p:penClr>", text);
            Assert.Contains("laserClr", text);
        }
    }
}
