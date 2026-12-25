using BetterNotepad.Office.Wpf.Printing;

using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Printing;

public class PdfFidelityTests(ITestOutputHelper output)
{
    private void Check(string name, Func<PrintPage> page, double limit) => PdfCheck.Sta(() =>
    {
        var difference = PdfCheck.Compare(name, page());
        output.WriteLine($"{name}: {PdfCheck.Percent(difference)} of the inked pixels differ");
        Assert.True(difference <= limit, $"{name}: {PdfCheck.Percent(difference)} differ, see {PdfCheck.Folder}");
    });

    [Fact]
    public void TextLooksTheSame() => Check("text", SamplePages.Text, 0.03);

    [Fact]
    public void ShapesLookTheSame() => Check("shapes", SamplePages.Shapes, 0.01);

    [Fact]
    public void GradientsLookTheSame() => Check("gradients", SamplePages.Gradients, 0.01);

    [Fact]
    public void OpacityClipsAndTransformsLookTheSame() => Check("effects", SamplePages.Effects, 0.01);

    [Fact]
    public void PicturesAndTilesLookTheSame() => Check("pictures", () => SamplePages.Pictures(SamplePages.Jpeg(150, 100).Picture), 0.02);

    /// <summary>The comparison itself: it has to see text that sits half a point away from where it belongs.</summary>
    [Fact]
    public void AShiftOfHalfAPointIsSeen() => PdfCheck.Sta(() =>
    {
        var page = SamplePages.Text();
        var moved = new PrintPage(page.Width, page.Height, dc =>
        {
            dc.PushTransform(new System.Windows.Media.TranslateTransform(0.5, 0.5));
            page.Draw(dc);
            dc.Pop();
        });
        var difference = PdfCheck.Difference(PdfCheck.Draw(page), PdfCheck.Draw(moved), "shifted");
        output.WriteLine($"shifted: {PdfCheck.Percent(difference)} differ");
        Assert.True(difference > 0.08, PdfCheck.Percent(difference));
    });
}
