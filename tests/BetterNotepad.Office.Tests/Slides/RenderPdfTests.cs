using System.Windows;
using BetterNotepad.Office.Tests.Printing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Slides in a PDF look as on the screen: every kind of fill, line and effect goes through the PDF writer and back through PDFium.</summary>
public sealed class RenderPdfTests(Xunit.Abstractions.ITestOutputHelper output)
{
    private static PrintPage Page(ISlideScene scene) => new(scene.Width, scene.Height, dc =>
    {
        // both sides as for paper: no lines fitted to pixels
        using var paper = PrintScope.Enter(220);
        scene.Draw(dc);
    });

    [Theory]
    [InlineData("04-shapes")]
    [InlineData("05-connectors-groups")]
    [InlineData("06-pictures")]
    [InlineData("09-themes-masters")]
    [InlineData("19-wordart-scripts")]
    [InlineData("20-dark-variants")]
    [InlineData("gradients")]
    [InlineData("backgrounds")]
    [InlineData("picture-crop")]
    public void SlidesLookTheSameInAPdf(string deck)
    {
        var path = SlideSamples.CorpusFiles().Select(static f => Path.GetDirectoryName(Path.GetDirectoryName(f))!).Distinct().SelectMany(d => new[] { Path.Combine(d, "pptx", deck + ".pptx"), Path.Combine(d, "micro", deck + ".pptx") }).FirstOrDefault(File.Exists);
        if (path is null) return;
        PdfCheck.Sta(() =>
        {
            var (package, p) = SlideSamples.Open(path);
            using (package)
            {
                var renderer = new SlideRenderer(package, new TextLayouter());
                for (var i = 0; i < p.Slides.Length; i++)
                {
                    var difference = PdfCheck.Compare($"{deck}-{i + 1}", Page(renderer.Create(p, p.Slides[i], new SceneOptions(SceneUse.Print) { DecodeInPlace = true })));
                    output.WriteLine($"{deck} {i + 1}: {PdfCheck.Percent(difference)} of the inked pixels differ");
                    Assert.True(difference <= 0.06, $"slide {i + 1}: {PdfCheck.Percent(difference)} differ, see {PdfCheck.Folder}");
                }
            }
        });
    }
}
