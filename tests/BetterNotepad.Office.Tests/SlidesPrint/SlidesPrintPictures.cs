using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.Printing;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.SlidesPrint;

/// <summary>Pictures of the print view of presentations in both themes, and of single pages, for looking at (into BN_SLIDES_PRINT_OUT or tests\output); they also show that nothing in it throws.</summary>
[Collection(Ribbon.RibbonUi.Name)]
public sealed class SlidesPrintPictures
{
    private const double Width = 1280, Height = 900;

    private static readonly DateTime Now = new(2026, 12, 23, 12, 0, 0);

    private static string Output => Environment.GetEnvironmentVariable("BN_SLIDES_PRINT_OUT") is { Length: > 0 } o ? o : Path.Combine(Path.GetDirectoryName(GridHarness.Output)!, "slides-print");

    private static string? File(string name) => SlideSamples.CorpusFiles().FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == name);

    private static void Save(BitmapSource picture, string name)
    {
        Directory.CreateDirectory(Output);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(picture));
        using var stream = System.IO.File.Create(Path.Combine(Output, name + ".png"));
        encoder.Save(stream);
    }

    private static void View(string file, string name, SlidesPrintOptions? options = null, Action<SlidesPrintSession>? act = null, double height = Height)
    {
        if (File(file) is not { } path) return;
        PagePainter.Immediate = true;
        OfficeMotion.Enabled = static () => false;
        foreach (var dark in new[] { false, true })
            GridHarness.OnUi(() =>
            {
                var (package, presentation) = SlideSamples.Open(path);
                using var _p = package;
                var host = new PrintHost(new System.Windows.Controls.Border());
                host.Resources.MergedDictionaries.Add(PrintViewPictures.PanelTheme(dark));
                using var session = new SlidesPrintSession(presentation, package, new TextLayouter(), new FakePrinters(), SlidesPrintTexts.Polish, new SlidesPrintStart(1, [1, 2, 3], file + ".pptx") { Options = options, Now = Now });
                host.Show(session.Panel, session.Pages);
                Settle();
                act?.Invoke(session);
                Settle();
                Save(GridHarness.Draw(host, Width, height), $"{name}-{(dark ? "dark" : "light")}");
                host.Hide();

                void Settle()
                {
                    for (var i = 0; i < 4000 && (session.Model.IsWorking || i == 0); i++)
                    {
                        Thread.Sleep(5);
                        GridHarness.Pump();
                    }
                    for (var i = 0; i < 2; i++)
                    {
                        GridHarness.Arrange(host, Width, height);
                        GridHarness.Pump();
                    }
                }
            });
    }

    [Fact]
    public void WholeSlides() => View("01-thesis-defence", "view-slides");

    [Fact]
    public void DarkSlides() => View("20-dark-variants", "view-dark", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 4 });

    [Fact]
    public void DarkSlidesOnWhite() => View("20-dark-variants", "view-dark-white", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 4, WhiteBackground = true });

    [Fact]
    public void Handouts() => View("17-long", "view-handouts", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6 }, static s => ((TextRow)s.Model.Rows.Single(r => r.Key == "slides")).Set("1-14"));

    [Fact]
    public void Notes() => View("12-notes-comments", "view-notes", new SlidesPrintOptions { Layout = PrintedLayout.Notes, Header = "Obrona pracy", Footer = "Katedra" });

    [Fact]
    public void HiddenSlides() => View("13-sections-hidden", "view-hidden", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 3 }, static s => s.Model.Job = s.Model.Job with { Copies = 3, Sides = PrintSides.LongEdge });

    [Fact]
    public void SmallWriting() => View("08-text-stress", "view-small", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 9 });

    [Fact]
    public void Outline() => View("01-thesis-defence", "view-outline", new SlidesPrintOptions { Layout = PrintedLayout.Outline });

    [Fact]
    public void EverythingInATallWindow() => View("12-notes-comments", "view-tall", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 4, Comments = true, Down = true, Header = "Obrona pracy" }, static s => s.Model.Job = s.Model.Job with { Copies = 2 }, 1180);

    /// <summary>Pages in every kind of layout and ink, side by side.</summary>
    [Fact]
    public void Pages() => PdfCheck.Sta(() =>
    {
        foreach (var (file, slides) in new[] { ("20-dark-variants", 8), ("12-notes-comments", 4), ("04-shapes", 6), ("02-company-report", 6), ("03-tables", 6), ("06-pictures", 6), ("21-equations", 5) })
        {
            if (File(file) is not { } path) continue;
            var (package, presentation) = SlideSamples.Open(path);
            using var _p = package;
            var layouter = new TextLayouter();
            var renderer = new SlideRenderer(package, layouter);
            Strip("handout", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6 });
            Strip("white", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6, WhiteBackground = true });
            Strip("gray", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6, Ink = PrintInk.Gray });
            Strip("bw", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6, Ink = PrintInk.BlackAndWhite });
            Strip("notes", new SlidesPrintOptions { Layout = PrintedLayout.Notes, Comments = true });
            Strip("outline", new SlidesPrintOptions { Layout = PrintedLayout.Outline });

            void Strip(string kind, SlidesPrintOptions o)
            {
                var pages = SlidesPrinting.Pages(presentation, package, renderer, layouter, o, SlidesPrintTexts.Polish, [.. Enumerable.Range(0, Math.Min(slides, presentation.Slides.Length))], false, Now);
                const double k = 1.6;
                var shown = pages.Take(3).ToList();
                double w = shown.Sum(static p => p.Width + 10) * k, h = shown.Max(static p => p.Height) * k;
                var visual = new DrawingVisual();
                using (PrintScope.Enter(72 * k))
                using (var dc = visual.RenderOpen())
                {
                    dc.DrawRectangle(Brushes.Gray, null, new Rect(0, 0, w, h));
                    double x = 0;
                    foreach (var p in shown)
                    {
                        dc.PushTransform(new MatrixTransform(k, 0, 0, k, x, 0));
                        dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, p.Width, p.Height));
                        p.Draw(dc);
                        dc.Pop();
                        x += (p.Width + 10) * k;
                    }
                }
                var bitmap = new RenderTargetBitmap((int)w, (int)h, 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(visual);
                Save(bitmap, $"page-{file}-{kind}");
            }
        }
    });
}
