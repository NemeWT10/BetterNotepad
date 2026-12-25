using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.Printing;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Pdf;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.SlidesPrint;

/// <summary>Presentations as pages: which slides, how they lie on the paper, colors, links, bookmarks, the panel's model, pictures of slides. Nothing here knows a real printer.</summary>
public sealed class SlidesPrintTests
{
    private static readonly DateTime Now = new(2026, 12, 23, 12, 0, 0);

    private const string White = "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>", Dark = "<p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"101830\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>";

    private static string Words(int id, double y, string text, string color, string look = "") =>
        Deck.Shape(id, 60, y, 840, 60, look.Length > 0 ? look : "<a:noFill/>", text: $"<a:r><a:rPr lang=\"pl-PL\" sz=\"2400\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></a:rPr><a:t>{text}</a:t></a:r>");

    private static string Title(string text) => Deck.Placeholder(2, "title", 0, 0, 0, 0, text);

    /// <summary>Slides with titles "Slide 1"…; some hidden.</summary>
    private static (OfficePackage Package, Presentation Presentation) Many(int count, params int[] hidden)
    {
        var (package, _) = Deck.Of([.. Enumerable.Range(1, count).Select(static i => Title($"Slide {i}"))]);
        foreach (var i in hidden) package.SetText($"ppt/slides/slide{i}.xml", package.ReadText($"ppt/slides/slide{i}.xml").Replace("<p:sld ", "<p:sld show=\"0\" "), "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");
        return (package, PresentationReader.Read(package));
    }

    private static IReadOnlyList<PrintPage> Pages((OfficePackage Package, Presentation Presentation) deck, SlidesPrintOptions? options = null, IReadOnlyList<int>? slides = null, bool pdf = false)
    {
        var layouter = new TextLayouter();
        return SlidesPrinting.Pages(deck.Presentation, deck.Package, new SlideRenderer(deck.Package, layouter), layouter, options ?? new SlidesPrintOptions { Paper = "A4" }, SlidesPrintTexts.English, slides, pdf, Now);
    }

    private static PrintSource Source((OfficePackage Package, Presentation Presentation) deck)
    {
        var layouter = new TextLayouter();
        return new PrintSource(deck.Presentation, deck.Package, new SlideRenderer(deck.Package, layouter), layouter, SlidesPrintTexts.English) { Now = Now };
    }

    private static List<SlideSheet> Sheets((OfficePackage Package, Presentation Presentation) deck, SlidesPrintOptions o) => new SheetBuilder(Source(deck), o with { Paper = "A4" }, [.. Enumerable.Range(0, deck.Presentation.Slides.Length)]).Build();

    // ───────────── the texts ─────────────

    [Fact]
    public void EveryTextIsThereInBothLanguages()
    {
        Assert.All(SlidesPrintTexts.All, static t => Assert.True(t.Value.Pl.Trim().Length > 0 && t.Value.En.Trim().Length > 0 && t.Key.StartsWith("print.slides.", StringComparison.Ordinal), t.Key));
        Assert.All(SlidesPrintTexts.All.Keys.Where(static k => k.EndsWith(".2", StringComparison.Ordinal)), static k => Assert.True(SlidesPrintTexts.All.ContainsKey(k[..^2] + ".1") && SlidesPrintTexts.All.ContainsKey(k[..^2] + ".5"), k));
        Assert.All(SlidesPrintTexts.All, static t => Assert.Equal(t.Value.Pl.Count(static c => c == '{'), t.Value.En.Count(static c => c == '{')));
        Assert.Empty(SlidesPrintTexts.All.Keys.Intersect(PrintTexts.All.Keys));
    }

    // ───────────── how slides lie on the paper ─────────────

    [Theory]
    [InlineData(1, 1)]
    [InlineData(2, 7)]
    [InlineData(3, 5)]
    [InlineData(4, 4)]
    [InlineData(6, 3)]
    [InlineData(9, 2)]
    public void HandoutsHoldTheirSlidesInsideThePaper(int per, int pages)
    {
        var deck = Many(per == 1 ? 1 : 13);
        using var _ = deck.Package;
        foreach (var fill in new[] { true, false })
            foreach (bool? turned in new bool?[] { null, true, false })
            {
                var sheets = Sheets(deck, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = per, Fill = fill, Landscape = turned });
                Assert.Equal(pages, sheets.Count);
                Assert.Equal(Enumerable.Range(0, deck.Presentation.Slides.Length), sheets.SelectMany(static s => s.Slides).Select(static s => s.Index));
                foreach (var s in sheets)
                {
                    var paper = new Rect(0, 0, s.Width, s.Height);
                    paper.Inflate(-17.9, -17.9);
                    Assert.All(s.Slides, p => Assert.True(paper.Contains(p.At), $"{per} {fill} {turned}: {p.At}"));
                    Assert.All(s.Slides, static p => Assert.Equal(16.0 / 9, p.At.Width / p.At.Height, 3));
                    for (var i = 0; i < s.Slides.Count; i++)
                        for (var k = 0; k < i; k++) Assert.False(s.Slides[i].At.IntersectsWith(s.Slides[k].At));
                    Assert.Equal(per == 3, s.Rules.Count > 0);
                }
            }
    }

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    [InlineData(6)]
    public void SlidesFillThePaper(int per)
    {
        var deck = Many(per);
        using var _ = deck.Package;
        SlideSheet Make(bool fill) => Sheets(deck, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = per, Fill = fill, Landscape = fill ? null : false })[0];
        double Share(SlideSheet s) => s.Slides.Sum(static p => p.At.Width * p.At.Height) / (s.Width * s.Height);
        Assert.True(Share(Make(true)) > 1.3 * Share(Make(false)), $"{Share(Make(true)):P0} against {Share(Make(false)):P0}");
        // they reach the edges at least in one direction
        var sheet = Make(true);
        var all = sheet.Slides.Aggregate(Rect.Empty, static (r, p) => Rect.Union(r, p.At));
        Assert.True(all.Width > sheet.Width - 40 || all.Height > sheet.Height - 90);
    }

    [Fact]
    public void AcrossAndDown()
    {
        var deck = Many(6);
        using var _ = deck.Package;
        var across = Sheets(deck, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6 })[0].Slides;
        var down = Sheets(deck, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 6, Down = true })[0].Slides;
        Assert.True(across[1].At.X > across[0].At.X && Math.Abs(across[1].At.Y - across[0].At.Y) < 0.01);
        Assert.True(down[1].At.Y > down[0].At.Y && Math.Abs(down[1].At.X - down[0].At.X) < 0.01);
    }

    [Fact]
    public void WholeSlidesOnPaperAndInAPdf()
    {
        var deck = Many(3, 2);
        using var _ = deck.Package;
        var paper = Pages(deck);
        Assert.Equal(2, paper.Count);
        Assert.Equal((842, 595), (Math.Round(paper[0].Width), Math.Round(paper[0].Height)));
        var pdf = Pages(deck, pdf: true);
        Assert.Equal((960, 540), (pdf[0].Width, pdf[0].Height));
        Assert.Equal(842, Math.Round(Pages(deck, new SlidesPrintOptions { Paper = "A4", PdfInSlideSize = false }, pdf: true)[0].Width));
        Assert.Equal(3, Pages(deck, new SlidesPrintOptions { Hidden = true }).Count);
        Assert.Single(Pages(deck, slides: [1]));
    }

    // ───────────── links and bookmarks ─────────────

    private static (OfficePackage Package, Presentation Presentation) Linked()
    {
        return Deck.Make(
        [
            Title("First") + Deck.Shape(5, 100, 200, 300, 60, text: "<a:r><a:rPr sz=\"2000\"><a:hlinkClick r:id=\"rIdWeb\"/></a:rPr><a:t>address</a:t></a:r>")
                + Deck.Shape(6, 500, 300, 100, 50).Replace("<p:cNvPr id=\"6\" name=\"Shape 6\"/>", "<p:cNvPr id=\"6\" name=\"Shape 6\"><a:hlinkClick r:id=\"rIdSlide\" action=\"ppaction://hlinksldjump\"/></p:cNvPr>")
                + Deck.Shape(7, 700, 300, 100, 50).Replace("<p:cNvPr id=\"7\" name=\"Shape 7\"/>", "<p:cNvPr id=\"7\" name=\"Shape 7\"><a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump=nextslide\"/></p:cNvPr>")
                + Deck.Shape(8, 800, 400, 100, 50).Replace("<p:cNvPr id=\"8\" name=\"Shape 8\"/>", "<p:cNvPr id=\"8\" name=\"Shape 8\"><a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump=endshow\"/></p:cNvPr>"),
            Title("Second"), Title("Third"),
        ], more: p =>
        {
            p.AddRel("ppt/slides/slide1.xml", "hyperlink", "https://example.com/a", true, "rIdWeb");
            p.AddRel("ppt/slides/slide1.xml", "slide", "ppt/slides/slide3.xml", false, "rIdSlide");
        });
    }

    [Fact]
    public void LinksLeadToAddressesAndSlides()
    {
        var deck = Linked();
        using var _ = deck.Package;
        var links = Pages(deck, pdf: true)[0].Links;
        Assert.Equal(3, links.Count);
        var web = Assert.Single(links, static l => l.Url == "https://example.com/a");
        Assert.True(new Rect(100, 200, 300, 60).Contains(web.Area) && web.Area.Width > 40, web.Area.ToString());
        Assert.Contains(links, static l => l.Url is null && l.TargetPage == 2 && Math.Abs(l.Area.X - 500) < 0.1);
        Assert.Contains(links, static l => l.Url is null && l.TargetPage == 1 && Math.Abs(l.Area.X - 700) < 0.1);
        // on handouts all of them are on one page, at their places
        var sheet = Pages(deck, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 3 });
        Assert.Single(sheet);
        Assert.Equal(3, sheet[0].Links.Count);
        Assert.All(sheet[0].Links.Where(static l => l.Url is null), static l => Assert.True(l is { TargetPage: 0, TargetTop: > 200 }));
        // a slide that is not printed cannot be jumped to
        Assert.Equal(2, Pages(deck, slides: [0, 1])[0].Links.Count);
    }

    [Fact]
    public void BookmarksAreTheTitles()
    {
        var deck = Many(4);
        using var _ = deck.Package;
        Assert.Equal(["Slide 1", "Slide 2", "Slide 3", "Slide 4"], Pages(deck).SelectMany(static p => p.Bookmarks).Select(static b => b.Title));
        foreach (var o in new[] { new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 2 }, new SlidesPrintOptions { Layout = PrintedLayout.Notes }, new SlidesPrintOptions { Layout = PrintedLayout.Outline } })
            Assert.Equal(4, Pages(deck, o).Sum(static p => p.Bookmarks.Count));
        var sectioned = deck.Presentation with { Sections = [new SlideSection("{A}", "Start", [deck.Presentation.Slides[0].Id]), new SlideSection("{B}", "Rest", [.. deck.Presentation.Slides.Skip(1).Select(static s => s.Id)])] };
        Assert.Equal([(1, "Start"), (2, "Slide 1"), (1, "Rest"), (2, "Slide 2"), (2, "Slide 3"), (2, "Slide 4")], Pages((deck.Package, sectioned)).SelectMany(static p => p.Bookmarks).Select(static b => (b.Level, b.Title)));
    }

    [Fact]
    public void ThePdfHasTextLinksTitleAndLanguage() => PdfCheck.Sta(() =>
    {
        var deck = Linked();
        using var _ = deck.Package;
        var path = PdfCheck.Export("slides-links", Pages(deck, pdf: true), SlidesPrinting.Information(deck.Presentation, deck.Package, "talk"));
        Assert.Contains("address", PdfCheck.Text(path, 0));
        Assert.Contains("Third", PdfCheck.Text(path, 2));
        var raw = Encoding.Latin1.GetString(File.ReadAllBytes(path));
        Assert.Contains("https://example.com/a", raw);
        Assert.Equal(3, raw.Split("/Subtype/Link").Length - 1);
        Assert.Contains("/DisplayDocTitle true", raw);
    });

    // ───────────── colors ─────────────

    private static Color[] Shoot(PrintPage page, params Point[] at)
    {
        var bitmap = Picture(page);
        return [.. at.Select(p =>
        {
            var b = new byte[4];
            bitmap.CopyPixels(new Int32Rect((int)(p.X * 1.0), (int)(p.Y * 1.0), 1, 1), b, 4, 0);
            return Color.FromRgb(b[2], b[1], b[0]);
        })];
    }

    private static BitmapSource Picture(PrintPage page)
    {
        var visual = new DrawingVisual();
        using (PrintScope.Enter(72))
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, page.Width, page.Height));
            page.Draw(dc);
        }
        var bitmap = new RenderTargetBitmap((int)page.Width, (int)page.Height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        return bitmap;
    }

    /// <summary>The darkest pixel of a stretch: letters are thin.</summary>
    private static int Darkest(PrintPage page, Int32Rect area)
    {
        var b = new byte[area.Width * area.Height * 4];
        Picture(page).CopyPixels(area, b, area.Width * 4, 0);
        return Enumerable.Range(0, b.Length / 4).Min(i => (b[4 * i] + b[4 * i + 1] + b[4 * i + 2]) / 3);
    }

    [Fact]
    public void OnWhiteLightWritingBecomesDarkUnlessItStandsOnSomething() => PdfCheck.Sta(() =>
    {
        var deck = Deck.Make([Words(5, 100, "MMMM", "FFFFFF") + Words(6, 300, "MMMM", "FFFFFF", "<a:solidFill><a:srgbClr val=\"0000C0\"/></a:solidFill>")], background: Dark);
        using var _ = deck.Package;
        var own = Pages(deck, pdf: true)[0];
        Assert.True(Shoot(own, new Point(20, 20))[0].R < 40);
        var page = Pages(deck, new SlidesPrintOptions { WhiteBackground = true }, pdf: true)[0];
        Assert.Equal(Colors.White, Shoot(page, new Point(20, 20))[0]);
        Assert.True(Darkest(page, new Int32Rect(60, 100, 200, 60)) < 60, "writing on the paper is dark");
        // the box keeps its fill and its white writing
        Assert.Equal(Color.FromRgb(0, 0, 0xC0), Shoot(page, new Point(880, 340))[0]);
        var bitmap = Picture(page);
        var b = new byte[200 * 50 * 4];
        bitmap.CopyPixels(new Int32Rect(65, 305, 200, 50), b, 200 * 4, 0);
        Assert.Contains(Enumerable.Range(0, b.Length / 4), i => b[4 * i + 2] > 200);
    });

    [Fact]
    public void ARectangleOverTheWholeSlideCountsAsBackground() => PdfCheck.Sta(() =>
    {
        var deck = Deck.Make([Deck.Shape(4, 0, 0, 960, 540, "<a:solidFill><a:srgbClr val=\"202020\"/></a:solidFill>") + Words(5, 100, "MMMM", "FFFFFF")]);
        using var _ = deck.Package;
        Assert.True(Source(deck).IsDark(deck.Presentation.Slides[0]));
        var page = Pages(deck, new SlidesPrintOptions { WhiteBackground = true }, pdf: true)[0];
        Assert.Equal(Colors.White, Shoot(page, new Point(20, 20))[0]);
        Assert.True(Darkest(page, new Int32Rect(60, 100, 200, 60)) < 60);
    });

    [Fact]
    public void GraysAndBlackAndWhite() => PdfCheck.Sta(() =>
    {
        var deck = Deck.Of(Deck.Shape(5, 100, 100, 200, 100, Deck.Red) + Deck.Shape(6, 400, 100, 200, 100, "<a:noFill/><a:ln w=\"76200\">" + Deck.Blue + "</a:ln>", "line"));
        using var _ = deck.Package;
        var gray = Shoot(Pages(deck, new SlidesPrintOptions { Ink = PrintInk.Gray }, pdf: true)[0], new Point(200, 150))[0];
        Assert.True(gray.R == gray.G && gray.G == gray.B && gray.R is > 60 and < 100, gray.ToString());
        var page = Pages(deck, new SlidesPrintOptions { Ink = PrintInk.BlackAndWhite }, pdf: true)[0];
        var (inside, line) = Shoot(page, new Point(200, 150), new Point(500, 150)) is [var a, var b] ? (a, b) : default;
        Assert.Equal(Colors.White, inside);
        Assert.Equal(Colors.Black, line);
        Assert.True(Darkest(page, new Int32Rect(98, 120, 5, 20)) < 200, "the area keeps an edge");
    });

    [Theory]
    [InlineData(255, 255, 255)]
    [InlineData(255, 230, 120)]
    [InlineData(180, 220, 255)]
    [InlineData(127, 219, 202)]
    public void DarkenedColorsCanBeRead(byte r, byte g, byte b) => Assert.True(Light.Contrast(Light.Of(Light.Darkened(Color.FromRgb(r, g, b))), 1) >= 4.5);

    // ───────────── words ─────────────

    [Fact]
    public void TheOutlineHasTitlesAndLevels() => PdfCheck.Sta(() =>
    {
        var deck = Deck.Of(Title("Plan") + Deck.Placeholder(3, "body", 0, 0, 0, 0, "One\n<a:pPr lvl=\"1\"/><a:r><a:rPr/><a:t>Below</a:t></a:r>", 1) + Deck.Shape(9, 10, 10, 50, 50, text: "Loose words"), Title("End"));
        using var _ = deck.Package;
        var pages = Pages(deck, new SlidesPrintOptions { Layout = PrintedLayout.Outline, Paper = "A4" });
        var page = Assert.Single(pages);
        Assert.True(page.Width < page.Height);
        var text = PdfCheck.Text(PdfCheck.Export("slides-outline", pages), 0);
        foreach (var words in new[] { "Plan", "One", "Below", "End", "12/23/2026" }) Assert.Contains(words, text);
        Assert.DoesNotContain("Loose", text);
    });

    [Fact]
    public void LongTextsGoOnOnTheNextPage()
    {
        var deck = Many(2);
        using var _ = deck.Package;
        var source = Source(deck);
        var column = new TextColumn(50, 250);
        for (var i = 0; i < 12; i++) column.Add(source.Write(string.Concat(Enumerable.Repeat(PrintSource.Paragraph(PrintSource.Run("words", 12)), i == 5 ? 40 : 3)), 300), 20, 10, 1);
        Assert.True(column.Page > 4);
        Assert.All(column.Placed, static p => Assert.True(p.Lines.At.Y + p.Lines.From >= 49.9 && p.Lines.At.Y + p.Lines.To <= 251));
        // every line is there once
        Assert.Equal(11 * 3 + 40, column.Placed.Sum(static p => p.Lines.Flow.Lines.Count(l => l.Box.Top >= p.Lines.From - 0.01 && l.Box.Bottom <= p.Lines.To + 0.01)));
        foreach (var page in column.Placed.GroupBy(static p => p.Page))
        {
            var y = 0.0;
            foreach (var (_, lines, _) in page)
            {
                Assert.True(lines.At.Y + lines.From >= y - 0.01);
                y = lines.At.Y + lines.To;
            }
        }
    }

    [Fact]
    public void NotesThatAreTooLongGoOn() => PdfCheck.Sta(() =>
    {
        var deck = Noted(string.Join('\n', Enumerable.Range(1, 90).Select(static i => $"Remark{i}")));
        using var _ = deck.Package;
        var pages = Pages(deck, new SlidesPrintOptions { Layout = PrintedLayout.Notes, Paper = "A4" });
        Assert.True(pages.Count >= 4, pages.Count.ToString());
        Assert.Equal(2, pages.Sum(static p => p.Bookmarks.Count));
        var path = PdfCheck.Export("slides-notes", pages);
        var words = Enumerable.Range(0, pages.Count).SelectMany(i => PdfCheck.Text(path, i).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).Where(static w => w.StartsWith("Remark", StringComparison.Ordinal)).ToList();
        Assert.Equal(Enumerable.Range(1, 90).Select(static i => $"Remark{i}"), words);
        Assert.Contains("Slide 1", PdfCheck.Text(path, 0)); // the slide itself is on the page
    });

    /// <summary>Two slides, the first with notes.</summary>
    private static (OfficePackage Package, Presentation Presentation) Noted(string notes)
    {
        var (package, _) = Many(2);
        var names = $"xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";
        package.SetText("ppt/notesSlides/notesSlide1.xml", $"<?xml version=\"1.0\"?><p:notes {names}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{Deck.Placeholder(2, "sldImg", 54, 90, 432, 243, "")}{Deck.Placeholder(3, "body", 54, 346, 432, 280, notes, 1)}</p:spTree></p:cSld></p:notes>",
            "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml");
        package.AddRel("ppt/slides/slide1.xml", "notesSlide", "ppt/notesSlides/notesSlide1.xml");
        package.AddRel("ppt/notesSlides/notesSlide1.xml", "slide", "ppt/slides/slide1.xml");
        return (package, PresentationReader.Read(package));
    }

    [Fact]
    public void MarksOfCommentsStandBesideEachOther()
    {
        var deck = Many(1);
        using var _ = deck.Package;
        var slide = deck.Presentation.Slides[0];
        var same = Enumerable.Range(0, 30).Select(static i => new SlideComment(i.ToString(), "a", null, "text") { Position = i % 2 == 0 ? (400000, 300000) : null });
        var marks = CommentPages.Marks(Source(deck), slide.With(slide.Loaded with { Comments = [.. same] }));
        Assert.Equal(30, marks.Count);
        Assert.All(marks, static m => Assert.True(new Rect(0, 0, 960, 540).Contains(m)));
        for (var i = 0; i < marks.Count; i++)
            for (var k = 0; k < i; k++) Assert.False(marks[i].IntersectsWith(marks[k]), $"{k} {i}");
    }

    [Fact]
    public void OnPaperThePagesLieAsTheyAre() => PdfCheck.Sta(() =>
    {
        var deck = Many(3);
        using var _ = deck.Package;
        var paper = PagePrinter.CreatePaginator(Pages(deck), new PrintSettings { Copies = 2 });
        Assert.Equal(6, paper.PageCount);
        var page = paper.GetPage(5);
        Assert.True(page.Size.Width > page.Size.Height && page.Size.Width > 1100, page.Size.ToString());
    });

    // ───────────── the model of the panel ─────────────

    private static void Model((OfficePackage Package, Presentation Presentation) deck, Action<SlidesPrintModel, Action> test, SlidesPrintOptions? options = null, SlidesPrintStart? start = null) => GridHarness.OnUi(() =>
    {
        using var _ = deck.Package;
        using var model = new SlidesPrintModel(deck.Presentation, deck.Package, new TextLayouter(), SlidesPrintTexts.English, (start ?? new SlidesPrintStart(1, [0, 2], "talk.pptx")) with { Options = (options ?? new SlidesPrintOptions()) with { Paper = "A4" }, Now = Now });
        test(model, () =>
        {
            for (var i = 0; i < 6000 && model.IsWorking; i++)
            {
                Thread.Sleep(5);
                GridHarness.Pump();
            }
            Assert.False(model.IsWorking);
        });
    });

    private static T Row<T>(PrintModel m, string key) where T : PrintRow => (T)m.Rows.Concat(m.PrinterRows).Single(r => r.Key == key);

    [Fact]
    public void TheSentenceAndWhatIsPrinted() => Model(Many(12), static (m, wait) =>
    {
        wait();
        Assert.Equal("12 slides, 12 pages, A4 landscape", m.Summary);
        Row<TilesRow>(m, "layout").Set(1);
        Row<SegmentsRow>(m, "count").Set(3);
        wait();
        Assert.Equal("12 slides, 3 pages, A4 landscape", m.Summary);
        Row<SegmentsRow>(m, "orientation").Set(0);
        m.Job = m.Job with { Copies = 2 };
        wait();
        Assert.Equal("12 slides, 3 pages, A4 portrait, 2 copies", m.Summary);
        Row<ChoiceRow>(m, "what").Set("current");
        wait();
        Assert.Equal([1], m.Slides);
        Row<ChoiceRow>(m, "what").Set("selection");
        wait();
        Assert.Equal([0, 2], m.Slides);
        var range = Row<TextRow>(m, "slides");
        Assert.True(range.Set("1-3;5"));
        wait();
        Assert.Equal([0, 1, 2, 4], m.Slides);
        Assert.False(range.Set("x"));
        Assert.Equal("1-3;5", range.Value());
        Assert.True(range.Set(""));
        wait();
        Assert.Equal(12, m.Slides.Count);
    });

    [Fact]
    public void RangesAreInTheNumbersTheSlidesShow()
    {
        var (package, _) = Many(5);
        package.SetText("ppt/presentation.xml", package.ReadText("ppt/presentation.xml").Replace("<p:presentation ", "<p:presentation firstSlideNum=\"5\" "), "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");
        Model((package, PresentationReader.Read(package)), static (m, wait) =>
        {
            Assert.Equal([1, 2], m.Parse("6-7"));
            Assert.Null(m.Parse("3"));
            Assert.Null(m.Parse("12"));
            wait();
        });
    }

    /// <summary>Eight slides with the numbers 5 to 12, two of them hidden: the field, the note and the pages say the same numbers.</summary>
    [Fact]
    public void RangesAndNotesOfADeckThatBeginsWithFive()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => Path.GetFileName(f).StartsWith("13-", StringComparison.Ordinal)) is not { } file) return;
        var deck = SlideSamples.Open(file);
        var slides = deck.Item2;
        Model(deck, (m, wait) =>
        {
            wait();
            Assert.Equal((5, 8), (slides.FirstNumber, slides.Slides.Length));
            Assert.Equal("e.g. 5-7; 9", m.RangeHint);
            Assert.Contains(m.Notes, static n => n.Detail is { } d && d.Contains("8, 11", StringComparison.Ordinal));
            // the numbers of the note, typed into the field, are the hidden slides
            Assert.Equal([3, 6], m.Parse("8; 11"));
            Assert.All(m.Parse("8; 11")!, i => Assert.True(slides.Slides[i].Hidden));
            Assert.Equal([0, 1, 2], m.Parse("5-7"));
            Assert.Equal([5, 6, 7], m.Parse("10-"));
            Assert.Null(m.Parse("1-3"));
        });
    }

    [Fact]
    public void HiddenSlidesAreMentionedAndCanBePrinted() => Model(Many(5, 2, 4), static (m, wait) =>
    {
        wait();
        Assert.Equal(3, m.Pages.Count);
        var note = Assert.Single(m.Notes);
        Assert.True(note.Quiet);
        Assert.Contains("2, 4", note.Detail);
        note.Fix!();
        wait();
        Assert.Equal(5, m.Pages.Count);
        Assert.Empty(m.Notes);
        // the slide in front is printed although it is hidden
        m.Options = m.Options with { Hidden = false };
        Row<ChoiceRow>(m, "what").Set("current");
        wait();
        Assert.Equal([1], m.Slides);
    });

    [Fact]
    public void DarkSlidesOfferAWhiteBackground() => Model(Deck.Make([Title("a"), Title("b")], background: Dark), static (m, wait) =>
    {
        wait();
        var note = Assert.Single(m.Notes);
        note.Fix!();
        wait();
        Assert.True(m.Options.WhiteBackground);
        Assert.Empty(m.Notes);
    });

    [Fact]
    public void EmptyNotesPagesCanBeLeftOut() => Model(Noted("A remark"), static (m, wait) =>
    {
        wait();
        Assert.Equal(2, m.Pages.Count);
        Assert.Single(m.Notes).Fix!();
        wait();
        Assert.Equal([0], m.Slides);
        Assert.True(Assert.Single(m.Notes).Quiet);
    }, new SlidesPrintOptions { Layout = PrintedLayout.Notes });

    [Fact]
    public void WritingTooSmallToReadOffersFewerSlides() => Model(Deck.Of([.. Enumerable.Repeat(Words(5, 100, "Fairly many small words", "000000").Replace("sz=\"2400\"", "sz=\"1200\""), 9)]), static (m, wait) =>
    {
        wait();
        var note = Assert.Single(m.Notes);
        note.Fix!();
        wait();
        Assert.True(m.Options.PerPage < 9);
    }, new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 9 });

    [Fact]
    public void ThePanelPrintsAndSavesWhatTheModelSays()
    {
        PagePainter.Immediate = true;
        OfficeMotion.Enabled = static () => false;
        GridHarness.OnUi(() =>
        {
            var deck = Many(7);
            using var _ = deck.Package;
            var printers = new FakePrinters();
            using var session = new SlidesPrintSession(deck.Presentation, deck.Package, new TextLayouter(), printers, SlidesPrintTexts.English, new SlidesPrintStart(0, [], "talk.pptx") { Options = new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 2, Ink = PrintInk.Gray } });
            Wait(() => !session.Model.IsWorking);
            Row<ChoiceRow>(session.Model, "sides").Set(PrintSides.LongEdge);
            session.Model.Job = session.Model.Job with { Copies = 2 };
            Finish(session.Panel.PrintAsync());
            var (pages, job) = Assert.Single(printers.Printed);
            Assert.Equal(4, pages);
            Assert.True(job is { Gray: true, Sides: PrintSides.LongEdge, Copies: 2, Pages: null, Name: "talk.pptx" });
            session.Model.Options = new SlidesPrintOptions();
            Wait(() => !session.Model.IsWorking);
            Directory.CreateDirectory(PdfCheck.Folder);
            var path = Path.Combine(PdfCheck.Folder, "slides-panel.pdf");
            Finish(session.Panel.SavePdfAsync(path));
            var doc = PdfDocumentHandle.OpenAsync(path).GetAwaiter().GetResult();
            Assert.Equal(7, doc.PageCount);
            Assert.Equal(960, doc.GetPageSize(0).Width, 1);
            doc.DisposeAsync().AsTask().GetAwaiter().GetResult();

            static void Wait(Func<bool> until)
            {
                for (var i = 0; i < 6000 && !until(); i++)
                {
                    Thread.Sleep(5);
                    GridHarness.Pump();
                }
                Assert.True(until());
            }

            static void Finish(Task work)
            {
                Wait(() => work.IsCompleted);
                work.GetAwaiter().GetResult();
            }
        });
    }

    [Theory]
    [InlineData(PrintSides.LongEdge, System.Printing.Duplexing.TwoSidedLongEdge)]
    [InlineData(PrintSides.One, System.Printing.Duplexing.OneSided)]
    [InlineData(PrintSides.AsPrinter, null)]
    public void BothSidesGoIntoTheTicket(PrintSides sides, System.Printing.Duplexing? expected)
    {
        var ticket = new System.Printing.PrintTicket();
        WindowsPrinters.Settle(new PrintJob { Sides = sides }, ticket, [], PrintSettings.A4, 1, false, System.Printing.OutputColor.Grayscale);
        Assert.Equal(expected, ticket.Duplexing);
    }

    [Fact]
    public void SettingsOfTheFileAreTheFirstOnes()
    {
        var (package, _) = Many(2);
        package.SetText("ppt/presProps.xml", $"<p:presentationPr xmlns:p=\"{Namespaces.P}\"><p:prnPr prnWhat=\"handouts4\" clrMode=\"gray\" hiddenSlides=\"1\" frameSlides=\"1\"/></p:presentationPr>", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml");
        package.AddRel("ppt/presentation.xml", "presProps", "ppt/presProps.xml");
        using var _p = package;
        Assert.True(SlidesPrintOptions.Of(PresentationReader.Read(package)) is { Layout: PrintedLayout.Handouts, PerPage: 4, Ink: PrintInk.Gray, Hidden: true, Frame: true });
    }

    // ───────────── cancelling, pictures ─────────────

    [Fact]
    public async Task APdfCanBeCancelledAndLeavesNothing()
    {
        var deck = Many(40);
        using var _ = deck.Package;
        using var stop = new CancellationTokenSource();
        var folder = Directory.CreateDirectory(Path.Combine(PdfCheck.Folder, Path.GetRandomFileName())).FullName;
        try
        {
            var seen = new List<int>();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => PdfWriter.WriteAsync(Pages(deck, pdf: true), Path.Combine(folder, "a.pdf"), null, new Told(n =>
            {
                seen.Add(n);
                if (n == 5) stop.Cancel();
            }), stop.Token));
            Assert.Equal([1, 2, 3, 4, 5], seen);
            Assert.Empty(Directory.GetFiles(folder));
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    private sealed class Told(Action<int> tell) : IProgress<int>
    {
        public void Report(int value) => tell(value);
    }

    [Fact]
    public async Task SlidesBecomePictures()
    {
        var deck = Many(3);
        using var _ = deck.Package;
        var folder = Directory.CreateDirectory(Path.Combine(PdfCheck.Folder, Path.GetRandomFileName())).FullName;
        try
        {
            var all = new SlidePictureRequest([0, 1, 2], 1000, false, false);
            var first = await SlidePictures.SaveAsync(deck.Presentation, deck.Package, new TextLayouter(), all, folder, "talk", SlidesPrintTexts.English);
            Assert.Equal(["Slide 01.png", "Slide 02.png", "Slide 03.png"], first.Select(Path.GetFileName));
            var frame = BitmapFrame.Create(new Uri(first[0]), BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
            Assert.Equal((1000, 563), (frame.PixelWidth, frame.PixelHeight));
            // a second time into a folder of its own
            var second = await SlidePictures.SaveAsync(deck.Presentation, deck.Package, new TextLayouter(), all with { Jpeg = true }, folder, "talk", SlidesPrintTexts.English);
            Assert.NotEqual(Path.GetDirectoryName(first[0]), Path.GetDirectoryName(second[0]));
            Assert.Equal([0xFF, 0xD8], File.ReadAllBytes(second[0])[..2]);
            var one = Assert.Single(await SlidePictures.SaveAsync(deck.Presentation, deck.Package, new TextLayouter(), all with { Slides = [1] }, folder, "talk", SlidesPrintTexts.English));
            Assert.Equal((folder, "talk - Slide 02.png"), (Path.GetDirectoryName(one), Path.GetFileName(one)));
            // given up half way: nothing stays
            using var stop = new CancellationTokenSource();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => SlidePictures.SaveAsync(deck.Presentation, deck.Package, new TextLayouter(), all, folder, "other", SlidesPrintTexts.English, new Told(_ => stop.Cancel()), stop.Token));
            Assert.False(Directory.Exists(Path.Combine(folder, "other")));
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void TheClipboardGetsABitmapAndAPng() => PdfCheck.Sta(() =>
    {
        var deck = Many(1);
        using var _ = deck.Package;
        var picture = SlidePictures.Draw(deck.Presentation, deck.Presentation.Slides[0], new SlideRenderer(deck.Package, new TextLayouter()), 640);
        var data = SlidePictures.ForClipboard(picture);
        Assert.True(data.GetDataPresent(DataFormats.Bitmap) && data.GetDataPresent("PNG"));
    });

    [Fact]
    public void TheFormAsksForSlidesFormatAndWidth()
    {
        SlidePictureRequest? asked = null;
        var form = SlidePictures.Form(SlidesPrintTexts.Polish, 5, 3, [1, 2], r => asked = r);
        form.Done(new Dictionary<string, object> { ["what"] = 1, ["format"] = 1, ["width"] = 1280.0, ["to"] = 1 });
        Assert.True(asked is { Width: 1280, Jpeg: true, ToClipboard: true } && asked.Slides.SequenceEqual([1, 2]));
        form.Done(new Dictionary<string, object> { ["what"] = 2, ["format"] = 0, ["width"] = 1920.0, ["to"] = 0 });
        Assert.Equal(5, asked!.Slides.Count);
    }

    // ───────────── the corpus ─────────────

    public static TheoryData<string> Corpus() => SlideSamples.Corpus();

    /// <summary>What the PDF shows is what the screen shows, for whole slides and for every ink.</summary>
    [Theory]
    [MemberData(nameof(Corpus))]
    public void ThePdfLooksLikeOurOwnDrawing(string file) => PdfCheck.Sta(() =>
    {
        if (file.Length == 0) return;
        var deck = SlideSamples.Open(file);
        using var _ = deck.Package;
        var name = Path.GetFileNameWithoutExtension(file);
        var some = Enumerable.Range(0, deck.Presentation.Slides.Length).Take(3).ToList();
        foreach (var (kind, o) in new[] { ("slides", new SlidesPrintOptions()), ("bw", new SlidesPrintOptions { Layout = PrintedLayout.Handouts, PerPage = 4, Ink = PrintInk.BlackAndWhite }), ("white", new SlidesPrintOptions { Layout = PrintedLayout.Notes, WhiteBackground = true, Ink = PrintInk.Gray }) })
        {
            var pages = Pages(deck, o, some, true);
            var path = PdfCheck.Export($"slides-{name}-{kind}", pages, SlidesPrinting.Information(deck.Presentation, deck.Package, name));
            using (PrintScope.Enter(150))
            {
                var d = PdfCheck.Difference(PdfCheck.Draw(pages[0]), PdfCheck.Render(path, 0), $"slides-{name}-{kind}");
                Assert.True(d < 0.05, $"{name} {kind}: {PdfCheck.Percent(d)}");
            }
        }
    });
}
