using System.Printing;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Xps.Packaging;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Nothing here touches a printer: pages are taken from the paginator, or spooled into an XPS file.</summary>
public class PagePrinterTests
{
    private static readonly PrinterPaper A4 = new(793.7, 1122.5, new Thickness(16)), A3 = new(1122.5, 1587.4, new Thickness(16)), Letter = new(816, 1056, new Thickness(16));

    private static readonly PrintSettings Settings = new() { Usual = A4, Papers = [A4, A3] };

    private static PrintPage Box(double width, double height, Brush brush) => new(width, height, dc => dc.DrawRectangle(brush, null, new Rect(0, 0, width / 2, height / 2)));

    private static Rect Placed(double width, double height, PrintSettings settings)
    {
        var (paper, landscape) = PagePrinter.PaperFor(width, height, settings);
        return Rect.Transform(new Rect(0, 0, width, height), PagePrinter.Place(width, height, paper, landscape));
    }

    private static void Same(Rect expected, Rect actual)
    {
        Assert.Equal(expected.X, actual.X, 0.5);
        Assert.Equal(expected.Y, actual.Y, 0.5);
        Assert.Equal(expected.Width, actual.Width, 0.5);
        Assert.Equal(expected.Height, actual.Height, 0.5);
    }

    [Fact]
    public void EveryPageGetsItsOwnPaperAndOrientation()
    {
        Assert.Equal((A4, false), PagePrinter.PaperFor(595.32, 841.92, Settings));
        Assert.Equal((A4, true), PagePrinter.PaperFor(841.92, 595.32, Settings));
        Assert.Equal((A3, false), PagePrinter.PaperFor(841.9, 1190.6, Settings));
        Same(new Rect(0, 0, 793.7, 1122.5), Placed(595.32, 841.92, Settings));
        Same(new Rect(0, 0, 1122.5, 793.7), Placed(841.92, 595.32, Settings));
    }

    [Fact]
    public void APaperThePrinterDoesNotHaveGoesOnTheUsualOne()
    {
        var onlyLetter = new PrintSettings { Usual = Letter, Papers = [Letter] };
        // A4 is higher than Letter: shrunk into what can be printed on, in the middle
        var a4 = Placed(595.32, 841.92, onlyLetter);
        Assert.Equal(1056 - 32, a4.Height, 0.5);
        Assert.Equal(816 / 2.0, a4.X + a4.Width / 2, 0.5);
        var a3 = Placed(1190.6, 841.9, onlyLetter);
        Assert.True(a3.Left >= 15.9 && a3.Top >= 15.9 && a3.Right <= 1056 - 15.9 && a3.Bottom <= 816 - 15.9, a3.ToString());
        // a smaller page keeps its size
        Same(new Rect((816 - 400) / 2.0, (1056 - 600) / 2.0, 400, 600), Placed(300, 450, onlyLetter));
    }

    [Theory]
    [InlineData("1-3, 5", "0,1,2,4")]
    [InlineData("3-1", "2,1,0")]
    [InlineData("8-", "7,8,9")]
    [InlineData("-2;10", "0,1,9")]
    [InlineData("2,2,1-3", "1,0,2")]
    [InlineData("9-99", "8,9")]
    [InlineData("11", null)]
    [InlineData("", null)]
    [InlineData("0", null)]
    [InlineData("a", null)]
    [InlineData("-", null)]
    public void PageRangesAsTyped(string text, string? expected) => Assert.Equal(expected, PageRanges.Parse(text, 10) is { } p ? string.Join(',', p) : null);

    [Fact]
    public void PageRangesAreShownShort() => Assert.Equal("1-3, 5", PageRanges.Show([0, 1, 2, 4]));

    [Fact]
    public void CopiesAreMadeByTheDriverOrByRepeatingPages()
    {
        PrintJob job = new() { Copies = 3, Collate = true, Gray = true };
        var ticket = new PrintTicket();
        var s = WindowsPrinters.Settle(job, ticket, [A4], A4, 99, true, OutputColor.Grayscale);
        Assert.Equal((3, Collation.Collated, OutputColor.Grayscale, 1), (ticket.CopyCount, ticket.Collation, ticket.OutputColor, s.Copies));
        ticket = new PrintTicket();
        s = WindowsPrinters.Settle(job, ticket, [A4], A4, 1, false, OutputColor.Monochrome);
        Assert.Equal((1, OutputColor.Monochrome, 3), (ticket.CopyCount, ticket.OutputColor, s.Copies));

        var drawn = new List<int>();
        PrintPage[] pages = [new(100, 100, _ => drawn.Add(1)), new(100, 100, _ => drawn.Add(2))];
        PdfCheck.Sta(() =>
        {
            foreach (var collate in new[] { true, false })
            {
                var paginator = PagePrinter.CreatePaginator(pages, Settings with { Copies = 2, Collate = collate });
                for (var i = 0; i < paginator.PageCount; i++) paginator.GetPage(i);
            }
        });
        Assert.Equal([1, 2, 1, 2, 1, 1, 2, 2], drawn);
    }

    [Fact]
    public void ThePaginatorDrawsTheChosenPages() => PdfCheck.Sta(() =>
    {
        PrintPage[] pages = [Box(595.3, 841.9, Brushes.Red), Box(595.3, 841.9, Brushes.Lime), Box(841.9, 595.3, Brushes.Blue)];
        var paginator = PagePrinter.CreatePaginator(pages, Settings with { Pages = [2, 0] });
        Assert.Equal(2, paginator.PageCount);
        Assert.Equal(1122.5, paginator.GetPage(0).Size.Width, 0.1);
        Assert.Equal(793.7, paginator.GetPage(1).Size.Width, 0.1);

        Color At(int page, int x, int y)
        {
            var bitmap = new RenderTargetBitmap(1123, 1123, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(paginator.GetPage(page).Visual);
            var pixel = new byte[4];
            bitmap.CopyPixels(new Int32Rect(x, y, 1, 1), pixel, 4, 0);
            return Color.FromArgb(pixel[3], pixel[2], pixel[1], pixel[0]);
        }
        Assert.Equal(Colors.Blue, At(0, 20, 20));
        Assert.Equal(0, At(0, 20, 500).A);
        Assert.Equal(Colors.Red, At(1, 20, 20));
    });

    [Fact]
    public void AnXpsFileGetsThePagesWithTheirOwnTickets() => PdfCheck.Sta(() =>
    {
        Directory.CreateDirectory(PdfCheck.Folder);
        var path = Path.Combine(PdfCheck.Folder, "print.xps");
        File.Delete(path);
        var done = new List<int>();
        PrintPage[] pages = [new(595.3, 841.9, SamplePages.Text().Draw), Box(841.9, 595.3, Brushes.Blue), Box(841.9, 1190.6, Brushes.Red)];
        using (var xps = new XpsDocument(path, FileAccess.ReadWrite))
            PagePrinter.Write(XpsDocument.CreateXpsDocumentWriter(xps), pages, Settings, new PrintTicket { CopyCount = 2 }, new Collect(done));
        Assert.Equal([1, 2, 3], done);

        using var written = new XpsDocument(path, FileAccess.Read);
        var tickets = written.FixedDocumentSequenceReader.FixedDocuments.SelectMany(d => d.FixedPages).Select(p => p.PrintTicket).ToList();
        Assert.Equal([PageOrientation.Portrait, PageOrientation.Landscape, PageOrientation.Portrait], tickets.Select(t => t.PageOrientation!.Value));
        Assert.Equal(1122.5, tickets[2].PageMediaSize.Width!.Value, 1);
        Assert.Equal(2, written.FixedDocumentSequenceReader.PrintTicket.CopyCount);
    });

    [Fact]
    public void ACancelledJobStops() => PdfCheck.Sta(() =>
    {
        var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.Throws<OperationCanceledException>(() => PagePrinter.CreatePaginator([SamplePages.Text()], Settings, ct: cancelled.Token).GetPage(0));
    });

    [Fact]
    public void TwoPagesOnASheetKeepTheirLinks()
    {
        PrintPage[] pages =
        [
            new(600, 800, _ => { }) { Links = [new PageLink(new Rect(0, 0, 60, 20), null, 2, 400)] }, new(600, 800, _ => { }), new(600, 800, _ => { }) { Bookmarks = [new PageBookmark(1, "Third", 400)] },
        ];
        var two = PagesPerSheet.Two(pages);
        Assert.Equal(2, two.Count);
        Assert.Equal((800.0, 600.0), (two[0].Width, two[0].Height));
        var link = Assert.Single(two[0].Links);
        Assert.Equal(1, link.TargetPage);
        Assert.Equal(Assert.Single(two[1].Bookmarks).Top, link.TargetTop, 0.01);
        Assert.InRange(link.Area.Width, 25, 45);
    }

    private sealed class Collect(List<int> to) : IProgress<int>
    {
        public void Report(int value) => to.Add(value);
    }
}
