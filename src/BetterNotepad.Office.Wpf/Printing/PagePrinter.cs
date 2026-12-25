using System.Printing;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Xps;
using System.Windows.Xps.Serialization;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>A paper the printer has, upright, in 1/96 inch, with the strip along each edge it cannot print on.</summary>
public sealed record PrinterPaper(double Width, double Height, Thickness Unprintable = default)
{
    /// <summary>The driver's own description, put into the ticket of a page.</summary>
    public PageMediaSize? Media { get; init; }
}

/// <summary>What the pages of a job are laid on: the papers of the printer, and the one that is used when a page's own is not there.</summary>
public sealed record PrintSettings
{
    public static readonly PrinterPaper A4 = new(793.7, 1122.5);

    public PrinterPaper Usual { get; init; } = A4;

    public IReadOnlyList<PrinterPaper> Papers { get; init; } = [];

    /// <summary>Zero-based pages in the order they print; null = all.</summary>
    public IReadOnlyList<int>? Pages { get; init; }

    /// <summary>Copies made by repeating the pages, for printers that cannot do it themselves.</summary>
    public int Copies { get; init; } = 1;

    public bool Collate { get; init; } = true;
}

/// <summary>
/// Lays pages on paper and spools them. Every page gets the paper it was made for when the printer has it, upright or turned as the page
/// is; otherwise it goes on the usual paper, made smaller if it must be.
/// </summary>
public static class PagePrinter
{
    /// <summary>Two sizes that are meant to be the same differ by rounding only: 2 mm.</summary>
    private const double Same = 7.6;

    /// <summary>The pages as they go to the printer (also into XPS files).</summary>
    public static DocumentPaginator CreatePaginator(IReadOnlyList<PrintPage> pages, PrintSettings settings, IProgress<int>? progress = null, CancellationToken ct = default) => new Paginator(pages, settings, progress, ct);

    /// <summary>Writes the pages; each gets a ticket with its own paper and orientation.</summary>
    public static void Write(XpsDocumentWriter writer, IReadOnlyList<PrintPage> pages, PrintSettings settings, PrintTicket? ticket = null, IProgress<int>? progress = null, CancellationToken ct = default)
    {
        var paginator = new Paginator(pages, settings, progress, ct);
        writer.WritingPrintTicketRequired += (_, e) =>
        {
            if (e.CurrentPrintTicketLevel == PrintTicketLevel.FixedDocumentSequencePrintTicket) e.CurrentPrintTicket = ticket;
            else if (e.CurrentPrintTicketLevel == PrintTicketLevel.FixedPagePrintTicket) e.CurrentPrintTicket = paginator.TicketOf(Math.Clamp(e.Sequence - 1, 0, paginator.PageCount - 1));
        };
        writer.Write(paginator);
        ct.ThrowIfCancellationRequested();
    }

    /// <summary>The paper for a page of this size (points), and whether it is turned.</summary>
    internal static (PrinterPaper Paper, bool Landscape) PaperFor(double width, double height, PrintSettings settings)
    {
        double w = width * 96 / 72, h = height * 96 / 72, across = Math.Min(w, h), along = Math.Max(w, h);
        PrinterPaper? best = null;
        var bestOff = double.MaxValue;
        foreach (var p in settings.Papers.Prepend(settings.Usual))
        {
            var off = Math.Max(Math.Abs(Math.Min(p.Width, p.Height) - across), Math.Abs(Math.Max(p.Width, p.Height) - along));
            if (off > Same || off >= bestOff) continue;
            (best, bestOff) = (p, off);
        }
        return (best ?? settings.Usual, w > h + 1);
    }

    private static Size SizeOf(PrinterPaper p, bool landscape)
    {
        double across = Math.Min(p.Width, p.Height), along = Math.Max(p.Width, p.Height);
        return landscape ? new Size(along, across) : new Size(across, along);
    }

    /// <summary>Page points → place on the paper as it lies (turned for a wide page).</summary>
    internal static Matrix Place(double width, double height, PrinterPaper paper, bool landscape)
    {
        const double toDip = 96.0 / 72;
        double w = width * toDip, h = height * toDip;
        var on = SizeOf(paper, landscape);
        var m = new Matrix(toDip, 0, 0, toDip, 0, 0);
        if (w <= on.Width + Same && h <= on.Height + Same)
        {
            m.Translate(Math.Max(0, (on.Width - w) / 2), Math.Max(0, (on.Height - h) / 2));
            return m;
        }
        // larger than the paper: into what can be printed on
        var u = paper.Unprintable;
        if (landscape) u = new Thickness(u.Top, u.Right, u.Bottom, u.Left);
        double roomW = Math.Max(1, on.Width - u.Left - u.Right), roomH = Math.Max(1, on.Height - u.Top - u.Bottom), k = Math.Min(roomW / w, roomH / h);
        m.Scale(k, k);
        m.Translate(u.Left + (roomW - w * k) / 2, u.Top + (roomH - h * k) / 2);
        return m;
    }

    private sealed class Paginator(IReadOnlyList<PrintPage> pages, PrintSettings settings, IProgress<int>? progress, CancellationToken ct) : DocumentPaginator
    {
        private readonly IReadOnlyList<int> _order = Order(pages.Count, settings);
        private Size _size = SizeOf(settings.Usual, false);

        private static IReadOnlyList<int> Order(int count, PrintSettings s)
        {
            var once = s.Pages ?? [.. Enumerable.Range(0, count)];
            if (s.Copies <= 1) return once;
            return s.Collate ? [.. Enumerable.Range(0, s.Copies).SelectMany(_ => once)] : [.. once.SelectMany(p => Enumerable.Repeat(p, s.Copies))];
        }

        public override bool IsPageCountValid => true;
        public override int PageCount => _order.Count;
        public override Size PageSize { get => _size; set => _size = value; }
        public override IDocumentPaginatorSource? Source => null;

        public PrintTicket TicketOf(int pageNumber)
        {
            var page = pages[_order[pageNumber]];
            var (paper, landscape) = PaperFor(page.Width, page.Height, settings);
            var upright = SizeOf(paper, false);
            return new PrintTicket { PageOrientation = landscape ? PageOrientation.Landscape : PageOrientation.Portrait, PageMediaSize = paper.Media ?? new PageMediaSize(upright.Width, upright.Height) };
        }

        public override DocumentPage GetPage(int pageNumber)
        {
            ct.ThrowIfCancellationRequested();
            if ((uint)pageNumber >= (uint)_order.Count || (uint)_order[pageNumber] >= (uint)pages.Count) return DocumentPage.Missing;
            var page = pages[_order[pageNumber]];
            var (paper, landscape) = PaperFor(page.Width, page.Height, settings);
            var visual = new DrawingVisual();
            using (PrintScope.Enter(300))
            using (var dc = visual.RenderOpen())
            {
                dc.PushTransform(new MatrixTransform(Place(page.Width, page.Height, paper, landscape)));
                // what a page draws beyond its edge is not part of it
                dc.PushClip(new RectangleGeometry(new Rect(0, 0, page.Width, page.Height)));
                page.Draw(dc);
                dc.Pop();
                dc.Pop();
            }
            progress?.Report(pageNumber + 1);
            var full = new Rect(SizeOf(paper, landscape));
            return new DocumentPage(visual, full.Size, full, full);
        }
    }
}
