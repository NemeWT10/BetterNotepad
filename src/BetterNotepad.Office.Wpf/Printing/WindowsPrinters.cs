using System.Printing;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>The printers Windows knows.</summary>
public sealed class WindowsPrinters : IPrinters
{
    private static readonly EnumeratedPrintQueueTypes[] Kinds = [EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections];

    public async Task<IReadOnlyList<PrinterInfo>> ListAsync()
    {
        IReadOnlyList<PrinterInfo> found = [];
        await StaTask.Run("BetterNotepad.Printers", () => found = List(), CancellationToken.None).ConfigureAwait(false);
        return found;
    }

    /// <summary>The spooler is off, or a driver does not answer.</summary>
    private static bool IsPrinterTrouble(Exception ex) => ex is PrintSystemException or COMException or InvalidOperationException or ArgumentException;

    private static List<PrinterInfo> List()
    {
        var list = new List<PrinterInfo>();
        try
        {
            using var server = new LocalPrintServer();
            string? usual = null;
            try
            {
                using var q = LocalPrintServer.GetDefaultPrintQueue();
                usual = q?.FullName;
            }
            catch (Exception ex) when (IsPrinterTrouble(ex))
            {
                // none is marked as the usual one
            }
            foreach (var q in server.GetPrintQueues(Kinds))
                using (q) list.Add(new PrinterInfo(q.Name, q.FullName, q.FullName == usual));
        }
        catch (Exception ex) when (IsPrinterTrouble(ex))
        {
            // what was found so far, maybe nothing
        }
        return [.. list.OrderByDescending(p => p.IsDefault).ThenBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase)];
    }

    private static PrintQueue Find(LocalPrintServer server, string id)
    {
        if (id.Length == 0) return LocalPrintServer.GetDefaultPrintQueue();
        foreach (var q in server.GetPrintQueues(Kinds))
            if (q.FullName == id) return q;
        throw new InvalidOperationException(id); // it was removed meanwhile
    }

    public Task PrintAsync(IReadOnlyList<PrintPage> pages, PrintJob job, IProgress<int>? progress = null, CancellationToken ct = default) =>
        StaTask.Run("BetterNotepad.Print", () =>
        {
            using var server = new LocalPrintServer();
            using var queue = Find(server, job.Printer);
            var ticket = job.Ticket?.Clone() ?? queue.UserPrintTicket ?? new PrintTicket();
            PrintCapabilities? can = null;
            try
            {
                can = queue.GetPrintCapabilities(ticket);
            }
            catch (Exception ex) when (IsPrinterTrouble(ex))
            {
                // the driver does not tell: the usual paper, and copies are made here
            }
            var settings = Settle(job, ticket, Papers(can), UsualOf(can, ticket), can?.MaxCopyCount ?? 1, can?.CollationCapability.Contains(Collation.Collated) == true,
                can?.OutputColorCapability.Contains(OutputColor.Grayscale) == true ? OutputColor.Grayscale : OutputColor.Monochrome);
            queue.CurrentJobSettings.Description = job.Name;
            PagePrinter.Write(PrintQueue.CreateXpsDocumentWriter(queue), pages, settings, ticket, progress, ct);
        }, ct);

    /// <summary>Divides a job between the driver (what it can do goes into the ticket) and the pages (the rest).</summary>
    internal static PrintSettings Settle(PrintJob job, PrintTicket ticket, IReadOnlyList<PrinterPaper> papers, PrinterPaper usual, int maxCopies, bool collates, OutputColor gray)
    {
        var byDriver = job.Copies <= maxCopies && (job.Copies == 1 || !job.Collate || collates);
        ticket.CopyCount = byDriver ? job.Copies : 1;
        if (byDriver && job.Copies > 1) ticket.Collation = job.Collate ? Collation.Collated : Collation.Uncollated;
        if (job.Gray) ticket.OutputColor = gray;
        if (job.Sides != PrintSides.AsPrinter) ticket.Duplexing = job.Sides switch { PrintSides.LongEdge => Duplexing.TwoSidedLongEdge, PrintSides.ShortEdge => Duplexing.TwoSidedShortEdge, _ => Duplexing.OneSided };
        return new PrintSettings { Usual = usual, Papers = papers, Pages = job.Pages, Copies = byDriver ? 1 : job.Copies, Collate = job.Collate };
    }

    private static Thickness Unprintable(PrintCapabilities? can)
    {
        if (can?.PageImageableArea is not { } a || can.OrientedPageMediaWidth is not { } w || can.OrientedPageMediaHeight is not { } h || w > h) return new Thickness(16);
        return new Thickness(Math.Max(0, a.OriginWidth), Math.Max(0, a.OriginHeight), Math.Max(0, w - a.OriginWidth - a.ExtentWidth), Math.Max(0, h - a.OriginHeight - a.ExtentHeight));
    }

    private static List<PrinterPaper> Papers(PrintCapabilities? can)
    {
        var edge = Unprintable(can);
        return can is null ? [] : [.. can.PageMediaSizeCapability.Where(m => m is { Width: > 50, Height: > 50 }).Select(m => new PrinterPaper(m.Width!.Value, m.Height!.Value, edge) { Media = m })];
    }

    private static PrinterPaper UsualOf(PrintCapabilities? can, PrintTicket ticket) => ticket.PageMediaSize is { Width: > 50, Height: > 50 } m
        ? new PrinterPaper(m.Width!.Value, m.Height!.Value, Unprintable(can)) { Media = m } : PrintSettings.A4 with { Unprintable = Unprintable(can) };

    public PrintJob? MoreSettings(PrintJob job, int pageCount)
    {
        var dialog = new PrintDialog { UserPageRangeEnabled = true, MinPage = 1, MaxPage = (uint)Math.Max(1, pageCount) };
        try
        {
            using var server = new LocalPrintServer();
            dialog.PrintQueue = Find(server, job.Printer);
        }
        catch (Exception ex) when (IsPrinterTrouble(ex))
        {
            // the dialog starts with the usual printer
        }
        if (job.Ticket is not null) dialog.PrintTicket = job.Ticket.Clone();
        dialog.PrintTicket.CopyCount = job.Copies;
        if (job.Sides != PrintSides.AsPrinter) dialog.PrintTicket.Duplexing = job.Sides switch { PrintSides.LongEdge => Duplexing.TwoSidedLongEdge, PrintSides.ShortEdge => Duplexing.TwoSidedShortEdge, _ => Duplexing.OneSided };
        if (job.Pages is { Count: > 0 } pages && pages[^1] - pages[0] == pages.Count - 1)
        {
            dialog.PageRangeSelection = PageRangeSelection.UserPages;
            dialog.PageRange = new PageRange(pages[0] + 1, pages[^1] + 1);
        }
        if (dialog.ShowDialog() != true) return null;
        var (range, ticket) = (dialog.PageRange, dialog.PrintTicket.Clone());
        return job with
        {
            Printer = dialog.PrintQueue?.FullName ?? job.Printer, Ticket = ticket, Copies = Math.Max(1, ticket.CopyCount ?? 1), Collate = ticket.Collation != Collation.Uncollated, Gray = ticket.OutputColor is OutputColor.Grayscale or OutputColor.Monochrome,
            Sides = ticket.Duplexing switch { Duplexing.TwoSidedLongEdge => PrintSides.LongEdge, Duplexing.TwoSidedShortEdge => PrintSides.ShortEdge, Duplexing.OneSided => PrintSides.One, _ => PrintSides.AsPrinter },
            Pages = dialog.PageRangeSelection == PageRangeSelection.UserPages ? PageRanges.Parse($"{Math.Min(range.PageFrom, range.PageTo)}-{Math.Max(range.PageFrom, range.PageTo)}", pageCount) : null,
        };
    }
}
