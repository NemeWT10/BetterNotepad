using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Printers that only remember what they were given.</summary>
internal sealed class FakePrinters : IPrinters
{
    public List<PrinterInfo> Known { get; } = [new("Biuro, parter", "office", true), new("Drukarka testowa", "test")];

    public List<(int Pages, PrintJob Job)> Printed { get; } = [];

    /// <summary>What the system's dialog would answer.</summary>
    public Func<PrintJob, PrintJob?> Dialog { get; set; } = static _ => null;

    /// <summary>Called before each page is taken.</summary>
    public Action<int>? OnPage { get; set; }

    public Task<IReadOnlyList<PrinterInfo>> ListAsync() => Task.FromResult<IReadOnlyList<PrinterInfo>>(Known);

    public Task PrintAsync(IReadOnlyList<PrintPage> pages, PrintJob job, IProgress<int>? progress = null, CancellationToken ct = default)
    {
        for (var i = 0; i < pages.Count; i++)
        {
            OnPage?.Invoke(i);
            ct.ThrowIfCancellationRequested();
            _ = pages[i];
            progress?.Report(i + 1);
        }
        Printed.Add((pages.Count, job));
        return Task.CompletedTask;
    }

    public PrintJob? MoreSettings(PrintJob job, int pageCount) => Dialog(job);
}
