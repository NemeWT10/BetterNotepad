using System.Printing;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>A printer as the print panel offers it.</summary>
/// <param name="Name">What Windows shows.</param>
/// <param name="Id">Its full name, for finding it again.</param>
public sealed record PrinterInfo(string Name, string Id, bool IsDefault = false);

/// <summary>One or both sides of the paper; <see cref="AsPrinter"/> leaves it to the printer's own settings.</summary>
public enum PrintSides { AsPrinter, One, LongEdge, ShortEdge }

/// <summary>What is handed to a printer besides the pages.</summary>
public sealed record PrintJob
{
    /// <summary><see cref="PrinterInfo.Id"/>; empty = the usual printer.</summary>
    public string Printer { get; init; } = "";

    public int Copies { get; init; } = 1;

    /// <summary>1 2 3, 1 2 3 instead of 1 1, 2 2, 3 3.</summary>
    public bool Collate { get; init; } = true;

    /// <summary>Zero-based pages in the order they print; null = all.</summary>
    public IReadOnlyList<int>? Pages { get; init; }

    public bool Gray { get; init; }

    public PrintSides Sides { get; init; }

    public string Name { get; init; } = "BetterNotepad";

    /// <summary>What was chosen in the printer's own dialog; the rest of the job wins over it.</summary>
    public PrintTicket? Ticket { get; init; }
}

/// <summary>The printers of the computer. An interface, so that tests and pictures never touch a real one.</summary>
public interface IPrinters
{
    /// <summary>All printers, the usual one marked. Asking Windows can take seconds: it happens in the background.</summary>
    Task<IReadOnlyList<PrinterInfo>> ListAsync();

    /// <summary>Prints in the background; <paramref name="progress"/> gets the pages handed over. Cancelling abandons the job.</summary>
    Task PrintAsync(IReadOnlyList<PrintPage> pages, PrintJob job, IProgress<int>? progress = null, CancellationToken ct = default);

    /// <summary>The system's dialog with everything the driver offers; null = cancelled. On the UI thread.</summary>
    PrintJob? MoreSettings(PrintJob job, int pageCount);
}

/// <summary>Page ranges as people type them: "1-3, 5, 8-".</summary>
public static class PageRanges
{
    /// <returns>Zero-based pages in the order typed, each once; null when the text cannot be understood or names no page there is.</returns>
    public static IReadOnlyList<int>? Parse(string text, int pageCount)
    {
        var pages = new List<int>();
        var seen = new HashSet<int>();
        foreach (var part in text.Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var dash = part.AsSpan().IndexOfAny('-', '–', '—');
            int from = 1, to = pageCount;
            string a = dash < 0 ? part : part[..dash].Trim(), b = dash < 0 ? part : part[(dash + 1)..].Trim();
            if (a.Length + b.Length == 0 || a.Length > 0 && !Number(a, out from) || b.Length > 0 && !Number(b, out to)) return null;
            if (from <= to)
                for (var i = from; i <= Math.Min(to, pageCount); i++) Take(i);
            else
                for (var i = Math.Min(from, pageCount); i >= to; i--) Take(i);
        }
        return pages.Count == 0 ? null : pages;

        void Take(int number)
        {
            if (seen.Add(number)) pages.Add(number - 1);
        }

        static bool Number(string s, out int n) => int.TryParse(s, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out n) && n > 0;
    }

    /// <summary>"1-3, 5".</summary>
    public static string Show(IReadOnlyList<int> pages)
    {
        var parts = new List<string>();
        for (var i = 0; i < pages.Count;)
        {
            var end = i;
            while (end + 1 < pages.Count && pages[end + 1] == pages[end] + 1) end++;
            parts.Add(end == i ? $"{pages[i] + 1}" : $"{pages[i] + 1}-{pages[end] + 1}");
            i = end + 1;
        }
        return string.Join(", ", parts);
    }
}
