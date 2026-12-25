namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>Distances from the paper's edges in points.</summary>
public readonly record struct PageMargins(double Left, double Top, double Right, double Bottom);

/// <summary>Something the user may not have meant, said in a sentence, with one button that puts it right.</summary>
public sealed record PrintNote(string Title, string? Detail, string? Button, Action? Fix)
{
    /// <summary>A mere remark, nothing is wrong.</summary>
    public bool Quiet { get; init; }
}

/// <summary>One choice of a <see cref="ChoiceRow"/>. <paramref name="Detail"/> stands quietly beside or below the name.</summary>
public sealed record PrintChoice(object Value, string Name, string? Detail = null);

/// <summary>A control of the panel as data: what it shows is asked for whenever something changed.</summary>
public abstract record PrintRow(string Key)
{
    /// <summary>Not shown while this says no.</summary>
    public Func<bool>? Shown { get; init; }

    /// <summary>Shares a line with the control before it.</summary>
    public bool Beside { get; init; }
}

/// <summary>A field that opens a list.</summary>
public sealed record ChoiceRow(string Key, string Label, Func<IReadOnlyList<PrintChoice>> Choices, Func<object?> Value, Action<object> Set) : PrintRow(Key)
{
    /// <summary>What the field shows when none of the choices fits.</summary>
    public Func<string?>? Other { get; init; }
}

/// <summary>Two or three choices side by side.</summary>
public sealed record SegmentsRow(string Key, string Label, IReadOnlyList<string> Names, Func<int> Selected, Action<int> Set) : PrintRow(Key);

/// <summary>Small drawings with a name below: the size of the print. One of them may be a number.</summary>
public sealed record TilesRow(string Key, string Label, IReadOnlyList<PrintTile> Tiles, Func<int> Selected, Action<int> Set) : PrintRow(Key);

/// <param name="Art">"width", "page", "full", "own"; for presentations "slide", "handout", "notes", "outline".</param>
public sealed record PrintTile(string Art, string Name, string? Tip = null);

public sealed record CheckRow(string Key, string Label, Func<bool> On, Action<bool> Set) : PrintRow(Key);

/// <summary>A line of text, taken while it is typed.</summary>
/// <param name="Hint">Stands in the empty field.</param>
/// <param name="Set">Says no to what it cannot understand: the field shows it, nothing else changes.</param>
public sealed record TextRow(string Key, string Label, string Hint, Func<string> Value, Func<string, bool> Set) : PrintRow(Key);

/// <summary>A number with a unit behind it.</summary>
public sealed record NumberRow(string Key, string Label, string Unit, int Min, int Max, int Step, Func<int> Value, Action<int> Set) : PrintRow(Key);

/// <summary>
/// What the print panel shows and changes: pages, a sentence about them, remarks, controls. A sheet and a Word document each have one.
/// Lives on the UI thread; pages are laid out in the background and appear with <see cref="Changed"/>.
/// </summary>
public abstract class PrintModel : IDisposable
{
    protected PrintModel(PrintLabels labels) => Labels = labels;

    public PrintLabels Labels { get; }

    /// <summary>Pages, sentence, remarks or settings are different now.</summary>
    public event Action? Changed;

    protected void RaiseChanged() => Changed?.Invoke();

    /// <summary>The pages with the settings as they are, before a page range is applied; the last ones while new ones are laid out.</summary>
    public IReadOnlyList<PrintPage> Pages { get; protected set; } = [];

    /// <summary>New pages are being laid out.</summary>
    public bool IsWorking { get; protected set; }

    /// <summary>"A1:H48, 3 pages, A4 portrait".</summary>
    public abstract string Summary { get; }

    public virtual IReadOnlyList<PrintNote> Notes => [];

    /// <summary>The controls above those of the printer; the same list all the time.</summary>
    public abstract IReadOnlyList<PrintRow> Rows { get; }

    /// <summary>Controls below the printer and the copies: what only matters on paper.</summary>
    public virtual IReadOnlyList<PrintRow> PrinterRows => [];

    /// <summary>The panel asks for a range of pages. False when the model has a better question (which slides).</summary>
    public virtual bool HasPageRange => true;

    /// <summary>The margins of a page, null = they cannot be changed here.</summary>
    public virtual PageMargins? MarginsOf(int page) => null;

    /// <param name="page">The page the margins were dragged on.</param>
    public virtual void SetMargins(int page, PageMargins margins)
    {
    }

    /// <summary>What the PDF says about itself.</summary>
    public abstract PdfExportOptions Information { get; }

    /// <summary>Printer, copies, page range.</summary>
    public PrintJob Job
    {
        get;
        set
        {
            if (field == value) return;
            field = value;
            RaiseChanged();
        }
    } = new();

    /// <summary>The page the user looks at in the document, shown first.</summary>
    public int StartPage { get; set; }

    /// <summary>The pages that go to the printer or into the PDF: all, or the range asked for.</summary>
    public IReadOnlyList<PrintPage> Chosen => Job.Pages is { } some ? new ChosenPages(Pages, some) : Pages;

    /// <summary>The pages of a PDF, where they differ from those on paper.</summary>
    public virtual IReadOnlyList<PrintPage> PdfPages => Chosen;

    /// <summary>The settings are kept: called when the user prints, saves or leaves.</summary>
    public virtual void Keep()
    {
    }

    public virtual void Dispose()
    {
        GC.SuppressFinalize(this);
    }

    /// <summary>Some pages of a document; links to those left out are dropped.</summary>
    private sealed class ChosenPages(IReadOnlyList<PrintPage> pages, IReadOnlyList<int> chosen) : IReadOnlyList<PrintPage>
    {
        private readonly int[] _chosen = [.. chosen.Where(i => i >= 0 && i < pages.Count)];

        public int Count => _chosen.Length;

        public PrintPage this[int index]
        {
            get
            {
                var page = pages[_chosen[index]];
                return new PrintPage(page.Width, page.Height, page.Draw)
                {
                    Label = page.Label, Bookmarks = page.Bookmarks, FindLinks = () => [.. page.Links.Select(l => l.Url is null ? l with { TargetPage = Array.IndexOf(_chosen, l.TargetPage) } : l).Where(l => l.Url is not null || l.TargetPage >= 0)],
                };
            }
        }

        public IEnumerator<PrintPage> GetEnumerator()
        {
            for (var i = 0; i < Count; i++) yield return this[i];
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
