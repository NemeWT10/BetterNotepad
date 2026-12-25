namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>A stretch of rows or columns on one page. <see cref="ByHand"/>: a break set by the user begins it.</summary>
public readonly record struct PlanPart(int First, int Last, bool ByHand);

/// <summary>A printed range divided into pages: <see cref="Columns"/> side by side, <see cref="Rows"/> below each other.</summary>
public sealed class PlanArea
{
    internal PlanArea(PrintGrid grid, int firstPage, PageSetup page)
    {
        Grid = grid;
        FirstPage = firstPage;
        Columns = Parts(grid.Across, grid.Columns, page.ColumnBreaks);
        Rows = Parts(grid.Down, grid.Rows, page.RowBreaks);

        PlanPart[] Parts(List<Stretch> all, Geometry.AxisMap axis, Seq<int> breaks)
        {
            var hand = page.FitToPage ? [] : ((IEnumerable<int>)breaks).Select(axis.Offset).ToHashSet();
            var parts = new PlanPart[all.Count];
            for (var i = 0; i < parts.Length; i++) parts[i] = new PlanPart(axis.IndexAt(all[i].From), axis.IndexAt(all[i].To - 1), i > 0 && hand.Contains(all[i].From));
            return parts;
        }
    }

    internal PrintGrid Grid { get; }

    public CellRange Range => Grid.Range;

    /// <summary>Its first page among those of the sheet.</summary>
    public int FirstPage { get; }

    public int PageCount => Grid.Count;

    public IReadOnlyList<PlanPart> Columns { get; }
    public IReadOnlyList<PlanPart> Rows { get; }

    /// <summary>The page (of the sheet) where two parts cross, -1 when it is not printed (blank at the end).</summary>
    public int PageAt(int column, int row)
    {
        var page = Grid.Page.OverThenDown ? row * Columns.Count + column : column * Rows.Count + row;
        return page < Grid.Count ? FirstPage + page : -1;
    }

    /// <summary>The part an index lies in, -1 = none.</summary>
    internal static int PartOf(IReadOnlyList<PlanPart> parts, int index)
    {
        int low = 0, high = parts.Count - 1;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (parts[middle].Last < index) low = middle + 1;
            else high = middle;
        }
        return high >= 0 && index >= parts[low].First && index <= parts[low].Last ? low : -1;
    }
}

/// <summary>
/// What printing a sheet with some settings gives: which cells, on how many pages, how large. Cheap enough to be made anew at every
/// change; <see cref="Findings"/> look at the cells and are better asked for in the background.
/// </summary>
public sealed class PrintPlan
{
    private readonly PrintSource _source;
    private readonly Lazy<IReadOnlyList<PrintFinding>> _findings;

    /// <param name="only">Print these ranges instead of the print area or the whole sheet (a selection, a table).</param>
    public PrintPlan(PrintSource source, PrintSetup setup, IReadOnlyList<CellRange>? only = null)
    {
        _source = source;
        Setup = setup;
        Only = only is { Count: > 0 } ? only : null;
        var areas = new List<PlanArea>();
        if (source.Content.IsChart) Add(new CellRange(0, 0, 0, 0), false);
        else if (Only is not null)
            foreach (var r in Only) Add(PrintedRange.Clipped(source, r), false);
        else if (setup.Areas.Count > 0)
            foreach (var r in setup.Areas) Add(PrintedRange.Clipped(source, r), false);
        else if (source.Everything is { } all) Add(all, true);
        Areas = areas;
        PageCount = areas.Sum(a => a.PageCount);
        _findings = new(() => PrintFindings.Of(this, _source));

        void Add(CellRange range, bool everything)
        {
            var grid = new PrintGrid(source, setup, range);
            if (everything) grid.DropBlankEnd();
            if (grid.Count > 0) areas.Add(new PlanArea(grid, areas.Count == 0 ? 0 : areas[^1].FirstPage + areas[^1].PageCount, setup.Page));
        }
    }

    public Worksheet Sheet => _source.Sheet;

    public PrintSetup Setup { get; }

    /// <summary>The ranges asked for instead of the sheet's own, null = none.</summary>
    public IReadOnlyList<CellRange>? Only { get; }

    public IReadOnlyList<PlanArea> Areas { get; }

    /// <summary>0 = nothing to print.</summary>
    public int PageCount { get; }

    /// <summary>The size of the print in percent (the smallest, when several ranges are fitted).</summary>
    public int Percent => Areas.Count == 0 ? 100 : Areas.Min(a => a.Grid.Percent);

    /// <summary>The Windows number of the paper the pages have.</summary>
    public int Paper => Setup.Page.IsDefaultPaper ? Sheet.Workbook.UsualPaper : Setup.Page.Paper;

    public bool Landscape => Setup.Page.Landscape || _source.Content.IsChart && Setup.Page.IsDefaultPaper;

    /// <summary>The cells of a page, without repeated titles.</summary>
    public CellRange CellsOf(int page)
    {
        foreach (var a in Areas)
            if (page < a.FirstPage + a.PageCount) return a.Grid.CellsOf(page - a.FirstPage);
        throw new ArgumentOutOfRangeException(nameof(page));
    }

    /// <summary>What the user may not have meant, each with the settings that put it right. Computed once, when first asked for.</summary>
    public IReadOnlyList<PrintFinding> Findings => _findings.Value;
}
