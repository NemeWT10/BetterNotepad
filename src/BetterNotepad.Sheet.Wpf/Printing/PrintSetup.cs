namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>Rows or columns next to each other, both ends included.</summary>
public readonly record struct Band(int First, int Last)
{
    public int Count => Last - First + 1;

    public bool Contains(int index) => index >= First && index <= Last;
}

/// <summary>
/// How a sheet is to be printed: everything the print view can change. Immutable: a change makes a new one, and nothing reaches the
/// workbook before <see cref="Save"/>. What is left out on paper only (<see cref="SkippedRows"/>, <see cref="SkippedColumns"/>,
/// <see cref="ShowsHidden"/>) is never saved; the rest becomes Excel's ordinary print settings.
/// </summary>
public sealed record PrintSetup
{
    public PageSetup Page { get; init; } = new();

    /// <summary>The print areas; empty = everything on the sheet.</summary>
    public Seq<CellRange> Areas { get; init; }

    public Band? TitleRows { get; init; }
    public Band? TitleColumns { get; init; }

    public Seq<Band> SkippedRows { get; init; }
    public Seq<Band> SkippedColumns { get; init; }

    /// <summary>Rows and columns hidden on the sheet are printed all the same.</summary>
    public bool ShowsHidden { get; init; }

    public static PrintSetup Of(Worksheet sheet)
    {
        var (rows, columns) = PrintedRange.Titles(sheet);
        return new PrintSetup { Page = sheet.Page, Areas = Seq<CellRange>.Of(PrintedRange.Named(sheet, DefinedName.PrintArea)), TitleRows = rows, TitleColumns = columns };
    }

    /// <summary>Whether both leave the same settings in the file.</summary>
    public bool SavesLike(PrintSetup other) => this with { SkippedRows = default, SkippedColumns = default, ShowsHidden = false } == other with { SkippedRows = default, SkippedColumns = default, ShowsHidden = false };

    /// <summary>Writes the settings into the workbook as one step that can be undone; false when nothing is different.</summary>
    public bool Save(Worksheet sheet)
    {
        var now = Of(sheet);
        var page = Page.Settled(sheet.Workbook.UsualPaper);
        if ((this with { Page = page }).SavesLike(now)) return false;
        var editor = sheet.Workbook.Editor;
        using (editor.Group("Edit.PageSetup"))
        {
            if (page != now.Page) editor.SetPageSetup(sheet, page);
            if (Areas != now.Areas) editor.SetPrintArea(sheet, Areas);
            if (TitleRows != now.TitleRows || TitleColumns != now.TitleColumns) editor.SetPrintTitles(sheet, TitleRows is { } r ? (r.First, r.Last) : null, TitleColumns is { } c ? (c.First, c.Last) : null);
        }
        return true;
    }

    // ───────────── changes in plain words ─────────────

    /// <summary>All columns on one page across, as many pages down as needed.</summary>
    public PrintSetup FitWidth() => this with { Page = Page with { FitToPage = true, FitWidth = 1, FitHeight = 0 } };

    public PrintSetup OnOnePage() => this with { Page = Page with { FitToPage = true, FitWidth = 1, FitHeight = 1 } };

    public PrintSetup Scaled(int percent) => this with { Page = Page with { FitToPage = false, Scale = Math.Clamp(percent, 10, 400) } };

    /// <summary>Leaves a row or column out on paper, or takes it back.</summary>
    public PrintSetup Toggle(bool column, int index)
    {
        var list = column ? SkippedColumns : SkippedRows;
        var without = Contains(list, index);
        list = without ? Remove(list, new Band(index, index)) : Add(list, new Band(index, index));
        return column ? this with { SkippedColumns = list } : this with { SkippedRows = list };
    }

    public PrintSetup Skip(bool column, Band items, bool skip)
    {
        var list = column ? SkippedColumns : SkippedRows;
        list = skip ? Add(list, items) : Remove(list, items);
        return column ? this with { SkippedColumns = list } : this with { SkippedRows = list };
    }

    public static bool Contains(Seq<Band> list, int index) => list.IndexOf(b => b.Contains(index)) >= 0;

    private static Seq<Band> Add(Seq<Band> list, Band b)
    {
        var all = new List<Band>();
        foreach (var o in ((IEnumerable<Band>)list).Append(b).OrderBy(x => x.First))
            if (all.Count > 0 && o.First <= all[^1].Last + 1) all[^1] = new Band(all[^1].First, Math.Max(all[^1].Last, o.Last));
            else all.Add(o);
        return Seq<Band>.Of(all);
    }

    private static Seq<Band> Remove(Seq<Band> list, Band b)
    {
        var all = new List<Band>();
        foreach (var o in list)
        {
            if (o.Last < b.First || o.First > b.Last)
            {
                all.Add(o);
                continue;
            }
            if (o.First < b.First) all.Add(new Band(o.First, b.First - 1));
            if (o.Last > b.Last) all.Add(new Band(b.Last + 1, o.Last));
        }
        return Seq<Band>.Of(all);
    }

    /// <summary>Puts a break set by hand in front of a row / column, moves it, or takes it away.</summary>
    /// <param name="from">The break to move; null = a new one.</param>
    /// <param name="to">Its new place; null = away.</param>
    public PrintSetup MoveBreak(bool column, int? from, int? to)
    {
        var breaks = new SortedSet<int>((IEnumerable<int>)(column ? Page.ColumnBreaks : Page.RowBreaks));
        if (from is { } f) breaks.Remove(f);
        if (to is > 0 and var t) breaks.Add(t);
        var list = Seq<int>.Of(breaks);
        // Excel forgets breaks while it fits pages: whoever draws one wants it, at the scale the sheet has now
        return this with { Page = column ? Page with { ColumnBreaks = list } : Page with { RowBreaks = list } };
    }
}
