namespace BetterNotepad.Sheet.Pivots;

public enum SlicerCrossFilter : byte { ShowItemsWithDataAtTop, ShowItemsWithNoData, None }

/// <summary>
/// What a slicer filters: one field of a cache in one or several pivot tables (all with the same data). The chosen items are the visible
/// items of that field in the tables, so check marks in a filter list and buttons of a slicer always agree.
/// </summary>
public sealed record SlicerFilter(string Name, string FieldName) : SheetItem
{
    /// <summary><see cref="PivotCache.Id"/>.</summary>
    public int Cache { get; init; }
    /// <summary><see cref="PivotTable.Key"/> of the connected tables.</summary>
    public Seq<int> Tables { get; init; }
    public bool Descending { get; init; }
    public bool SortByCustomLists { get; init; } = true;
    public SlicerCrossFilter CrossFilter { get; init; }
    /// <summary>Items that vanished from the source are shown.</summary>
    public bool ShowMissing { get; init; } = true;
    internal string? Part { get; init; }
}

/// <summary>A slicer on a sheet: the look of a <see cref="SlicerFilter"/>. Its place is the drawing of the same name (<see cref="DrawingKind.Slicer"/>).</summary>
public sealed record SheetSlicer(string Name, string Filter) : SheetItem
{
    public string? Caption { get; init; }
    public bool ShowCaption { get; init; } = true;
    public int Columns { get; init; } = 1;
    /// <summary>Of a button, in EMU.</summary>
    public long RowHeight { get; init; } = 241300;
    public string? StyleName { get; init; }
    public int FirstItem { get; init; }
    public bool Locked { get; init; }
}

/// <summary>A button of a slicer.</summary>
public readonly record struct SlicerButton(int Item, string Text, bool Selected, bool HasData);

public enum TimelineLevel : byte { Years, Quarters, Months, Days }

/// <summary>What a timeline filters: a stretch of dates of one field in one or several pivot tables; without <see cref="From"/> nothing is filtered.</summary>
public sealed record TimelineFilter(string Name, string FieldName) : SheetItem
{
    public int Cache { get; init; }
    public Seq<int> Tables { get; init; }
    /// <summary>First and last day chosen.</summary>
    public DateTime? From { get; init; }
    public DateTime? To { get; init; }
    /// <summary>The first and last day of the bar (whole years around the data).</summary>
    public DateTime First { get; init; }
    public DateTime Last { get; init; }
    internal string? Part { get; init; }
}

/// <summary>A timeline on a sheet; its place is the drawing of the same name (<see cref="DrawingKind.Timeline"/>).</summary>
public sealed record SheetTimeline(string Name, string Filter) : SheetItem
{
    public string? Caption { get; init; }
    public TimelineLevel Level { get; init; } = TimelineLevel.Months;
    public bool ShowCaption { get; init; } = true;
    public bool ShowSelection { get; init; } = true;
    public bool ShowLevel { get; init; } = true;
    public bool ShowScrollBar { get; init; } = true;
    public string? StyleName { get; init; }
    /// <summary>The left edge of what is scrolled into view.</summary>
    public DateTime? ScrolledTo { get; init; }
}
