namespace BetterNotepad.Sheet.Pivots;

/// <summary>The four boxes of the field list.</summary>
public enum PivotAxis : byte { None, Row, Column, Page, Value }

public enum PivotFunction : byte { Sum, Count, Average, Max, Min, Product, CountNumbers, StdDev, StdDevP, Var, VarP }

/// <summary>What a value shows instead of itself.</summary>
public enum PivotShowAs : byte
{
    Normal, PercentOfGrandTotal, PercentOfColumn, PercentOfRow,
    /// <summary>Of the item <see cref="PivotValueField.BaseItem"/> of <see cref="PivotValueField.BaseField"/>.</summary>
    PercentOf,
    PercentOfParentRow, PercentOfParentColumn,
    /// <summary>Of the subtotal of <see cref="PivotValueField.BaseField"/>.</summary>
    PercentOfParent,
    Difference, PercentDifference, RunningTotal, PercentRunningTotal, RankAscending, RankDescending, Index,
}

/// <summary>Which subtotals a field has: the automatic one follows the function of each value; others are rows (columns) of their own.</summary>
[Flags]
public enum PivotSubtotals
{
    None = 0, Automatic = 1, Sum = 2, Count = 4, Average = 8, Max = 16, Min = 32, Product = 64, CountNumbers = 128, StdDev = 256, StdDevP = 512, Var = 1024, VarP = 2048,
}

public enum PivotSortOrder : byte
{
    /// <summary>As the items are listed; new ones come last.</summary>
    Manual,
    Ascending, Descending,
}

public enum PivotForm : byte { Compact, Outline, Tabular }

/// <summary>An item of a field in a pivot table, in the order it is shown. <see cref="Item"/> = its number in <see cref="PivotCache.Items"/>.</summary>
public readonly record struct PivotItem(int Item)
{
    /// <summary>Not checked in the filter list.</summary>
    public bool Hidden { get; init; }
    /// <summary>Its details are folded away.</summary>
    public bool Collapsed { get; init; }
    /// <summary>A name typed over the value.</summary>
    public string? Caption { get; init; }
    /// <summary>Vanished from the source, kept for the lists.</summary>
    public bool Missing { get; init; }
}

/// <summary>One item of one field: together they say where in a report something is. <see cref="Field"/> can be <see cref="PivotTable.Values"/>, then <see cref="Item"/> counts the value fields.</summary>
public readonly record struct PivotCoordinate(int Field, int Item);

/// <summary>What a pivot table does with one field of its cache.</summary>
public sealed record PivotField : SheetItem
{
    /// <summary>A name typed over the one of the source.</summary>
    public string? Caption { get; init; }
    /// <summary><see cref="PivotAxis.None"/> also for a field that only stands among the values.</summary>
    public PivotAxis Axis { get; init; }
    /// <summary>In the order shown. Empty for a field that was never placed.</summary>
    public Seq<PivotItem> Items { get; init; }
    public PivotSortOrder Sort { get; init; }
    /// <summary>Sorted by this value field instead of the names; -1 = by the names.</summary>
    public int SortValue { get; init; } = -1;
    /// <summary>Which column (for a row field) the values to sort by are taken from; empty = the grand total.</summary>
    public Seq<PivotCoordinate> SortAt { get; init; }
    public PivotSubtotals Subtotals { get; init; } = PivotSubtotals.Automatic;
    public string? SubtotalCaption { get; init; }
    /// <summary>Shares its column with the fields further in (only together with <see cref="Outline"/>).</summary>
    public bool Compact { get; init; } = true;
    /// <summary>Its items stand in a row of their own, above their details.</summary>
    public bool Outline { get; init; } = true;
    /// <summary>With <see cref="Outline"/>: the subtotal stands beside the item, not below the group.</summary>
    public bool SubtotalOnTop { get; init; } = true;
    public bool BlankLine { get; init; }
    public bool PageBreak { get; init; }
    public bool RepeatLabels { get; init; }
    /// <summary>Items without data are shown too.</summary>
    public bool ShowEmptyItems { get; init; }
    /// <summary>With some items hidden: new ones of the next refresh are shown.</summary>
    public bool ShowNewItems { get; init; }
    /// <summary>A page filter may choose several items; which ones is said by <see cref="PivotItem.Hidden"/>.</summary>
    public bool SeveralPageItems { get; init; }
    /// <summary>The arrow with the filter list is shown.</summary>
    public bool ShowButton { get; init; } = true;
    /// <summary>For the labels of the field when they are numbers or dates that are not grouped.</summary>
    public string? NumberFormat { get; init; }
    internal int? FormatId { get; init; }

    public PivotForm Form => !Outline ? PivotForm.Tabular : Compact ? PivotForm.Compact : PivotForm.Outline;

    internal int IndexOf(int item) => Items.IndexOf(i => i.Item == item);
    internal bool HasHidden => Items.IndexOf(i => i.Hidden) >= 0;
}

/// <summary>A field above the table. <see cref="Item"/> = the one chosen (a number of the cache), -1 = all, or several (<see cref="PivotField.SeveralPageItems"/>).</summary>
public readonly record struct PivotPageField(int Field, int Item = -1);

/// <summary>A field among the values; the same source column can be there several times.</summary>
public sealed record PivotValueField(int Field, string Name) : SheetItem
{
    public PivotFunction Function { get; init; }
    public PivotShowAs ShowAs { get; init; }
    public int BaseField { get; init; } = -1;
    /// <summary>A number of the cache, or <see cref="Previous"/> / <see cref="Next"/>.</summary>
    public int BaseItem { get; init; } = -1;
    public string? NumberFormat { get; init; }
    /// <summary>The number of the format in the file; it counts only while it stands for <see cref="NumberFormat"/>.</summary>
    internal int? FormatId { get; init; }

    public const int Previous = 1048828, Next = 1048829;
}

/// <summary>Filters besides the check marks; the names are those of the file format.</summary>
public enum PivotFilterKind : byte
{
    CaptionEqual, CaptionNotEqual, CaptionBeginsWith, CaptionNotBeginsWith, CaptionEndsWith, CaptionNotEndsWith, CaptionContains, CaptionNotContains,
    CaptionGreaterThan, CaptionGreaterThanOrEqual, CaptionLessThan, CaptionLessThanOrEqual, CaptionBetween, CaptionNotBetween,
    ValueEqual, ValueNotEqual, ValueGreaterThan, ValueGreaterThanOrEqual, ValueLessThan, ValueLessThanOrEqual, ValueBetween, ValueNotBetween,
    /// <summary>The first / last n items, the items making n percent of the sum, the items making the sum n.</summary>
    Count, Percent, Sum,
    DateEqual, DateNotEqual, DateOlderThan, DateOlderThanOrEqual, DateNewerThan, DateNewerThanOrEqual, DateBetween, DateNotBetween,
    Tomorrow, Today, Yesterday, NextWeek, ThisWeek, LastWeek, NextMonth, ThisMonth, LastMonth, NextQuarter, ThisQuarter, LastQuarter, NextYear, ThisYear, LastYear, YearToDate,
    Q1, Q2, Q3, Q4, M1, M2, M3, M4, M5, M6, M7, M8, M9, M10, M11, M12,
}

/// <summary>
/// A label, value, top or date filter of a row or column field. Texts and numbers to compare with are in <see cref="Value1"/> and
/// <see cref="Value2"/> as texts in the file's form (numbers with a point, dates as day numbers); texts may hold * and ?.
/// </summary>
public sealed record PivotFilter(int Field, PivotFilterKind Kind) : SheetItem
{
    public string Value1 { get; init; } = "";
    public string? Value2 { get; init; }
    /// <summary>For value and top filters: which value field (its place).</summary>
    public int ValueField { get; init; } = -1;
    /// <summary>Top filters: the smallest instead of the greatest.</summary>
    public bool Bottom { get; init; }
    /// <summary>Made by the timeline of this name.</summary>
    internal string? Timeline { get; init; }

    public bool IsLabel => Kind <= PivotFilterKind.CaptionNotBetween;
    public bool IsValue => Kind is >= PivotFilterKind.ValueEqual and <= PivotFilterKind.Sum;
    public bool IsTop => Kind is PivotFilterKind.Count or PivotFilterKind.Percent or PivotFilterKind.Sum;
    public bool IsDate => Kind >= PivotFilterKind.DateEqual;
}

/// <summary>Everything a pivot table has besides its fields; the names in the options dialog of Excel are given where they differ.</summary>
public sealed record PivotOptions
{
    /// <summary>Totals of the rows: a column at the right end.</summary>
    public bool RowGrandTotals { get; init; } = true;
    /// <summary>Totals of the columns: a row at the bottom.</summary>
    public bool ColumnGrandTotals { get; init; } = true;
    public string? GrandTotalCaption { get; init; }
    /// <summary>Shown over the rows / columns in the compact form instead of "Row Labels" / "Column Labels".</summary>
    public string? RowCaption { get; init; }
    public string? ColumnCaption { get; init; }
    /// <summary>The name of the values as a field ("Values").</summary>
    public string? ValuesCaption { get; init; }
    /// <summary>What empty cells show; null = nothing, and with <see cref="ShowEmptyText"/> off a 0.</summary>
    public string? EmptyText { get; init; }
    public bool ShowEmptyText { get; init; } = true;
    public string? ErrorText { get; init; }
    public bool ShowErrorText { get; init; }
    /// <summary>Characters labels stand further in for each level of the compact form.</summary>
    public int Indent { get; init; } = 1;
    /// <summary>"Merge and center cells with labels".</summary>
    public bool MergeLabels { get; init; }
    /// <summary>Page fields next to each other first, then down.</summary>
    public bool PageOverThenDown { get; init; }
    /// <summary>Page fields per column (row); 0 = all in one.</summary>
    public int PageWrap { get; init; }
    /// <summary>"Autofit column widths on update".</summary>
    public bool FitColumns { get; init; } = true;
    /// <summary>"Preserve cell formatting on update".</summary>
    public bool KeepFormats { get; init; } = true;
    /// <summary>Several filters on one field at the same time.</summary>
    public bool SeveralFilters { get; init; }
    /// <summary>The + and - buttons.</summary>
    public bool ShowButtons { get; init; } = true;
    /// <summary>Field captions and filter arrows.</summary>
    public bool ShowHeaders { get; init; } = true;
    /// <summary>The old form where fields are dragged on the sheet.</summary>
    public bool ClassicForm { get; init; }
    /// <summary>The row with "Values" over several value fields in the outline and tabular form.</summary>
    public bool ShowValuesRow { get; init; }
    public bool ShowEmptyRows { get; init; }
    public bool ShowEmptyColumns { get; init; }
    public bool SortByCustomLists { get; init; } = true;
    /// <summary>The field list is sorted by name instead of the order of the source.</summary>
    public bool SortFieldList { get; init; }
    /// <summary>A double click on a value shows its details.</summary>
    public bool AllowDetails { get; init; } = true;
    public bool PrintButtons { get; init; }
    public bool RepeatLabelsOnPages { get; init; } = true;
    public bool PrintTitles { get; init; }
    public string? AltTitle { get; init; }
    public string? AltText { get; init; }
}

/// <summary>An item of a field for a filter list, in the order shown. <see cref="Item"/> is the number to give back.</summary>
public readonly record struct PivotItemInfo(int Item, string Text, bool Shown, bool Expanded, bool Missing);

/// <summary>The style of a pivot table and which parts of it count.</summary>
public sealed record PivotStyle(string? Name)
{
    public bool RowHeaders { get; init; } = true;
    public bool ColumnHeaders { get; init; } = true;
    public bool RowStripes { get; init; }
    public bool ColumnStripes { get; init; }
}

/// <summary>
/// A pivot table: which fields stand where and how. Immutable. The methods that change something give a changed copy; nothing happens
/// on the sheet until it is given to <see cref="WorkbookEditor.SetPivot"/> — so a dialog can collect several changes into one step
/// ("defer layout update"). <see cref="Key"/> stays the same through all changes.
/// </summary>
public sealed partial record PivotTable(string Name) : SheetItem
{
    /// <summary>Stands for the values in <see cref="RowFields"/> and <see cref="ColumnFields"/> when there are several.</summary>
    public const int Values = -2;

    /// <summary>Tells the pivot tables of an open workbook apart; not in the file.</summary>
    public required int Key { get; init; }
    public required PivotCache Cache { get; init; }
    /// <summary>One for each field of the cache, in its order.</summary>
    public Seq<PivotField> Fields { get; init; }
    public Seq<int> RowFields { get; init; }
    public Seq<int> ColumnFields { get; init; }
    public Seq<PivotPageField> PageFields { get; init; }
    public Seq<PivotValueField> ValueFields { get; init; }
    public Seq<PivotFilter> Filters { get; init; }
    public PivotOptions Options { get; init; } = new();
    /// <summary>The form chosen last for the whole report: that of the values as a field, and of fields placed from now on.</summary>
    public PivotForm Form { get; init; }
    /// <summary>The marks of the file behind <see cref="Form"/>: for new fields, and for the values as a field. A report made by a program may say "compact" without them.</summary>
    internal bool OutlineNew { get; init; } = true;
    internal bool OutlineValues { get; init; } = true;
    internal bool CompactValues { get; init; } = true;
    /// <summary>Formats, conditional formats and chart formats that belong to parts of the report.</summary>
    internal Seq<PivotMark> Marks { get; init; }
    public PivotStyle Style { get; init; } = new("PivotStyleLight16");

    /// <summary>The name shown for a field: its own one, else that of the source.</summary>
    public string NameOf(int field) => field == Values ? Options.ValuesCaption ?? Cache.Words.Values : Fields[field].Caption ?? Cache.Fields[field].Name;

    /// <summary>Fields that are not on an axis but filtered by a slicer keep their list of items.</summary>
    internal bool KeepsItems(int field) => Sliced.IndexOf(f => f == field) >= 0;
    internal Seq<int> Sliced { get; init; }

    /// <summary>The boxes of the field list a field stands in (a value field can also stand on an axis).</summary>
    public PivotAxis AxisOf(int field) => field == Values ? RowFields.IndexOf(f => f == Values) >= 0 ? PivotAxis.Row : ColumnFields.IndexOf(f => f == Values) >= 0 ? PivotAxis.Column : PivotAxis.None : Fields[field].Axis;

    public bool IsValue(int field) => ValueFields.IndexOf(v => v.Field == field) >= 0;

    /// <summary>Something of the field is filtered away: the button gets a funnel.</summary>
    public bool IsFiltered(int field) => field != Values && (Fields[field].HasHidden || Filters.IndexOf(f => f.Field == field) >= 0 || PageFields.IndexOf(p => p.Field == field && p.Item >= 0) >= 0);

    /// <summary>What an item shows: its own name, else the value as text.</summary>
    public string ItemText(int field, int item)
    {
        if (field == Values) return ValueFields[item].Name;
        var f = Fields[field];
        if (f.IndexOf(item) is >= 0 and var i && f.Items[i].Caption is { } own) return own;
        return Cache.Items(field) is var all && (uint)item < (uint)all.Count ? PivotTexts.Of(all[item], Cache.Region, f.NumberFormat ?? Cache.Fields[field].NumberFormat) : "";
    }

    /// <summary>The items of a field for a filter list; also for a field that is not placed yet.</summary>
    public IReadOnlyList<PivotItemInfo> ItemsOf(int field)
    {
        var chosen = PageFields.IndexOf(p => p.Field == field) is >= 0 and var at ? PageFields[at].Item : -1;
        return [.. ((IEnumerable<PivotItem>)PivotItems.Refreshed(this, field)).Select(i => new PivotItemInfo(i.Item, ItemText(field, i.Item), !i.Hidden && (chosen < 0 || chosen == i.Item), !i.Collapsed, i.Missing))];
    }
}
