namespace BetterNotepad.Sheet.Pivots;

/// <summary>Where the data of a pivot table comes from.</summary>
public abstract record PivotSource;

/// <summary>A range of a sheet of this workbook; its first row holds the names of the fields.</summary>
public sealed record PivotRangeSource(string Sheet, CellRange Range) : PivotSource;

/// <summary>A table or a defined name; it is looked up at every refresh, so new rows of a table are found.</summary>
public sealed record PivotNamedSource(string Name) : PivotSource
{
    /// <summary>The sheet a name is only for.</summary>
    public string? Sheet { get; init; }
}

/// <summary>What this program shows and keeps but does not read: <see cref="Refusal"/> says why, <see cref="Text"/> what it is (a file, a connection).</summary>
public sealed record PivotOutsideSource(PivotRefusal Refusal, string Text) : PivotSource;

public enum PivotCacheState : byte
{
    /// <summary>The data is as it was read at the last refresh.</summary>
    Ready,
    /// <summary>The file asks for a refresh when it is opened (<see cref="WorkbookEditor.RefreshLoadedPivots"/>).</summary>
    RefreshOnOpen,
    /// <summary>The file came without the data: everything that needs it refreshes first.</summary>
    NoRecords,
    /// <summary>Cannot be refreshed here (see the source).</summary>
    Outside,
}

/// <summary>The data behind one or several pivot tables, as it was at the last refresh. Immutable: a refresh or a group makes a new one with the same <see cref="Id"/>.</summary>
public sealed partial record PivotCache : SheetItem
{
    public required int Id { get; init; }
    public required PivotSource Source { get; init; }
    /// <summary>The columns of the source, then groups made of them, then calculated fields.</summary>
    public Seq<PivotCacheField> Fields { get; init; }
    public Seq<PivotCalculatedItem> CalculatedItems { get; init; }
    public int RecordCount { get; init; }
    public DateTime? Refreshed { get; init; }
    public bool RefreshOnOpen { get; init; }
    /// <summary>The data is written into the file.</summary>
    public bool SaveRecords { get; init; } = true;
    /// <summary>Items that vanished from the source stay in lists: null = as many as Excel thinks right, 0 = none, 1048576 = all.</summary>
    public int? KeepMissingItems { get; init; }

    public PivotCacheState State => Source is PivotOutsideSource ? PivotCacheState.Outside : !HasRecords ? PivotCacheState.NoRecords : RefreshOnOpen && !WasRefreshed ? PivotCacheState.RefreshOnOpen : PivotCacheState.Ready;

    public int FieldIndex(string name) => Fields.IndexOf(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));

    public bool Equals(PivotCache? other) => ReferenceEquals(this, other);
    public override int GetHashCode() => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(this);
}

/// <summary>A column of the source, a group made of one, or a calculated field.</summary>
public sealed record PivotCacheField(string Name) : SheetItem
{
    /// <summary>A calculated field: its formula without "=", in the file's (English) form.</summary>
    public string? Formula { get; init; }
    /// <summary>How the items of this field are made of the items of <see cref="PivotGrouping.Base"/>.</summary>
    public PivotGrouping? Group { get; init; }
    /// <summary>The format of the column in the source.</summary>
    public string NumberFormat { get; init; } = "General";
    public bool IsCalculated => Formula is not null;
    /// <summary>The number of the column of the source; -1 for a further group and for a calculated field.</summary>
    public int Column { get; init; } = -1;
    /// <summary>The values of the column as the file lists them. Numbers of a column no table has on an axis are not listed there (<see cref="PivotCache.Items"/> does it when asked).</summary>
    internal Seq<PivotValue> Listed { get; init; }
    /// <summary>The items <see cref="Group"/> makes.</summary>
    internal Seq<PivotValue> Groups { get; init; }
    /// <summary>The field that groups this one further, -1 = none.</summary>
    internal int Parent { get; init; } = -1;
    /// <summary>The number of <see cref="NumberFormat"/> in the file, as long as both say the same.</summary>
    internal int FormatId { get; init; }
    /// <summary>Which of the items no record has.</summary>
    internal bool[]? Unused { get; init; }
    /// <summary>What the column holds, null = not known without the records.</summary>
    internal PivotContent? Content { get; init; }
}

/// <summary>Items of a field put together. <see cref="Base"/> is the field whose values are grouped; for a grouping of the field itself it is its own number.</summary>
public abstract record PivotGrouping(int Base);

/// <summary>Numbers from … to in steps ("10-19").</summary>
public sealed record PivotNumberGrouping(int Base, double Start, double End, double Step) : PivotGrouping(Base)
{
    /// <summary>The limit is the smallest / greatest number at each refresh.</summary>
    public bool AutoStart { get; init; } = true;
    public bool AutoEnd { get; init; } = true;
}

[Flags]
public enum PivotDateUnits { None = 0, Seconds = 1, Minutes = 2, Hours = 4, Days = 8, Months = 16, Quarters = 32, Years = 64 }

/// <summary>Dates by one unit; grouping by several units makes a field for each.</summary>
public sealed record PivotDateGrouping(int Base, PivotDateUnits Unit, double Start, double End) : PivotGrouping(Base)
{
    public bool AutoStart { get; init; } = true;
    public bool AutoEnd { get; init; } = true;
    /// <summary>With <see cref="PivotDateUnits.Days"/> alone: how many days one group has.</summary>
    public int Days { get; init; } = 1;
}

/// <summary>Items chosen by hand: <see cref="GroupOf"/> gives for every item of the base field the item of this one.</summary>
public sealed record PivotItemGrouping(int Base, Seq<int> GroupOf) : PivotGrouping(Base);

/// <summary>An item computed from other items of its field ("=North+South").</summary>
public sealed record PivotCalculatedItem(int Field, int Item, string Formula) : SheetItem;
