using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>One column of the data: plain numbers (NaN = blank), or places in a list of different values.</summary>
internal sealed class PivotColumn
{
    public double[]? Numbers;
    /// <summary>The numbers are dates.</summary>
    public bool Dates;
    public int[]? Index;
    public IReadOnlyList<PivotValue> Items = [];

    public PivotValue this[int record] => Index is { } x ? (uint)x[record] < (uint)Items.Count ? Items[x[record]] : default : Numbers![record] is var n && double.IsNaN(n) ? default : Dates ? PivotValue.Date(n) : PivotValue.Of(n);

    /// <summary>Lists the different values, for a field that is to stand on an axis.</summary>
    public void Share()
    {
        if (Index is not null) return;
        var places = new Dictionary<double, int>();
        var items = new List<PivotValue>();
        var index = new int[Numbers!.Length];
        var blank = -1;
        for (var i = 0; i < index.Length; i++)
        {
            var n = Numbers[i];
            if (double.IsNaN(n))
            {
                if (blank < 0)
                {
                    blank = items.Count;
                    items.Add(default);
                }
                index[i] = blank;
                continue;
            }
            ref var place = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(places, n, out var known);
            if (!known)
            {
                place = items.Count;
                items.Add(Dates ? PivotValue.Date(n) : PivotValue.Of(n));
            }
            index[i] = place;
        }
        Items = items;
        Index = index;
    }
}

/// <summary>The rows of the source as they were at a refresh, by columns. Shared by all versions of a cache with the same rows.</summary>
internal sealed class PivotRecords(int count, PivotColumn[] columns)
{
    public int Count { get; } = count;
    public PivotColumn[] Columns { get; } = columns;

    /// <summary>For every record the item of a field that is made from another one.</summary>
    private readonly Dictionary<PivotCacheField, int[]> _derived = new(ReferenceEqualityComparer.Instance);

    public int[] Derived(PivotCacheField field, Func<int[]> make) => _derived.TryGetValue(field, out var known) ? known : _derived[field] = make();

    /// <summary>The same rows with one more value in the list of a column (a calculated item, which no row has).</summary>
    public PivotRecords WithItem(int column, PivotValue v)
    {
        Columns[column].Share();
        return With(column, new PivotColumn { Index = Columns[column].Index, Items = [.. Columns[column].Items, v] });
    }

    public PivotRecords WithoutItem(int column, int item)
    {
        Columns[column].Share();
        var index = Columns[column].Index!;
        return With(column, new PivotColumn { Index = Array.ConvertAll(index, i => i > item ? i - 1 : i), Items = [.. Columns[column].Items.Where((_, i) => i != item)] });
    }

    private PivotRecords With(int column, PivotColumn c)
    {
        var columns = (PivotColumn[])Columns.Clone();
        columns[column] = c;
        return new PivotRecords(Count, columns);
    }

    /// <summary>The same rows with the same values.</summary>
    public bool Same(PivotRecords o)
    {
        if (Count != o.Count || Columns.Length != o.Columns.Length) return false;
        for (var c = 0; c < Columns.Length; c++)
        {
            var (a, b) = (Columns[c], o.Columns[c]);
            if (a is { Index: null, Numbers: { } x } && b is { Index: null, Numbers: { } y })
            {
                if (a.Dates != b.Dates || !x.AsSpan().SequenceEqual(y)) return false;
                continue;
            }
            for (var i = 0; i < Count; i++)
                if (a[i] != b[i]) return false;
        }
        return true;
    }

    public long Bytes => Columns.Sum(c => (c.Numbers?.Length ?? 0) * 8L + (c.Index?.Length ?? 0) * 4L + c.Items.Count * 32L);
}

/// <summary>The regional settings a cache was read with: names of months, the order of texts, the words of totals.</summary>
internal sealed record PivotCulture(SheetCulture Culture, bool Date1904)
{
    public PivotWords Words => Culture.PolishTerms ? PivotWords.Polish : PivotWords.English;
}

/// <summary>What a cache knows about the values of its fields.</summary>
public sealed partial record PivotCache
{
    internal PivotCulture Region { get; init; } = new(SheetCulture.English, false);
    /// <summary>Gives the rows; reading them from the file waits until somebody asks. Null = the file has none.</summary>
    internal Lazy<PivotRecords?>? Rows { get; init; }
    internal PivotRecords? Records => Rows?.Value;
    /// <summary>Where this cache stands in the package, and which of its columns are listed there; null = not written yet. Never changes for the same content.</summary>
    internal WrittenPart? Written { get; set; }
    /// <summary>How many changes of places (<see cref="Workbook.ChartChanges"/>) <see cref="Source"/> already knows of.</summary>
    internal int SourceAt { get; init; }

    /// <summary>The number slicers and timelines of the file know this data by; 0 = there are none.</summary>
    internal uint SlicerId { get; init; }

    internal sealed record WrittenPart(string Part, bool[] Listed);

    /// <summary>The columns whose different values are listed: those with texts, and all a table has asked for.</summary>
    internal bool[] ListedFields()
    {
        var listed = new bool[Fields.Count];
        for (var i = 0; i < listed.Length; i++)
            listed[i] = Fields[i].Listed.Count > 0 || (Rows is { IsValueCreated: true, Value: { } r } && Fields[i].Column is >= 0 and var c && c < r.Columns.Length && r.Columns[c].Index is not null);
        return listed;
    }

    /// <summary>Refreshed since the file was opened.</summary>
    internal bool WasRefreshed { get; init; }

    /// <summary>The words this workbook's reports are written with.</summary>
    public PivotWords Words => Region.Words;

    public bool HasRecords => Rows is not null;

    /// <summary>The different values of a field by their numbers (<see cref="PivotItem.Item"/>); of a group its groups, of a calculated field none.</summary>
    public IReadOnlyList<PivotValue> Items(int field)
    {
        var f = Fields[field];
        if (f.IsCalculated) return [];
        if (f.Group is not null) return f.Groups;
        if (f.Column < 0) return [];
        // the list of the file is complete unless it lists nothing, or records say otherwise
        if (f.Listed.Count > 0) return Rows is { IsValueCreated: true, Value: { } own } && f.Column < own.Columns.Length && own.Columns[f.Column] is { Index: not null } c && c.Items.Count > f.Listed.Count ? c.Items : f.Listed;
        if (Records is not { } r || f.Column >= r.Columns.Length) return [];
        r.Columns[f.Column].Share();
        return r.Columns[f.Column].Items;
    }

    /// <summary>For every record the item of a field.</summary>
    internal int[] ItemsOfRecords(int field)
    {
        var f = Fields[field];
        var r = Records!;
        if (f.Group is null)
        {
            r.Columns[f.Column].Share();
            return r.Columns[f.Column].Index!;
        }
        return r.Derived(f, () => PivotGroups.ItemsOfRecords(this, field));
    }

    /// <summary>The groups of numbers and dates have an order of their own.</summary>
    internal bool IsOrdered(int field) => Fields[field].Group is PivotNumberGrouping or PivotDateGrouping;

    internal int Compare(int field, int a, int b)
    {
        if (IsOrdered(field)) return a.CompareTo(b);
        var items = Items(field);
        return PivotOrder.Compare(items[a], items[b], Region.Culture);
    }

    /// <summary>In the list, but no record has it. Groups always stay.</summary>
    internal bool IsUnused(int field, int item) => Fields[field] is { Group: null, Unused: { } u } && item < u.Length && u[item];

    /// <summary>A sum for columns with only numbers and blanks, a count for all others.</summary>
    public PivotFunction UsualFunction(int field) => Fields[field].IsCalculated || HasOnlyNumbers(field) ? PivotFunction.Sum : PivotFunction.Count;

    /// <summary>Only numbers (and blanks): the field goes to the values when it is checked in the field list.</summary>
    public bool HasOnlyNumbers(int field)
    {
        var f = Fields[field];
        if (f.IsCalculated) return true;
        if (f.Group is not null && f.Column < 0 || f.Column < 0) return false;
        if (f.Content is { } c) return (c & PivotContent.Numbers) != 0 && (c & ~(PivotContent.Numbers | PivotContent.Fractions | PivotContent.Blanks)) == 0;
        if (Records is not { } r) return false;
        var column = r.Columns[f.Column];
        return column.Numbers is { } n && column.Index is null ? !column.Dates && Array.Exists(n, x => !double.IsNaN(x)) : column.Items.All(v => v.Kind is PivotValueKind.Number or PivotValueKind.Blank) && column.Items.Any(v => v.Kind == PivotValueKind.Number);
    }

    /// <summary>Only dates (and blanks): it can have a timeline and date filters.</summary>
    public bool HasOnlyDates(int field)
    {
        var f = Fields[field];
        if (f.IsCalculated || f.Column < 0) return false;
        if (f.Content is { } c) return (c & PivotContent.Dates) != 0 && (c & ~(PivotContent.Dates | PivotContent.Blanks)) == 0;
        return Records is { } r && (r.Columns[f.Column] is { Numbers: not null, Dates: true } || (r.Columns[f.Column].Index is not null && r.Columns[f.Column].Items is var items && items.Any(v => v.Kind == PivotValueKind.Date) && items.All(v => v.Kind is PivotValueKind.Date or PivotValueKind.Blank)));
    }
}

/// <summary>Which kinds of values a column holds.</summary>
[Flags]
internal enum PivotContent : byte { None = 0, Numbers = 1, Dates = 2, Texts = 4, Blanks = 8, Bools = 16, Errors = 32, Fractions = 64, LongTexts = 128 }

/// <summary>The order of items: numbers and dates, texts (names of months and days as in the calendar), false, true, errors, blanks.</summary>
internal static class PivotOrder
{
    public static int Compare(in PivotValue a, in PivotValue b, SheetCulture culture, bool lists = true)
    {
        int x = Rank(a.Kind), y = Rank(b.Kind);
        if (x != y) return x.CompareTo(y);
        if (a.Kind != PivotValueKind.Text) return a.Number.CompareTo(b.Number);
        if (lists && InLists(a.Text, b.Text, culture) is { } order) return order;
        return Values.CompareText(a.Text, b.Text);
    }

    /// <summary>Texts stand between numbers and dates, as strange as it looks: that is how Excel sorts a column with all of them.</summary>
    private static int Rank(PivotValueKind k) => k switch { PivotValueKind.Number => 0, PivotValueKind.Text => 1, PivotValueKind.Date => 2, PivotValueKind.Bool => 3, PivotValueKind.Error => 4, _ => 5 };

    /// <summary>By one of the lists every Excel sorts by (days from Monday on, months); a text of a list comes before all others. Null when both are in none.</summary>
    private static int? InLists(string a, string b, SheetCulture c)
    {
        bool first = false, second = false;
        foreach (var list in c.Names.SortLists)
        {
            int x = Array.FindIndex(list, s => s.Equals(a, StringComparison.CurrentCultureIgnoreCase)), y = Array.FindIndex(list, s => s.Equals(b, StringComparison.CurrentCultureIgnoreCase));
            if (x >= 0 && y >= 0) return x.CompareTo(y);
            first |= x >= 0;
            second |= y >= 0;
        }
        return first && !second ? -1 : second && !first ? 1 : null;
    }
}
