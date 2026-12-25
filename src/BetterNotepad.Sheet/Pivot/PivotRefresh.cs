namespace BetterNotepad.Sheet.Pivots;

/// <summary>New data for a cache, and what it means for the pivot tables made of it.</summary>
internal sealed class PivotRefresh
{
    public required PivotCache Cache { get; init; }
    /// <summary>For every field of the old cache its number now, -1 = it is gone.</summary>
    public required int[] Fields { get; init; }
    /// <summary>For fields whose items got other numbers: the new one of every old item, -1 = gone.</summary>
    public Dictionary<int, int[]> Items { get; init; } = [];

    /// <summary>Reads a source for the first time.</summary>
    public static PivotCache First(Workbook w, PivotSource source, int id)
    {
        var (sheet, range) = PivotSourceReader.Find(w, source);
        var names = PivotSourceReader.Names(sheet, range);
        if (range.Rows < 2) throw new PivotException(PivotRefusal.SourceEmpty, range);
        var records = PivotSourceReader.Read(sheet, range, _ => default, out var formats);
        return new PivotCache
        {
            Id = id, Region = new PivotCulture(w.Culture, w.Date1904), Source = source, Fields = Seq<PivotCacheField>.Wrap([.. names.Select((n, i) => new PivotCacheField(n) { Column = i, NumberFormat = formats[i].Code, FormatId = formats[i].BuiltIn ?? 0 })]),
            RecordCount = records.Count, Refreshed = DateTime.Now, Rows = Made(records), WasRefreshed = true, SourceAt = w.ChartChanges.Count,
        };
    }

    private static Lazy<PivotRecords?> Made(PivotRecords records)
    {
        var made = new Lazy<PivotRecords?>(records);
        return made;
    }

    /// <summary>Reads the source again. Columns are found by their names; values keep their numbers, so everything chosen for them stays.</summary>
    public static PivotRefresh Again(Workbook w, PivotCache old, PivotSource source)
    {
        var (sheet, range) = PivotSourceReader.Find(w, source);
        var names = PivotSourceReader.Names(sheet, range);
        if (range.Rows < 2) throw new PivotException(PivotRefusal.SourceEmpty, range);
        var was = new int[names.Length];
        for (var i = 0; i < names.Length; i++) was[i] = old.Fields.IndexOf(f => f.Column >= 0 && string.Equals(f.Name, names[i], StringComparison.OrdinalIgnoreCase));
        var known = was.Select(f => f < 0 ? default : Known(old, f)).ToArray();
        var records = PivotSourceReader.Read(sheet, range, c => known[c], out var formats);
        var map = new int[old.Fields.Count];
        Array.Fill(map, -1);
        var fields = new List<PivotCacheField>();
        for (var i = 0; i < names.Length; i++)
        {
            var next = new PivotCacheField(names[i]) { Column = i, NumberFormat = formats[i].Code, FormatId = formats[i].BuiltIn ?? 0 };
            if (was[i] >= 0)
            {
                map[was[i]] = i;
                var field = old.Fields[was[i]];
                next = field with { Column = i, NumberFormat = next.NumberFormat, FormatId = next.FormatId, Listed = default, Content = null, Unused = null };
            }
            fields.Add(next with { Unused = Unused(records.Columns[i], was[i] < 0 ? [] : [.. ((IEnumerable<PivotCalculatedItem>)old.CalculatedItems).Where(x => x.Field == was[i]).Select(x => x.Item)]) });
        }
        var items = new Dictionary<int, int[]>();
        // numbers and dates among which a text or the first blank turned up are no longer in groups, as in Excel
        var mixed = new HashSet<int>();
        for (var i = 0; i < names.Length; i++)
        {
            if (was[i] < 0 || !(old.Fields[was[i]].Group is PivotNumberGrouping || old.Fields.IndexOf(f => f.Group is PivotDateGrouping d && d.Base == was[i]) >= 0)) continue;
            var column = records.Columns[i];
            var unused = fields[i].Unused;
            bool Has(Func<PivotValueKind, bool> kind) => column.Items.Where((v, n) => kind(v.Kind) && !(unused is not null && n < unused.Length && unused[n])).Any();
            var texts = column.Index is not null && Has(k => k is PivotValueKind.Text or PivotValueKind.Bool or PivotValueKind.Error);
            var blanks = column.Index is not null ? Has(k => k == PivotValueKind.Blank) : Array.Exists(column.Numbers!, double.IsNaN);
            if (!texts && !(blanks && old.Records is not null && !PivotGroups.HasBlanks(old, was[i]))) continue;
            mixed.Add(was[i]);
            if (fields[i].Group is not (PivotNumberGrouping or PivotDateGrouping)) continue;
            var gone = new int[old.Fields[was[i]].Groups.Count];
            Array.Fill(gone, -1);
            items[was[i]] = gone;
            fields[i] = fields[i] with { Group = null, Groups = default };
        }
        // groups of columns that are still there, and calculated fields, stay behind the columns
        for (var i = 0; i < old.Fields.Count; i++)
        {
            var f = old.Fields[i];
            if (f.Column >= 0 || (f.Group is { } g && (!Lives(old, map, i) || (g is PivotDateGrouping && mixed.Contains(g.Base)) || (g is PivotItemGrouping && old.Fields[g.Base].Group is PivotDateGrouping && map[g.Base] < 0)))) continue;
            map[i] = fields.Count;
            fields.Add(f);
        }
        for (var i = 0; i < fields.Count; i++)
            if (fields[i] is { Group: { } g } f) fields[i] = f with { Group = g with { Base = Math.Max(0, map[g.Base]) }, Parent = f.Parent < 0 ? -1 : map[f.Parent] };
            else if (fields[i].Parent >= 0) fields[i] = fields[i] with { Parent = map[fields[i].Parent] };
        var cache = old with
        {
            Source = source, Fields = Seq<PivotCacheField>.Of(fields), RecordCount = records.Count, Refreshed = DateTime.Now, Rows = Made(records), WasRefreshed = true, Written = null, SourceAt = w.ChartChanges.Count, Region = new PivotCulture(w.Culture, w.Date1904),
            CalculatedItems = old.CalculatedItems.Map(c => map[c.Field] < 0 ? null : c with { Field = map[c.Field] }),
        };
        cache = PivotGroups.Again(old, cache, map, items);
        return new PivotRefresh { Cache = cache, Fields = map, Items = items };
    }

    /// <summary>The field a group is made of (also through other groups) still has its column.</summary>
    private static bool Lives(PivotCache c, int[] map, int field)
    {
        for (var n = 0; n < c.Fields.Count; n++)
        {
            if (c.Fields[field].Column >= 0) return map[field] >= 0;
            if (c.Fields[field].Group is not { } g || g.Base == field) return false;
            field = g.Base;
        }
        return false;
    }

    /// <summary>Values whose numbers somebody may use: those the file lists and those of fields that were on an axis.</summary>
    private static Seq<PivotValue> Known(PivotCache c, int field)
    {
        var f = c.Fields[field];
        if (f.Listed.Count > 0) return f.Listed;
        return c.Records is { } r && f.Column < r.Columns.Length && r.Columns[f.Column].Index is not null ? Seq<PivotValue>.Of(r.Columns[f.Column].Items) : default;
    }

    private static bool[]? Unused(PivotColumn c, int[] calculated)
    {
        if (c.Index is not { } index) return null;
        var unused = new bool[c.Items.Count];
        Array.Fill(unused, true);
        foreach (var i in index) unused[i] = false;
        foreach (var i in calculated)
            if (i < unused.Length) unused[i] = false;
        return Array.IndexOf(unused, true) >= 0 ? unused : null;
    }

    /// <summary>Other fields over the same records: <paramref name="keep"/> gives for each old field its number now, -1 = it is gone.</summary>
    public static PivotRefresh Fielded(PivotCache old, IReadOnlyList<PivotCacheField> fields, int[] keep, Dictionary<int, int[]>? items = null)
    {
        int Now(int f) => f < 0 ? -1 : keep[f];
        var list = new PivotCacheField[fields.Count];
        for (var i = 0; i < list.Length; i++) list[i] = fields[i];
        var cache = old with { Fields = Seq<PivotCacheField>.Wrap(list), Written = null, CalculatedItems = old.CalculatedItems.Map(c => Now(c.Field) < 0 ? null : Now(c.Field) == c.Field ? c : c with { Field = Now(c.Field) }) };
        return new PivotRefresh { Cache = cache, Fields = keep, Items = items ?? [] };
    }

    // ───────────── the tables ─────────────

    /// <summary>A pivot table with the new data: what stands on vanished columns goes, everything else stays as it is.</summary>
    public PivotTable Follow(PivotTable t)
    {
        int Now(int f) => f < 0 ? f : Fields[f];
        int Item(int field, int item) => field >= 0 && item >= 0 && Items.TryGetValue(field, out var m) ? item < m.Length ? m[item] : -1 : item;
        var fields = new PivotField[Cache.Fields.Count];
        for (var i = 0; i < t.Fields.Count; i++)
        {
            if (Fields[i] < 0) continue;
            var f = t.Fields[i];
            var field = i;
            fields[Fields[i]] = f with
            {
                Items = Items.ContainsKey(i) ? f.Items.Map(x => Item(field, x.Item) is >= 0 and var n ? x with { Item = n } : new PivotItem(-1)).Where(x => x.Item >= 0) : f.Items,
                SortAt = f.SortAt.Map(c => c with { Field = Now(c.Field), Item = Item(c.Field, c.Item) }).Where(c => c is { Field: >= 0, Item: >= 0 }),
            };
        }
        for (var i = 0; i < fields.Length; i++) fields[i] ??= t.NewField(Cache, i);
        var values = new List<PivotValueField>();
        var places = new int[t.ValueFields.Count];
        for (var i = 0; i < places.Length; i++)
        {
            var v = t.ValueFields[i];
            places[i] = Now(v.Field) < 0 ? -1 : values.Count;
            if (places[i] >= 0) values.Add(Now(v.Field) == v.Field && Now(v.BaseField) == v.BaseField && Item(v.BaseField, v.BaseItem) == v.BaseItem ? v : v with { Field = Now(v.Field), BaseField = Now(v.BaseField), BaseItem = v.BaseItem is PivotValueField.Previous or PivotValueField.Next ? v.BaseItem : Item(v.BaseField, v.BaseItem) });
        }
        int Place(int value) => value < 0 || value >= places.Length ? -1 : places[value];
        var next = t with
        {
            Cache = Cache, Fields = Seq<PivotField>.Wrap(fields), RowFields = Axis(t.RowFields), ColumnFields = Axis(t.ColumnFields), ValueFields = Seq<PivotValueField>.Of(values), Sliced = Axis(t.Sliced),
            PageFields = Seq<PivotPageField>.Of(((IEnumerable<PivotPageField>)t.PageFields).Where(p => Now(p.Field) >= 0).Select(p => new PivotPageField(Now(p.Field), Item(p.Field, p.Item)))),
            Marks = t.Marks.Map(m => m.Follow(f => Fields[f], Item)),
            Filters = t.Filters.Map(f => Now(f.Field) < 0 || (f.IsValue && Place(f.ValueField) < 0) ? null : Now(f.Field) == f.Field && Place(f.ValueField) == f.ValueField ? f : f with { Field = Now(f.Field), ValueField = Place(f.ValueField) }),
        };
        next = next with { Fields = next.Fields.Map(f => f.SortValue < 0 || Place(f.SortValue) == f.SortValue ? f : f with { SortValue = Place(f.SortValue), Sort = Place(f.SortValue) < 0 ? PivotSortOrder.Manual : f.Sort }) };
        return next.ValueFields.Count < 2 ? next with { RowFields = next.RowFields.Where(f => f != PivotTable.Values), ColumnFields = next.ColumnFields.Where(f => f != PivotTable.Values) } : next;

        Seq<int> Axis(Seq<int> list) => Seq<int>.Of(((IEnumerable<int>)list).Select(Now).Where(f => f >= 0 || f == PivotTable.Values));
    }
}
