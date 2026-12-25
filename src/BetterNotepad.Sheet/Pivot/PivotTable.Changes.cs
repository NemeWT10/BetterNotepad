namespace BetterNotepad.Sheet.Pivots;

/// <summary>Changed copies of a pivot table: what the field list, the menus and the dialogs do.</summary>
public sealed partial record PivotTable
{
    /// <summary>A pivot table with nothing in its boxes yet.</summary>
    internal static PivotTable Empty(string name, PivotCache cache, int key)
    {
        var t = new PivotTable(name) { Key = key, Cache = cache };
        return t with { Fields = Seq<PivotField>.Wrap([.. Enumerable.Range(0, cache.Fields.Count).Select(i => t.NewField(cache, i))]) };
    }

    /// <summary>As a program makes one: compact, but with the values as a field in the tabular form.</summary>
    internal PivotTable SetNoFormChosen() => this with { OutlineNew = false, OutlineValues = false };

    /// <summary>A field nobody placed yet, in the form of the report and with the format of its column.</summary>
    internal PivotField NewField(PivotCache cache, int field) => new()
    {
        Subtotals = cache.Fields[field].IsCalculated ? PivotSubtotals.None : PivotSubtotals.Automatic,
        Compact = Form == PivotForm.Compact, Outline = Form != PivotForm.Tabular || OutlineNew, NumberFormat = cache.Fields[field] is { NumberFormat: var f and not "General", Group: null } ? f : null, FormatId = cache.Fields[field] is { NumberFormat: not "General", Group: null } c ? c.FormatId : null,
    };

    // ───────────── fields and their places ─────────────

    /// <summary>
    /// Puts a field into a box at a place (-1 = at the end); it leaves the row, column or filter box it was in. For
    /// <see cref="PivotAxis.Value"/> it is added as another value field, whatever else it does. <paramref name="field"/> can be
    /// <see cref="Values"/>. <see cref="PivotAxis.None"/> takes it off the axis.
    /// </summary>
    public PivotTable Place(int field, PivotAxis area, int position = -1)
    {
        if (area == PivotAxis.Value) return field == Values ? this : AddValue(field, position);
        if (field == Values) return ValueFields.Count < 2 || area is PivotAxis.None or PivotAxis.Page ? this : Lift(Values).Put(Values, area, position);
        if (area != PivotAxis.None && Cache.Fields[field].IsCalculated) throw new PivotException(PivotRefusal.CalculatedFieldOnlyValue, name: NameOf(field));
        if (area == PivotAxis.Page && Cache.CalculatedItems.IndexOf(i => i.Field == field) >= 0) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: NameOf(field));
        var old = Fields[field];
        // the same box: the place counts without the field itself
        var next = Lift(field);
        // a filter by names or values lives with the place of its field, that of a timeline does not
        if (area == PivotAxis.None) return next with { Filters = next.Filters.Where(x => x.Field != field || x.Timeline is not null) };
        var f = next.Fields[field] with { Axis = area };
        if (f.Items.Count == 0) f = f with { Items = FirstItems(field) };
        var chosen = PageFields.IndexOf(p => p.Field == field) is >= 0 and var at ? PageFields[at].Item : -1;
        if (area == PivotAxis.Page) f = f with { SeveralPageItems = f.SeveralPageItems || f.HasHidden };
        else
        {
            if (chosen >= 0) f = f with { Items = f.Items.Map(i => i with { Hidden = i.Item != chosen }) };
            f = f with { SeveralPageItems = false };
        }
        next = next with { Fields = next.Fields.SetAt(field, f) };
        // label, value and date filters only work on rows and columns
        if (area == PivotAxis.Page && old.Axis != PivotAxis.Page) next = next with { Filters = next.Filters.Where(x => x.Field != field || x.Timeline is not null) };
        return next.Put(field, area, position, chosen);
    }

    private PivotTable Lift(int field)
    {
        var next = this with { RowFields = RowFields.Where(f => f != field), ColumnFields = ColumnFields.Where(f => f != field), PageFields = PageFields.Where(p => p.Field != field) };
        return field == Values || Fields[field].Axis == PivotAxis.None ? next : next with { Fields = Fields.SetAt(field, Fields[field] with { Axis = PivotAxis.None }) };
    }

    private PivotTable Put(int field, PivotAxis area, int position, int chosen = -1) => area switch
    {
        PivotAxis.Row => this with { RowFields = At(RowFields, position, field) },
        PivotAxis.Column => this with { ColumnFields = At(ColumnFields, position, field) },
        _ => this with { PageFields = At(PageFields, position, new PivotPageField(field, chosen)) },
    };

    private static Seq<T> At<T>(Seq<T> list, int position, T item) => list.Insert(position < 0 || position > list.Count ? list.Count : position, item);

    /// <summary>The items of a field as they come when it is placed for the first time: sorted, nothing hidden.</summary>
    internal Seq<PivotItem> FirstItems(int field)
    {
        var values = Cache.Items(field);
        var order = Enumerable.Range(0, values.Count).ToArray();
        if (!Cache.IsOrdered(field)) Array.Sort(order, (a, b) => Cache.Compare(field, a, b) is not 0 and var c ? c : a.CompareTo(b));
        return Seq<PivotItem>.Wrap([.. order.Where(i => !Cache.IsUnused(field, i)).Select(i => new PivotItem(i))]);
    }

    /// <summary>Adds a value field. Without a function: a sum for numbers, a count for anything else, as Excel chooses.</summary>
    public PivotTable AddValue(int field, int position = -1, PivotFunction? function = null, string? name = null)
    {
        var usual = Cache.UsualFunction(field);
        // what is computed from the others looks like the first of them
        var like = Cache.Fields[field].IsCalculated ? (ValueFields.Count > 0 ? (ValueFields[0].NumberFormat, ValueFields[0].FormatId) : default) : (NumberFormat: Fields[field].NumberFormat, Fields[field].FormatId);
        if (ValueFields.Count > 0 && Cache.CalculatedItems.Count > 0 && IsValue(field)) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: NameOf(field));
        var next = this with { ValueFields = At(ValueFields, position, new PivotValueField(field, name ?? FreeValueName(field, usual)) { Function = name is null ? usual : function ?? usual,
            NumberFormat = (function ?? usual) == PivotFunction.Sum ? like.NumberFormat : null, FormatId = like.FormatId }) };
        // a function chosen by hand only changes the first word of the name
        if (function is { } f && f != usual && name is null) next = next.Summarize(position < 0 || position > ValueFields.Count ? ValueFields.Count : position, f);
        return next.ValueFields.Count == 2 && next.AxisOf(Values) == PivotAxis.None ? next.Put(Values, PivotAxis.Column, -1) : next;
    }

    /// <summary>"Sum of Sales", with a number behind it when that is taken.</summary>
    public string FreeValueName(int field, PivotFunction function) => FreeName(Cache.Words.ValueName(function, NameOf(field)), "", -1);

    private string FreeName(string name, string between, int except)
    {
        if (IsFree(name, except)) return name;
        for (var i = 2;; i++)
            if (IsFree(name + between + i, except)) return name + between + i;
    }

    /// <summary>No value field but <paramref name="except"/> and no field has this name.</summary>
    internal bool IsFree(string name, int except)
    {
        for (var i = 0; i < ValueFields.Count; i++)
            if (i != except && string.Equals(ValueFields[i].Name, name, StringComparison.OrdinalIgnoreCase)) return false;
        for (var i = 0; i < Fields.Count; i++)
            if (string.Equals(NameOf(i), name, StringComparison.OrdinalIgnoreCase)) return false;
        return true;
    }

    public PivotTable RemoveValue(int index)
    {
        var next = this with
        {
            ValueFields = ValueFields.RemoveAt(index),
            Fields = Fields.Map(f => f.SortValue < index ? f : f with { SortValue = f.SortValue == index ? -1 : f.SortValue - 1, SortAt = f.SortValue == index ? default : f.SortAt }),
            Filters = Filters.Map(f => f.ValueField < index ? f : f.ValueField == index ? null : f with { ValueField = f.ValueField - 1 }),
        };
        return next.ValueFields.Count == 1 ? next.Lift(Values) : next;
    }

    public PivotTable MoveValue(int from, int to)
    {
        if (from == to) return this;
        var order = Enumerable.Range(0, ValueFields.Count).ToList();
        order.RemoveAt(from);
        order.Insert(Math.Clamp(to, 0, order.Count), from);
        int Now(int old) => old < 0 ? old : order.IndexOf(old);
        return this with
        {
            ValueFields = Seq<PivotValueField>.Of(order.Select(i => ValueFields[i])),
            Fields = Fields.Map(f => f.SortValue < 0 ? f : f with { SortValue = Now(f.SortValue) }),
            Filters = Filters.Map(f => f.ValueField < 0 ? f : f with { ValueField = Now(f.ValueField) }),
        };
    }

    /// <summary>Takes a field out of a box; out of the values all its value fields.</summary>
    public PivotTable Remove(int field, PivotAxis from)
    {
        if (from != PivotAxis.Value) return AxisOf(field) == from ? Place(field, PivotAxis.None) : this;
        var next = this;
        for (var i = ValueFields.Count - 1; i >= 0; i--)
            if (field == Values || ValueFields[i].Field == field) next = next.RemoveValue(i);
        return next;
    }

    /// <summary>The check box in the field list: into the values when it has only numbers, else into the rows; or out of all boxes.</summary>
    public PivotTable Check(int field, bool on)
    {
        if (!on) return Remove(field, PivotAxis.Value).Place(field, PivotAxis.None);
        return Cache.Fields[field].IsCalculated || Cache.HasOnlyNumbers(field) ? AddValue(field) : Place(field, PivotAxis.Row);
    }

    /// <summary>An empty report with the same data ("Clear All").</summary>
    public PivotTable Emptied() => this with
    {
        RowFields = default, ColumnFields = default, PageFields = default, ValueFields = default, Filters = default,
        Fields = Seq<PivotField>.Wrap([.. Enumerable.Range(0, Fields.Count).Select(i => NewField(Cache, i) with { NumberFormat = null, FormatId = null })]),
    };

    public PivotTable With(int field, Func<PivotField, PivotField> change) => this with { Fields = Fields.SetAt(field, change(Fields[field])) };

    public PivotTable WithValue(int index, Func<PivotValueField, PivotValueField> change)
    {
        var (old, now) = (ValueFields[index], change(ValueFields[index]));
        return this with { ValueFields = ValueFields.SetAt(index, now), Marks = old.Name == now.Name ? Marks : Marks.Map(m => m.Renamed(old.Name, now.Name)) };
    }

    /// <summary>Another function for a value field. A name nobody typed follows it.</summary>
    public PivotTable Summarize(int index, PivotFunction function)
    {
        var v = ValueFields[index];
        if (v.Function == function) return this;
        var usual = Cache.Words.ValueName(v.Function, NameOf(v.Field));
        var own = !v.Name.StartsWith(usual, StringComparison.OrdinalIgnoreCase) || !v.Name.AsSpan(usual.Length).TrimStart("_0123456789").IsEmpty;
        var name = own ? v.Name : FreeName(Cache.Words.ValueName(function, NameOf(v.Field)) + v.Name[usual.Length..].Split('_')[0], "_", index);
        return WithValue(index, x => x with { Function = function, Name = name });
    }

    /// <summary>
    /// "Show values as". The number format follows as in Excel: percents for parts, none for ranks and the index, that of the source again
    /// for the rest. <paramref name="baseItem"/>: a number of the cache, <see cref="PivotValueField.Previous"/> or <see cref="PivotValueField.Next"/>.
    /// </summary>
    public PivotTable ShowAs(int index, PivotShowAs kind, int baseField = -1, int baseItem = -1)
    {
        var v = ValueFields[index];
        // only these are measured against an item
        if (kind is not (PivotShowAs.PercentOf or PivotShowAs.Difference or PivotShowAs.PercentDifference)) baseItem = -1;
        static bool Percents(PivotShowAs k) => k is PivotShowAs.PercentOfGrandTotal or PivotShowAs.PercentOfColumn or PivotShowAs.PercentOfRow or PivotShowAs.PercentOf or PivotShowAs.PercentOfParentRow or PivotShowAs.PercentOfParentColumn or PivotShowAs.PercentOfParent or PivotShowAs.PercentDifference or PivotShowAs.PercentRunningTotal;
        var format = Percents(kind) ? "0.00%" : kind is PivotShowAs.Index or PivotShowAs.RankAscending or PivotShowAs.RankDescending || Percents(v.ShowAs) || v.ShowAs is PivotShowAs.Index or PivotShowAs.RankAscending or PivotShowAs.RankDescending ? null : v.NumberFormat;
        // the item is found by its place in the list of its field, also when that is not placed
        var known = baseItem is >= 0 and < PivotValueField.Previous ? With(baseField, _ => Placed(baseField)) : this;
        return known.WithValue(index, x => x with { ShowAs = kind, BaseField = kind == PivotShowAs.Normal ? x.BaseField : baseField, BaseItem = kind == PivotShowAs.Normal ? x.BaseItem : baseItem, NumberFormat = format });
    }

    // ───────────── layout ─────────────

    /// <summary>The form of the whole report; repeated labels and blank lines are switches of their own.</summary>
    public PivotTable SetForm(PivotForm form) => (this with { Form = form, OutlineNew = form != PivotForm.Tabular, OutlineValues = form != PivotForm.Tabular, CompactValues = form == PivotForm.Compact }).EachAxisField(f => f with { Compact = form == PivotForm.Compact, Outline = form != PivotForm.Tabular });

    public PivotTable RepeatLabels(bool on) => EachAxisField(f => f with { RepeatLabels = on });

    public PivotTable BlankLines(bool on) => EachAxisField(f => f with { BlankLine = on });

    /// <summary>All subtotals of the report: none, at the top or at the bottom of the groups. Functions chosen for a field stay.</summary>
    public PivotTable SetSubtotals(bool on, bool onTop = true) => EachAxisField(f => f with { SubtotalOnTop = onTop, Subtotals = !on ? PivotSubtotals.None : f.Subtotals == PivotSubtotals.None ? PivotSubtotals.Automatic : f.Subtotals });

    // also the fields that are not placed: they come in the same form later, as in Excel
    private PivotTable EachAxisField(Func<PivotField, PivotField> change) => this with { Fields = Fields.Map(change) };

    // ───────────── order ─────────────

    /// <summary>Sorts a field by its names or by a value field (then <paramref name="at"/> says in which column; empty = by the grand total).</summary>
    public PivotTable Sort(int field, PivotSortOrder order, int byValue = -1, Seq<PivotCoordinate> at = default) =>
        With(field, f => f with { Sort = order, SortValue = order == PivotSortOrder.Manual ? -1 : byValue, SortAt = order == PivotSortOrder.Manual || byValue < 0 ? default : at });

    /// <summary>Drags an item to another place among the items of its field; from then on the order is by hand.</summary>
    public PivotTable MoveItem(int field, int item, int position) => With(field, f =>
    {
        var i = f.IndexOf(item);
        return i < 0 ? f : f with { Sort = PivotSortOrder.Manual, SortValue = -1, SortAt = default, Items = At(f.Items.RemoveAt(i), position, f.Items[i]) };
    });

    // ───────────── filters ─────────────

    /// <summary>The check marks: only these items of a field are shown (numbers of the cache).</summary>
    public PivotTable ShowItems(int field, IReadOnlySet<int> items)
    {
        var f = Placed(field);
        if (f.Items.IndexOf(i => items.Contains(i.Item)) < 0) throw new PivotException(PivotRefusal.LastItem, name: NameOf(field));
        var marked = f with { Items = f.Items.Map(i => i with { Hidden = !items.Contains(i.Item) }), SeveralPageItems = f.Axis == PivotAxis.Page || f.SeveralPageItems };
        var next = this with { Fields = Fields.SetAt(field, marked), PageFields = PageFields.Map(p => p.Field == field ? p with { Item = -1 } : p) };
        return Options.SeveralFilters ? next : next with { Filters = Filters.Where(x => x.Field != field) };
    }

    private PivotField Placed(int field) => Cache.Fields[field].IsCalculated ? throw new PivotException(PivotRefusal.CalculatedFieldOnlyValue, name: NameOf(field)) : Fields[field] is { Items.Count: 0 } f ? f with { Items = FirstItems(field) } : Fields[field];

    /// <summary>One item of a page filter, -1 = all.</summary>
    public PivotTable SelectPage(int field, int item) => this with
    {
        PageFields = PageFields.Map(p => p.Field == field ? p with { Item = item } : p),
        Fields = Fields.SetAt(field, Fields[field] with { SeveralPageItems = false, Items = Fields[field].Items.Map(i => i with { Hidden = false }) }),
    };

    /// <summary>Adds a label, value, top or date filter; one of the same sort on the field is replaced, without <see cref="PivotOptions.SeveralFilters"/> every other filter of the field.</summary>
    public PivotTable AddFilter(PivotFilter filter)
    {
        Placed(filter.Field);
        var next = this with { Filters = Filters.Where(f => f.Field != filter.Field || (Options.SeveralFilters && f.IsValue != filter.IsValue)).Add(filter) };
        return Options.SeveralFilters || !Fields[filter.Field].HasHidden ? next : next.With(filter.Field, Shown);
    }

    private static PivotField Shown(PivotField f) => f.HasHidden ? f with { Items = f.Items.Map(i => i with { Hidden = false }) } : f;

    /// <summary>Takes all filters of a field away.</summary>
    public PivotTable ClearFilter(int field) => this with
    {
        Filters = Filters.Where(f => f.Field != field), Fields = Fields.SetAt(field, Shown(Fields[field])), PageFields = PageFields.Map(p => p.Field == field ? p with { Item = -1 } : p),
    };

    public PivotTable ClearFilters() => this with { Filters = default, Fields = Fields.Map(Shown), PageFields = PageFields.Map(p => p with { Item = -1 }) };

    // ───────────── folding ─────────────

    /// <summary>Folds or unfolds the details of one item.</summary>
    public PivotTable Expand(int field, int item, bool on) => With(field, f => f with { Items = f.Items.Map(i => i.Item == item ? i with { Collapsed = !on } : i) });

    /// <summary>The same for all items of a field.</summary>
    public PivotTable ExpandAll(int field, bool on) => With(field, f => f with { Items = f.Items.Map(i => i with { Collapsed = !on }) });
}
