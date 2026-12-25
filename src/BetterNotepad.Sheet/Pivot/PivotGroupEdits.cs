using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>What changes the shared data of pivot tables without reading the source: groups, calculated fields and items.</summary>
public sealed partial class WorkbookEditor
{
    private (PivotTable Table, PivotCache Cache) Data(PivotTable table)
    {
        var (_, _, state) = Find(table);
        if (!state.Table.Cache.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: state.Table.Name);
        LoadPivotSheets();
        return (state.Table, state.Table.Cache);
    }

    /// <summary>Other fields for a cache; <paramref name="own"/> is only done to the pivot table it was asked for.</summary>
    private void Refield(string action, PivotTable table, PivotRefresh fresh, Func<PivotTable, PivotTable> own, Func<PivotTable, PivotTable>? each = null) => Edit(action, null, () =>
        Replace(table.Cache, fresh.Cache, t =>
        {
            var next = fresh.Follow(t);
            if (each is not null) next = each(next);
            return t.Key == table.Key ? own(next) : next;
        }));

    private static string FreeFieldName(PivotCache c, string name)
    {
        if (c.FieldIndex(name) < 0) return name;
        for (var i = 2;; i++)
            if (c.FieldIndex(name + i) < 0) return name + i;
    }

    private static int[] Same(int count) => [.. Enumerable.Range(0, count)];

    // ───────────── groups ─────────────

    /// <summary>What the dialog for grouping starts with; null when the field can only be grouped by choosing items.</summary>
    public PivotGrouping? PivotGroupingFor(PivotTable table, int field)
    {
        var c = Data(table).Cache;
        var f = c.Fields[field];
        if (f.IsCalculated) return null;
        if (f.Group is PivotNumberGrouping) return f.Group;
        if (f.Group is PivotDateGrouping d)
            return d with { Unit = ((IEnumerable<PivotCacheField>)c.Fields).Select(x => x.Group).OfType<PivotDateGrouping>().Where(x => x.Base == d.Base).Aggregate(PivotDateUnits.None, (u, x) => u | x.Unit) };
        if (f.Group is not null || PivotGroups.Limits(c, field) is not { } l) return null;
        if (l.Dates) return new PivotDateGrouping(field, l.Max - l.Min > 366 ? PivotDateUnits.Months | PivotDateUnits.Years : l.Max - l.Min < 1 ? PivotDateUnits.Hours : PivotDateUnits.Months, l.Min, PivotGroups.EndOf(l.Max));
        return new PivotNumberGrouping(field, l.Min, l.Max, l.Max > l.Min ? Math.Pow(10, Math.Floor(Math.Log10(l.Max - l.Min))) : 1);
    }

    public void GroupPivotNumbers(PivotTable table, int field, PivotNumberGrouping grouping)
    {
        var (t, c) = Data(table);
        if (c.CalculatedItems.Count > 0) throw new PivotException(PivotRefusal.GroupAndCalculatedItem, name: t.NameOf(c.CalculatedItems[0].Field));
        if (c.Fields[field].Column < 0 || PivotGroups.Limits(c, field) is not { Dates: false }) throw new PivotException(PivotRefusal.CannotGroup, name: t.NameOf(field));
        var g = (PivotNumberGrouping)PivotGroups.WithLimits(c, grouping with { Base = field });
        if (!(g.Step > 0) || !double.IsFinite(g.Step) || g.End < g.Start || (g.End - g.Start) / g.Step > 30000) throw new PivotException(PivotRefusal.GroupLimits);
        Regroup("Edit.PivotGroup", t, field, g);
    }

    /// <summary>Another grouping of a field by itself, or none: its items are others now.</summary>
    private void Regroup(string action, PivotTable t, int field, PivotGrouping? g)
    {
        var c = t.Cache;
        // groups made by hand of the items it had have nothing to stand on any more
        var (fields, keep) = Without(c, ByHand(c, [field]), field);
        var now = keep[field];
        fields[now] = c.Fields[field] with { Parent = -1, Group = g is null ? null : g with { Base = now }, Groups = g is null ? default : PivotGroups.Names(c, g with { Base = field }) };
        var gone = new int[c.Items(field).Count];
        Array.Fill(gone, -1);
        Refield(action, t, PivotRefresh.Fielded(c, fields, keep, new() { [field] = gone }), x => x, x => x.With(now, p => p with { NumberFormat = g is null ? x.NewField(x.Cache, now).NumberFormat : null, FormatId = g is null ? x.NewField(x.Cache, now).FormatId : null }));
    }

    /// <summary>Several units make a field for each; <paramref name="grouping"/>.Unit holds all of them.</summary>
    public void GroupPivotDates(PivotTable table, int field, PivotDateGrouping grouping)
    {
        var (t, c) = Data(table);
        var of = c.Fields[field].Group is PivotDateGrouping d ? d.Base : field;
        if (c.CalculatedItems.Count > 0) throw new PivotException(PivotRefusal.GroupAndCalculatedItem, name: t.NameOf(c.CalculatedItems[0].Field));
        if (c.Fields[of].Column < 0 || PivotGroups.Limits(c, of) is not { Dates: true }) throw new PivotException(PivotRefusal.CannotGroup, name: t.NameOf(of));
        var units = Enum.GetValues<PivotDateUnits>().Where(u => u != PivotDateUnits.None && grouping.Unit.HasFlag(u)).ToArray();
        var days = units is [PivotDateUnits.Days] ? Math.Clamp(grouping.Days, 1, 32767) : 1;
        var limits = (PivotDateGrouping)PivotGroups.WithLimits(c, grouping with { Base = of, Days = days });
        if (units.Length == 0 || limits.End <= limits.Start || limits.Start < 0) throw new PivotException(PivotRefusal.GroupLimits);
        var (fields, keep) = WithoutDates(c, of);
        var first = fields.Count;
        var names = c with { Fields = Seq<PivotCacheField>.Of(fields) };
        foreach (var u in units)
        {
            var g = limits with { Unit = u, Base = keep[of] };
            fields.Add(new PivotCacheField(FreeFieldName(names, $"{c.Words.Units[System.Numerics.BitOperations.Log2((uint)u)]} ({c.Fields[of].Name})")) { Group = g, Groups = PivotGroups.Names(g, c.Region) });
        }
        fields[keep[of]] = fields[keep[of]] with { Parent = fields.Count - 1 };
        var places = Places(t, [of, .. DateGroups(c, of)]);
        Refield("Edit.PivotGroup", t, PivotRefresh.Fielded(c, fields, keep), x =>
        {
            x = x.Place(keep[of], PivotAxis.None);
            if (places is not { } p) return x;
            // the greatest unit outside
            for (var i = 0; i < units.Length; i++) x = x.Place(first + i, p.Axis, p.Position);
            return x;
        });
    }

    /// <summary>Puts a field into a box as <see cref="PivotTable.Place"/> does; a field of dates for the rows or columns is grouped by itself, as Excel does it: by months, and by quarters and years when there are several.</summary>
    public void PlacePivotField(PivotTable table, int field, PivotAxis axis, int position = -1, bool groupDates = true)
    {
        var (_, _, state) = Find(table);
        var t = state.Table;
        if (groupDates && axis is PivotAxis.Row or PivotAxis.Column && field >= 0 && t.Cache.HasRecords && t.Cache.CalculatedItems.Count == 0 && t.Cache.Fields[field] is { Parent: < 0, Group: null } && t.Fields[field].Axis == PivotAxis.None && t.Cache.HasOnlyDates(field) && PivotGroups.Limits(t.Cache, field) is { } l
            && SheetDates.FromSerial(l.Min, t.Cache.Region.Date1904) is { } from && SheetDates.FromSerial(l.Max, t.Cache.Region.Date1904) is { } to && (from.Year, from.Month) != (to.Year, to.Month))
            using (Group("Edit.Pivot"))
            {
                SetPivot(t.Place(field, axis, position));
                GroupPivotDates(t, field, new PivotDateGrouping(field, from.Year == to.Year ? PivotDateUnits.Months : PivotDateUnits.Months | PivotDateUnits.Quarters | PivotDateUnits.Years, 0, 0));
            }
        else SetPivot(t.Place(field, axis, position));
    }

    /// <summary>The fields that group the dates of a field.</summary>
    private static IEnumerable<int> DateGroups(PivotCache c, int of) => Enumerable.Range(0, c.Fields.Count).Where(i => i != of && c.Fields[i].Group is PivotDateGrouping g && g.Base == of);

    /// <summary>The fields without the groups of some dates, and the number each one has then.</summary>
    private static (List<PivotCacheField> Fields, int[] Keep) WithoutDates(PivotCache c, int of) => Without(c, [.. DateGroups(c, of), .. ByHand(c, [of, .. DateGroups(c, of)])], of);

    /// <summary>The fields with groups made by hand of the items of some fields, and those made of these.</summary>
    private static HashSet<int> ByHand(PivotCache c, IEnumerable<int> of)
    {
        var all = of.ToHashSet();
        var found = new HashSet<int>();
        for (var more = true; more;)
        {
            more = false;
            for (var i = 0; i < c.Fields.Count; i++)
                if (c.Fields[i].Group is PivotItemGrouping g && g.Base != i && all.Contains(g.Base) && all.Add(i)) more = found.Add(i);
        }
        return found;
    }

    private static (List<PivotCacheField> Fields, int[] Keep) Without(PivotCache c, HashSet<int> gone, int freed)
    {
        var keep = new int[c.Fields.Count];
        var fields = new List<PivotCacheField>();
        for (var i = 0; i < keep.Length; i++)
        {
            keep[i] = gone.Contains(i) ? -1 : fields.Count;
            if (keep[i] >= 0) fields.Add(i == freed ? c.Fields[i] with { Parent = -1, Group = c.Fields[i].Group is PivotItemGrouping ? c.Fields[i].Group : null, Groups = c.Fields[i].Group is PivotItemGrouping ? c.Fields[i].Groups : default } : c.Fields[i]);
        }
        for (var i = 0; i < fields.Count; i++)
        {
            var f = fields[i];
            if (f.Group is { } g && keep[g.Base] != g.Base) f = f with { Group = g with { Base = keep[g.Base] } };
            // of groups of groups those behind a vanished one come next
            var parent = f.Parent;
            while (parent >= 0 && keep[parent] < 0) parent = c.Fields[parent].Parent;
            if (f.Parent >= 0 && (parent < 0 ? -1 : keep[parent]) != f.Parent) f = f with { Parent = parent < 0 ? -1 : keep[parent] };
            fields[i] = f;
        }
        return (fields, keep);
    }

    /// <summary>Where the first of some fields stands in a pivot table.</summary>
    private static (PivotAxis Axis, int Position)? Places(PivotTable t, IEnumerable<int> fields)
    {
        var all = fields.ToHashSet();
        foreach (var (axis, list) in ((PivotAxis, IEnumerable<int>)[])[(PivotAxis.Row, t.RowFields), (PivotAxis.Column, t.ColumnFields), (PivotAxis.Page, ((IEnumerable<PivotPageField>)t.PageFields).Select(p => p.Field))])
        {
            var at = list.TakeWhile(f => !all.Contains(f)).Count();
            if (at < list.Count()) return (axis, at);
        }
        return null;
    }

    /// <summary>Puts items of a field together into a new group ("Group1"), in a field of their own left of it.</summary>
    public void GroupPivotItems(PivotTable table, int field, IReadOnlyCollection<int> items)
    {
        var (t, c) = Data(table);
        if (c.CalculatedItems.Count > 0) throw new PivotException(PivotRefusal.GroupAndCalculatedItem, name: t.NameOf(c.CalculatedItems[0].Field));
        var values = c.Items(field);
        if (items.Count < 2 || c.Fields[field].IsCalculated || c.IsOrdered(field) || (c.Fields[field].Parent is >= 0 and var above && c.Fields[above].Group is PivotDateGrouping)) throw new PivotException(PivotRefusal.CannotGroup, name: t.NameOf(field));
        // the file says for every value of the column in which group of each level it is; here it is asked for the items of this field
        var root = Column(c, field);
        var raw = Enumerable.Range(0, c.Items(root).Count).Select(i => field == root ? i : GroupOf(c.Fields[field], i)).ToArray();
        var parent = c.Fields[field].Parent is >= 0 and var up && c.Fields[up].Group is PivotItemGrouping ? up : -1;
        List<PivotValue> groups = parent < 0 ? [.. values] : [.. (IEnumerable<PivotValue>)c.Fields[parent].Groups];
        var of = Enumerable.Range(0, values.Count).ToList();
        if (parent >= 0)
        {
            for (var i = 0; i < of.Count; i++) of[i] = -1;
            for (var i = 0; i < raw.Length; i++)
                if (raw[i] >= 0 && of[raw[i]] < 0) of[raw[i]] = GroupOf(c.Fields[parent], i);
            for (var i = 0; i < of.Count; i++)
                if (of[i] < 0)
                {
                    of[i] = groups.Count;
                    groups.Add(values[i]);
                }
        }
        var before = of.ToArray();
        var name = c.Words.Group;
        var number = 1;
        foreach (var i in items) of[i] = groups.Count;
        // the names of groups that go now are free
        while (groups.Where((_, i) => of.Contains(i)).Any(g => string.Equals(g.Text, name + number, StringComparison.OrdinalIgnoreCase))) number++;
        groups.Add(PivotValue.Of(name + number));
        var map = Compact(of, groups);
        var fields = ((IEnumerable<PivotCacheField>)c.Fields).ToList();
        var made = new PivotItemGrouping(root, Seq<int>.Of(raw.Select(i => i < 0 ? 0 : of[i])));
        if (parent >= 0)
        {
            fields[parent] = fields[parent] with { Group = made, Groups = Seq<PivotValue>.Of(groups) };
            Refield("Edit.PivotGroup", t, PivotRefresh.Fielded(c, fields, Same(c.Fields.Count), new() { [parent] = map }), x => x, InPlace(c, parent, [.. items.Select(i => before[i])], map, _ => [groups.Count - 1]));
            return;
        }
        fields.Add(new PivotCacheField(FreeFieldName(c, c.Fields[Column(c, field)].Name)) { Group = made, Groups = Seq<PivotValue>.Of(groups) });
        fields[field] = fields[field] with { Parent = fields.Count - 1 };
        var at = fields.Count - 1;
        Refield("Edit.PivotGroup", t, PivotRefresh.Fielded(c, fields, Same(c.Fields.Count)), x =>
        {
            if (Places(x, [field]) is not { Axis: not PivotAxis.Page } p) return x;
            // in the order of what is grouped; what stays alone stays folded as it was
            var list = ((IEnumerable<PivotItem>)x.Fields[field].Items).Where(i => i.Item < of.Count).GroupBy(i => of[i.Item]).Select(g => new PivotItem(g.Key) { Collapsed = g.Count() == 1 && g.First().Collapsed });
            return x.With(at, f => f with { Items = Seq<PivotItem>.Of(list) }).Place(at, p.Axis, p.Position);
        });
    }

    /// <summary>The group a value of the column is in, -1 = the list does not know it yet.</summary>
    private static int GroupOf(PivotCacheField f, int value) => f.Group is PivotItemGrouping g && value < g.GroupOf.Count ? g.GroupOf[value] : -1;

    /// <summary>The column of the source groups are made of in the end.</summary>
    private static int Column(PivotCache c, int field)
    {
        for (var steps = 0; c.Fields[field].Group is { } g && g.Base != field && steps < c.Fields.Count; steps++) field = g.Base;
        return field;
    }

    /// <summary>New groups stand where the first of those was that they take the place of, in every pivot table over the data.</summary>
    private Func<PivotTable, PivotTable> InPlace(PivotCache c, int field, IReadOnlyCollection<int> replaced, int[] map, Func<PivotTable, int[]> made)
    {
        var places = new Dictionary<int, int>();
        foreach (var p in _book.PivotTables)
        {
            if (p.Table.Cache.Id != c.Id || p.Table.Fields[field].Items is not { Count: > 0 } list) continue;
            var first = list.IndexOf(i => replaced.Contains(i.Item));
            if (first >= 0) places[p.Table.Key] = ((IEnumerable<PivotItem>)list).Take(first).Count(i => i.Item < map.Length && map[i.Item] >= 0);
        }
        return x => !places.TryGetValue(x.Key, out var at) ? x : x.With(field, f =>
        {
            var list = ((IEnumerable<PivotItem>)f.Items).ToList();
            list.InsertRange(Math.Min(at, list.Count), made(x).Where(i => f.IndexOf(i) < 0).Select(i => new PivotItem(i)));
            return f with { Items = Seq<PivotItem>.Of(list) };
        });
    }

    /// <summary>Takes groups nobody is in out of the list; gives the new number of each old one.</summary>
    private static int[] Compact(List<int> of, List<PivotValue> groups)
    {
        var used = of.ToHashSet();
        var map = new int[groups.Count];
        var kept = new List<PivotValue>();
        for (var i = 0; i < map.Length; i++)
        {
            map[i] = used.Contains(i) ? kept.Count : -1;
            if (map[i] >= 0) kept.Add(groups[i]);
        }
        for (var i = 0; i < of.Count; i++) of[i] = map[of[i]];
        groups.Clear();
        groups.AddRange(kept);
        return map;
    }

    /// <summary>Takes the grouping of a field away; of groups made by hand only the given items (null = all).</summary>
    public void UngroupPivot(PivotTable table, int field, IReadOnlyCollection<int>? items = null)
    {
        var (t, c) = Data(table);
        switch (c.Fields[field].Group)
        {
            case PivotNumberGrouping: Regroup("Edit.PivotUngroup", t, field, null); return;
            case PivotDateGrouping d:
            {
                var (fields, keep) = WithoutDates(c, d.Base);
                var place = Places(t, [d.Base, .. DateGroups(c, d.Base)]);
                Refield("Edit.PivotUngroup", t, PivotRefresh.Fielded(c, fields, keep), x => place is { } p && x.Fields[keep[d.Base]].Axis == PivotAxis.None ? x.Place(keep[d.Base], p.Axis, p.Position) : x);
                return;
            }
            case PivotItemGrouping g:
            {
                var groups = ((IEnumerable<PivotValue>)c.Fields[field].Groups).ToList();
                var of = ((IEnumerable<int>)g.GroupOf).ToList();
                // what was grouped: the column itself, or the groups of the level below
                var below = c.Fields.IndexOf(f => f.Parent == field);
                if (below < 0) below = g.Base;
                var values = c.Items(below);
                int Below(int i) => below == g.Base ? i : GroupOf(c.Fields[below], i);
                var alone = new Dictionary<int, int>();
                for (var i = 0; i < of.Count; i++)
                    if ((items is null || items.Contains(of[i])) && Below(i) is >= 0 and var item)
                    {
                        if (!alone.TryGetValue(item, out var own))
                        {
                            alone[item] = own = groups.Count;
                            groups.Add(values[item]);
                        }
                        of[i] = own;
                    }
                var map = Compact(of, groups);
                if (items is not null && Enumerable.Range(0, of.Count).GroupBy(i => of[i]).Any(x => x.Select(Below).Distinct().Count() > 1))
                {
                    var some = c.Fields.SetAt(field, c.Fields[field] with { Group = g with { GroupOf = Seq<int>.Of(of) }, Groups = Seq<PivotValue>.Of(groups) });
                    Refield("Edit.PivotUngroup", t, PivotRefresh.Fielded(c, [.. some], Same(c.Fields.Count), new() { [field] = map }), x => x,
                        InPlace(c, field, items, map, x => [.. Enumerable.Range(0, of.Count).Where(i => items.Contains(g.GroupOf[i])).OrderBy(i => x.Fields[below].IndexOf(Below(i))).Select(i => of[i]).Distinct()]));
                    return;
                }
                // nothing is together any more: the field goes; groups made of its groups stand on what is below now
                var (fields, keep) = Without(c, [field], -1);
                Refield("Edit.PivotUngroup", t, PivotRefresh.Fielded(c, fields, keep), x => x);
                return;
            }
            default: throw new PivotException(PivotRefusal.NothingToDo, name: t.NameOf(field));
        }
    }

    // ───────────── calculated fields and items ─────────────

    private static void CheckFieldName(PivotTable t, string name, int except)
    {
        if (name.Length is 0 or > 255) throw new PivotException(PivotRefusal.NameInvalid, name: name);
        for (var i = 0; i < t.Fields.Count; i++)
            if (i != except && (Same(t.Cache.Fields[i].Name, name) || Same(t.NameOf(i), name))) throw new PivotException(PivotRefusal.NameTaken, name: name);
    }

    /// <summary>Adds a calculated field or changes its formula (as the user writes it: ='Sales'*0,23). Gives its number.</summary>
    public int SetPivotCalculatedField(PivotTable table, string name, string formula)
    {
        var (t, c) = Data(table);
        name = name.Trim();
        var at = c.Fields.IndexOf(f => f.IsCalculated && Same(f.Name, name));
        if (at < 0) CheckFieldName(t, name, -1);
        var text = PivotFormulas.ToFile(formula, c, -1, _book.FormulaLocale);
        var fields = ((IEnumerable<PivotCacheField>)c.Fields).ToList();
        if (at < 0)
        {
            at = fields.Count;
            fields.Add(new PivotCacheField(name) { Formula = text });
        }
        else fields[at] = fields[at] with { Formula = text };
        if (PivotFormulas.IsCircular(c with { Fields = Seq<PivotCacheField>.Of(fields) }, at)) throw new PivotException(PivotRefusal.FormulaInvalid, name: name);
        Refield("Edit.PivotFormula", t, PivotRefresh.Fielded(c, fields, Same(c.Fields.Count)), x => x);
        return at;
    }

    public void DeletePivotCalculatedField(PivotTable table, int field)
    {
        var (t, c) = Data(table);
        if (!c.Fields[field].IsCalculated) throw new PivotException(PivotRefusal.NothingToDo, name: t.NameOf(field));
        var (fields, keep) = Without(c, [field], -1);
        Refield("Edit.PivotFormula", t, PivotRefresh.Fielded(c, fields, keep), x => x);
    }

    /// <summary>What Excel does not do together with calculated items: a report it could not refresh must not come about.</summary>
    private static void CheckCalculatedItems(PivotTable t, IReadOnlyCollection<int> fields)
    {
        if (fields.Count == 0) return;
        foreach (var f in fields)
            if (t.Fields[f].Axis == PivotAxis.Page) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: t.NameOf(f));
        if (((IEnumerable<PivotValueField>)t.ValueFields).GroupBy(v => v.Field).FirstOrDefault(g => g.Count() > 1) is { } twice) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: t.NameOf(twice.Key));
        if (t.ValueFields.IndexOf(v => t.Fields[v.Field].Axis != PivotAxis.None) is >= 0 and var both) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: t.NameOf(t.ValueFields[both].Field));
        if (t.ValueFields.IndexOf(v => v.Function is PivotFunction.Average or PivotFunction.StdDev or PivotFunction.StdDevP or PivotFunction.Var or PivotFunction.VarP) is >= 0 and var i) throw new PivotException(PivotRefusal.CalculatedItemFunction, name: t.ValueFields[i].Name);
        if (t.Fields.IndexOf(f => f.Subtotals is not (PivotSubtotals.None or PivotSubtotals.Automatic)) is >= 0 and var own) throw new PivotException(PivotRefusal.CalculatedItemFunction, name: t.NameOf(own));
    }

    /// <summary>Adds a calculated item to a field or changes its formula. Gives its number.</summary>
    public int SetPivotCalculatedItem(PivotTable table, int field, string name, string formula)
    {
        var (t, c) = Data(table);
        name = name.Trim();
        var f = c.Fields[field];
        // Excel refuses the other one wherever in the data one of them is
        if (c.Fields.IndexOf(x => x.Group is not null) is >= 0 and var grouped) throw new PivotException(PivotRefusal.GroupAndCalculatedItem, name: t.NameOf(grouped));
        if (f.Column < 0) throw new PivotException(PivotRefusal.CalculatedFieldOnlyValue, name: t.NameOf(field));
        foreach (var p in _book.PivotTables)
        {
            if (p.Table.Cache.Id != c.Id) continue;
            CheckCalculatedItems(p.Table, [field]);
            if (p.Table.IsValue(field)) throw new PivotException(PivotRefusal.CalculatedItemPlace, name: t.NameOf(field));
        }
        var values = c.Items(field);
        var at = Enumerable.Range(0, values.Count).FirstOrDefault(i => Same(PivotTexts.Of(values[i], c.Region), name), -1);
        var known = c.CalculatedItems.IndexOf(x => x.Field == field && x.Item == at);
        if (name.Length is 0 or > 255) throw new PivotException(PivotRefusal.NameInvalid, name: name);
        if (at >= 0 && known < 0) throw new PivotException(PivotRefusal.NameTaken, name: name);
        var text = PivotFormulas.ToFile(formula, c, field, _book.FormulaLocale);
        PivotCache now;
        if (known >= 0) now = c with { CalculatedItems = c.CalculatedItems.SetAt(known, c.CalculatedItems[known] with { Formula = text }), Written = null };
        else
        {
            // the list of the column gets one more item; the records stay as they are
            at = values.Count;
            var rows = c.Records!.WithItem(f.Column, PivotValue.Of(name));
            now = c with { Fields = c.Fields.SetAt(field, f with { Listed = default }), Rows = new Lazy<PivotRecords?>(rows), CalculatedItems = c.CalculatedItems.Add(new PivotCalculatedItem(field, at, text)), Written = null };
            _ = now.Rows.Value;
        }
        var fresh = new PivotRefresh { Cache = now, Fields = Same(c.Fields.Count) };
        Refield("Edit.PivotFormula", t, fresh, x => x);
        return at;
    }

    public void DeletePivotCalculatedItem(PivotTable table, int field, int item)
    {
        var (t, c) = Data(table);
        if (c.CalculatedItems.IndexOf(x => x.Field == field && x.Item == item) is not (>= 0 and var at)) throw new PivotException(PivotRefusal.NothingToDo, name: t.NameOf(field));
        var count = c.Items(field).Count;
        var rows = c.Records!.WithoutItem(c.Fields[field].Column, item);
        var now = c with
        {
            Fields = c.Fields.SetAt(field, c.Fields[field] with { Listed = default, Unused = c.Fields[field].Unused is { } u ? [.. u.Where((_, i) => i != item)] : null }), Rows = new Lazy<PivotRecords?>(rows), Written = null,
            CalculatedItems = c.CalculatedItems.RemoveAt(at).Map(x => x.Field == field && x.Item > item ? x with { Item = x.Item - 1 } : x),
        };
        _ = now.Rows.Value;
        Refield("Edit.PivotFormula", t, new PivotRefresh { Cache = now, Fields = Same(c.Fields.Count), Items = new() { [field] = [.. Enumerable.Range(0, count).Select(i => i == item ? -1 : i > item ? i - 1 : i)] } }, x => x);
    }
}
