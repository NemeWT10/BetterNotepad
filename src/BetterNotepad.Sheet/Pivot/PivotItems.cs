namespace BetterNotepad.Sheet.Pivots;

/// <summary>The items of the fields: which there are, in which order they stand, which are computed from others.</summary>
internal static class PivotItems
{
    /// <summary>The list of a field for the present data: new items come behind the others (or to their place in a sorted field), vanished ones are marked.</summary>
    public static Seq<PivotItem> Refreshed(PivotTable t, int field)
    {
        var f = t.Fields[field];
        var c = t.Cache;
        var values = c.Items(field);
        if (f.Items.Count == 0) f = f with { Items = t.FirstItems(field) };
        var known = new HashSet<int>();
        var list = new List<PivotItem>(values.Count);
        foreach (var i in f.Items)
            if ((uint)i.Item < (uint)values.Count && known.Add(i.Item)) list.Add(i.Missing == c.IsUnused(field, i.Item) ? i : i with { Missing = !i.Missing });
        var old = list.Count;
        var hide = f.HasHidden && !f.ShowNewItems;
        for (var i = 0; i < values.Count; i++)
            if (!known.Contains(i) && !c.IsUnused(field, i)) list.Add(new PivotItem(i) { Hidden = hide });
        if (list.Count - old > 1) list.Sort(old, list.Count - old, Comparer<PivotItem>.Create((a, b) => c.Compare(field, a.Item, b.Item) is not 0 and var r ? r : a.Item.CompareTo(b.Item)));
        if (f.Sort != PivotSortOrder.Manual && f.SortValue < 0) SortByName(t, field, list, f.Sort);
        return Seq<PivotItem>.Of(list) is var next && next == t.Fields[field].Items ? t.Fields[field].Items : next;
    }

    private static void SortByName(PivotTable t, int field, List<PivotItem> list, PivotSortOrder order)
    {
        var c = t.Cache;
        var values = c.Items(field);
        var down = order == PivotSortOrder.Descending ? -1 : 1;
        PivotValue Name(PivotItem i) => i.Caption is { } own ? PivotValue.Of(own) : values[i.Item];
        list.Sort((a, b) => (c.IsOrdered(field) ? a.Item.CompareTo(b.Item) : PivotOrder.Compare(Name(a), Name(b), c.Region.Culture, t.Options.SortByCustomLists)) is not 0 and var r ? r * down : a.Item.CompareTo(b.Item) * down);
    }

    /// <summary>The nodes inside a node in the order they are shown.</summary>
    public static List<int> Children(PivotTable t, PivotCube cube, PivotTree tree, int node, int field, bool isRow)
    {
        var f = t.Fields[field];
        var children = tree.Children(node);
        if (f.ShowEmptyItems)
        {
            foreach (var i in f.Items)
                if (!i.Hidden && !i.Missing) tree.Add(node, i.Item);
            children = tree.Children(node);
        }
        var place = new int[t.Cache.Items(field).Count];
        for (var i = 0; i < f.Items.Count; i++) place[f.Items[i].Item] = i;
        var sorted = new List<int>(children);
        if (f.Sort != PivotSortOrder.Manual && f.SortValue >= 0 && f.SortValue < t.ValueFields.Count)
        {
            var down = f.Sort == PivotSortOrder.Descending ? -1 : 1;
            var at = Other(t, cube, f.SortAt, isRow);
            var by = sorted.ToDictionary(n => n, n => isRow ? cube.Value(n, at, f.SortValue) : cube.Value(at, n, f.SortValue));
            sorted.Sort((a, b) =>
            {
                CellValue x = by[a], y = by[b];
                // without a value: always last
                if (x.Kind == ValueKind.Number != (y.Kind == ValueKind.Number)) return x.Kind == ValueKind.Number ? -1 : 1;
                var r = x.Kind == ValueKind.Number ? x.Number.CompareTo(y.Number) * down : 0;
                return r != 0 ? r : place[tree.Item(a)].CompareTo(place[tree.Item(b)]);
            });
        }
        else sorted.Sort((a, b) => place[tree.Item(a)].CompareTo(place[tree.Item(b)]));
        return sorted;
    }

    /// <summary>The column (for sorting rows) or row the values are compared in.</summary>
    private static int Other(PivotTable t, PivotCube cube, Seq<PivotCoordinate> at, bool isRow)
    {
        var tree = isRow ? cube.Columns : cube.Rows;
        var fields = isRow ? cube.ColumnFields : cube.RowFields;
        var node = 0;
        foreach (var f in fields)
        {
            if (at.IndexOf(c => c.Field == f) is not (>= 0 and var i)) break;
            node = tree.Find(node, at[i].Item);
            if (node < 0) return -1;
        }
        return node;
    }
}
