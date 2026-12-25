using System.Windows.Controls;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Pivoting;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>The context menu of a report and the small commands it shares with the ribbon: folding, order, selecting parts, showing values another way.</summary>
public sealed partial class WorkbookView
{
    /// <summary>The menu for the active cell of a report; null outside of one (and for whole rows and columns).</summary>
    internal List<object>? PivotMenu()
    {
        if (ActivePivot is not { } t || ActivePivotCell is not { } c || _state is null || WholeRows is not null) return null;
        var can = !_readOnly;
        List<object> m = [Item("copy", Copy, Keys("copy", "Ctrl+C")), Item("format", () => RequestDialog("formatCells"), Keys("formatCells", "Ctrl+1"), can)];
        var (field, value) = (ActivePivotField, ActivePivotValue);
        if (value >= 0) m.Add(Item("pivot.numberFormat", () => OpenPivotValue(value, 2), null, can));
        m.Add(Item("pivot.refresh", RefreshPivot, "Alt+F5", can));
        var item = c.Kind is PivotCellKind.RowItem or PivotCellKind.ColumnItem && c.Field >= 0 && c.Item >= 0 && !c.IsTotal;
        var before = m.Count;
        if (c.Kind == PivotCellKind.Value && value >= 0) m.Add(SortMenu(t, c, value, can));
        else if (field >= 0 && t.AxisOf(field) is PivotAxis.Row or PivotAxis.Column) m.Add(SortMenu(t, c, -1, can));
        if (field >= 0 && t.AxisOf(field) is PivotAxis.Row or PivotAxis.Column)
        {
            m.Add(FilterMenu(t, field, can));
            if (c.Kind != PivotCellKind.Value)
            {
                var sub = Item("pivot.subtotalOf", () => ToggleSubtotal(field), null, can);
                sub.Header = new TextBlock { Text = _l.Format("pivot.subtotalOf", t.NameOf(field)) };
                sub.IsChecked = t.Fields[field].Subtotals != PivotSubtotals.None;
                m.Add(sub);
                m.Add(Group("pivot.expandMenu", can, Item("pivot.expand", () => ExpandHere(true), null, item), Item("pivot.collapse", () => ExpandHere(false), null, item), new Separator(), Item("pivot.expandAll", () => ExpandField(true)),
                    Item("pivot.collapseAll", () => ExpandField(false))));
            }
        }
        if (m.Count > before) m.Insert(before, new Separator());
        if (value >= 0 && c.Kind is PivotCellKind.Value or PivotCellKind.ValueHeader or PivotCellKind.RowItem or PivotCellKind.ColumnItem && (c.Kind == PivotCellKind.Value || c.Field == PivotTable.Values || c.Kind == PivotCellKind.ValueHeader))
        {
            m.Add(new Separator());
            m.Add(SummarizeMenu(t, value, can));
            m.Add(ShowAsMenu(t, value, can));
            if (c.Kind == PivotCellKind.Value) m.Add(Item("pivot.details", ShowPivotDetails, null, can));
        }
        if (c.Kind != PivotCellKind.Value && field >= 0)
        {
            m.Add(new Separator());
            m.Add(Item("pivot.group.do", GroupPivot, "Shift+Alt+→", can && c.Kind is not (PivotCellKind.PageLabel or PivotCellKind.PageValue)));
            m.Add(Item("pivot.ungroup.do", UngroupPivot, "Shift+Alt+←", can && t.Cache.Fields[field].Group is not null));
            if (item) m.Add(MoveMenu(t, c, can));
        }
        m.Add(new Separator());
        if (value >= 0 && c.Kind is PivotCellKind.Value or PivotCellKind.ValueHeader || c.Field == PivotTable.Values && value >= 0)
        {
            m.Add(Named("pivot.removeNamed", t.ValueFields[value].Name, () => ChangePivot(x => x.RemoveValue(value), "Edit.PivotFields"), can));
            m.Add(Item("pivot.valueSettings", () => OpenPivotValue(value), null, can));
        }
        else if (field >= 0)
        {
            m.Add(Named("pivot.removeNamed", t.NameOf(field), () => ChangePivot(x => x.Place(field, PivotAxis.None), "Edit.PivotFields"), can));
            m.Add(Item("pivot.fieldSettings", () => OpenPivotField(field), null, can));
        }
        m.Add(Item("pivot.options.do", () => OpenPivotOptions(), null, can));
        m.Add(Item(ShowsPivotPane ? "pivot.pane.hide" : "pivot.pane.show", () => ShowsPivotPane = !ShowsPivotPane));
        return m;
    }

    private MenuItem Group(string id, bool enabled, params Control[] items)
    {
        var g = new MenuItem { Header = _l[id], IsEnabled = enabled };
        foreach (var i in items) g.Items.Add(i);
        return g;
    }

    private MenuItem Named(string id, string name, Action run, bool enabled)
    {
        var i = Item(id, run, null, enabled);
        i.Header = new TextBlock { Text = _l.Format(id, name.Length > 40 ? name[..40] + "…" : name) }; // no access keys in names
        return i;
    }

    // ───────────── order ─────────────

    /// <summary>Which field a value sorts, and in which line of the other axis: the innermost row, for the row of totals the columns.</summary>
    private static (int Field, Seq<PivotCoordinate> At)? SortTarget(PivotCell c) => c.Row is { Items.Count: > 0 } r ? (r.Items[r.Items.Count - 1].Field, c.Column?.Items ?? default)
        : c.Column is { Items.Count: > 0 } k ? (k.Items[k.Items.Count - 1].Field, default(Seq<PivotCoordinate>)) : null;

    private MenuItem SortMenu(PivotTable t, PivotCell c, int value, bool can)
    {
        var target = value >= 0 ? SortTarget(c)?.Field ?? -1 : ActivePivotField;
        var numbers = value >= 0 || t.Cache.HasOnlyNumbers(Math.Max(0, target));
        var dates = value < 0 && target >= 0 && t.Cache.HasOnlyDates(target);
        return Group("pivot.sort", can && target >= 0, Item("pivot.filter." + (dates ? "old" : numbers ? "small" : "az"), () => SortPivot(false)), Item("pivot.filter." + (dates ? "new" : numbers ? "large" : "za"), () => SortPivot(true)), new Separator(),
            Item("pivot.filter.more", () => OpenPivotSort(target)));
    }

    /// <summary>Sorts by the active cell: by its value when it is one, else by the names of its field.</summary>
    public void SortPivot(bool descending)
    {
        if (ActivePivotCell is not { } c) return;
        var order = descending ? PivotSortOrder.Descending : PivotSortOrder.Ascending;
        if (c.Kind == PivotCellKind.Value && ActivePivotValue is >= 0 and var value && SortTarget(c) is { } by) ChangePivot(t => t.Sort(by.Field, order, value, by.At), "Edit.PivotSort");
        else if (ActivePivotField is >= 0 and var field) ChangePivot(t => t.Sort(field, order), "Edit.PivotSort");
    }

    private MenuItem MoveMenu(PivotTable t, PivotCell c, bool can)
    {
        var name = t.ItemText(c.Field, c.Item);
        var shown = t.Fields[c.Field].Items.Select(static (i, n) => (i, n)).Where(static x => !x.i.Hidden).Select(static x => x.i.Item).ToList();
        var at = shown.IndexOf(c.Item);
        var g = new MenuItem { Header = _l["pivot.moveMenu"], IsEnabled = can };
        void To(string id, int neighbour, bool behind, bool on) => g.Items.Add(Named("pivot.item." + id, name, () => MovePivotItem(c.Field, c.Item, shown[neighbour], behind), on));
        To("first", 0, false, at > 0);
        To("up", Math.Max(0, at - 1), false, at > 0);
        To("down", Math.Min(shown.Count - 1, at + 1), true, at < shown.Count - 1);
        To("last", shown.Count - 1, true, at < shown.Count - 1);
        g.Items.Add(new Separator());
        var other = t.AxisOf(c.Field) == PivotAxis.Row ? PivotAxis.Column : PivotAxis.Row;
        g.Items.Add(Named(other == PivotAxis.Row ? "pivot.item.toRows" : "pivot.item.toColumns", t.NameOf(c.Field), () => ChangePivot(x => x.Place(c.Field, other), "Edit.PivotFields"), true));
        return g;
    }

    /// <summary>Puts an item before or behind another one of its field.</summary>
    private void MovePivotItem(int field, int item, int neighbour, bool behind) => ChangePivot(t =>
    {
        var order = t.Fields[field].Items.Select(static i => i.Item).ToList();
        order.Remove(item);
        return t.MoveItem(field, item, order.IndexOf(neighbour) + (behind ? 1 : 0));
    }, "Edit.PivotMove");

    // ───────────── filters ─────────────

    private MenuItem FilterMenu(PivotTable t, int field, bool can)
    {
        var chosen = SelectedPivotItems(field);
        return Group("pivot.filterMenu", can, Named("pivot.filter.clear", t.NameOf(field), () => ChangePivot(x => x.ClearFilter(field), "Edit.PivotFilter"), t.IsFiltered(field)), new Separator(),
            Item("pivot.keep", () => KeepPivotItems(field, chosen, keep: true), null, chosen.Count > 0), Item("pivot.hide", () => KeepPivotItems(field, chosen, keep: false), null, chosen.Count > 0), new Separator(),
            Item("pivot.op.Count", () => OpenPivotCondition(field, PivotFilterKind.Count), null, t.ValueFields.Count > 0),
            t.Cache.HasOnlyDates(field) ? Item("pivot.filter.dateMore", () => OpenPivotCondition(field, PivotFilterKind.DateBetween)) : Item("pivot.filter.labelMore", () => OpenPivotCondition(field, PivotFilterKind.CaptionContains)),
            Item("pivot.filter.valueMore", () => OpenPivotCondition(field, PivotFilterKind.ValueGreaterThan), null, t.ValueFields.Count > 0));
    }

    /// <summary>"Keep only selected items" and "Hide selected items".</summary>
    internal void KeepPivotItems(int field, IReadOnlyCollection<int> items, bool keep) => ChangePivot(t =>
        t.ShowItems(field, t.Fields[field].Items.Where(i => !i.Hidden && items.Contains(i.Item) == keep).Select(static i => i.Item).ToHashSet()), "Edit.PivotFilter");

    public void ClearPivotFilters() => ChangePivot(static t => t.ClearFilters(), "Edit.PivotFilter");

    // ───────────── values ─────────────

    private MenuItem SummarizeMenu(PivotTable t, int value, bool can)
    {
        var g = new MenuItem { Header = _l["pivot.summarize"], IsEnabled = can };
        foreach (var f in new[] { PivotFunction.Sum, PivotFunction.Count, PivotFunction.Average, PivotFunction.Max, PivotFunction.Min, PivotFunction.Product })
        {
            var i = Item("pivot.fn." + f, () => ChangePivot(x => x.SummarizeWithFormat(value, f), "Edit.PivotValue"));
            i.IsChecked = t.ValueFields[value].Function == f;
            g.Items.Add(i);
        }
        g.Items.Add(new Separator());
        g.Items.Add(Item("pivot.moreOptions", () => OpenPivotValue(value)));
        return g;
    }

    private MenuItem ShowAsMenu(PivotTable t, int value, bool can)
    {
        var g = new MenuItem { Header = _l["pivot.showAs"], IsEnabled = can };
        foreach (var w in Enum.GetValues<PivotShowAs>())
        {
            var i = Item("pivot.as." + w, () => ShowPivotAs(value, w));
            i.IsChecked = t.ValueFields[value].ShowAs == w;
            g.Items.Add(i);
        }
        g.Items.Add(new Separator());
        g.Items.Add(Item("pivot.moreOptions", () => OpenPivotValue(value, 1)));
        return g;
    }

    /// <summary>What needs no base field is set at once, the others ask for it.</summary>
    internal void ShowPivotAs(int value, PivotShowAs way)
    {
        if (NeedsField(way)) OpenPivotValue(value, 1, way);
        else ChangePivot(t => t.ShowWithFormat(value, way), "Edit.PivotValue");
    }

    // ───────────── folding, totals ─────────────

    /// <summary>Folds or unfolds the active item.</summary>
    public void ExpandHere(bool on)
    {
        if (ActivePivotCell is { Field: >= 0, Item: >= 0 } c) ChangePivot(t => t.Expand(c.Field, c.Item, on), "Edit.PivotExpand");
    }

    /// <summary>"Expand / collapse field": all items of the active field.</summary>
    public void ExpandField(bool on)
    {
        if (ActivePivotField is >= 0 and var field) ChangePivot(t => t.ExpandAll(field, on), "Edit.PivotExpand");
    }

    private void ToggleSubtotal(int field) => ChangePivot(t => t.With(field, static f => f with { Subtotals = f.Subtotals == PivotSubtotals.None ? PivotSubtotals.Automatic : PivotSubtotals.None }), "Edit.PivotField");

    /// <summary>Shift+Alt+arrows in a report group and ungroup its items instead of rows of the sheet.</summary>
    private bool GroupPivotByKey(bool group)
    {
        if (ActivePivot is null || WholeRows is not null || ActivePivotField < 0) return false;
        if (group) GroupPivot();
        else UngroupPivot();
        return true;
    }

    // ───────────── selecting ─────────────

    /// <summary>Selects a part of the active report: "all", "labels", "values", "item" (every line of the active item).</summary>
    public void SelectPivot(string part)
    {
        if (ActivePivot is not { } t || _book!.Pivot(t.Key) is not { } place || _book.PivotReport(t.Key) is not { } r) return;
        List<CellRange> ranges = [];
        switch (part)
        {
            case "labels":
                if (r.LabelColumns > 0) ranges.Add(r.Table with { Right = r.Table.Left + r.LabelColumns - 1 });
                if (r.HeaderRows > 0 && r.Table.Columns > r.LabelColumns) ranges.Add(new CellRange(r.Table.Top, r.Table.Left + r.LabelColumns, r.Table.Top + r.HeaderRows - 1, r.Table.Right));
                break;
            case "values": if (r.Body.Bottom >= r.Body.Top && r.Body.Right >= r.Body.Left) ranges.Add(r.Body); break;
            case "item":
                if (ActivePivotCell is not { Field: >= 0, Item: >= 0 } c || c.Axis is not (PivotAxis.Row or PivotAxis.Column)) return;
                var rows = c.Axis == PivotAxis.Row;
                var lines = rows ? r.Rows : r.Columns;
                for (var i = 0; i < lines.Count; i++)
                {
                    if (((IEnumerable<PivotCoordinate>)lines[i].Items).All(x => x.Field != c.Field || x.Item != c.Item)) continue;
                    var at = (rows ? r.Body.Top : r.Body.Left) + i;
                    if (ranges.Count > 0 && (rows ? ranges[^1].Bottom : ranges[^1].Right) == at - 1) ranges[^1] = rows ? ranges[^1] with { Bottom = at } : ranges[^1] with { Right = at };
                    else ranges.Add(rows ? r.Table with { Top = at, Bottom = at } : r.Table with { Left = at, Right = at });
                }
                break;
            default: ranges.Add(place.Range); break;
        }
        if (ranges.Count == 0) return;
        ShowSheet(place.Sheet);
        Selection!.Select(ranges, ranges[0].TopLeft);
    }

    // ───────────── the whole report ─────────────

    /// <summary>"Clear all": an empty report over the same data.</summary>
    public void ClearPivot() => ChangePivot(static t => t.Emptied(), "Edit.PivotClear");

    public void DeletePivot()
    {
        if (ActivePivot is not { } t) return;
        EditPivot(null, () => Editor.DeletePivot(t));
    }

    public void RenamePivot(string name)
    {
        if (ActivePivot is { } t && name.Trim() is { Length: > 0 } n && n != t.Name) EditPivot(t, () => Editor.RenamePivot(t, n));
    }

    /// <summary>The report a range covers exactly (with its page filters, or from its table corner on).</summary>
    private PivotPlace? WholePivot(Worksheet sheet, CellRange range)
    {
        if (sheet.Pivots.Count == 0 || sheet.PivotAt(range.Bottom, range.Right) is not { } t || _book!.Pivot(t.Key) is not { } place) return null;
        return place.Range == range || _book.PivotReport(t.Key)?.Table == range ? place : null;
    }

    /// <summary>A report dragged or pasted as a whole goes on being one: it moves, or a second one over the same data appears.</summary>
    private bool PutPivot(PivotPlace place, Worksheet to, CellRef at, bool copy)
    {
        // the place is meant for the upper left corner, the page filters included
        var pages = (_book!.PivotReport(place.Table.Key)?.Table.Top ?? place.Range.Top) - place.Range.Top;
        var corner = at with { Row = at.Row + pages };
        var key = place.Table.Key;
        if (EditPivot(null, () =>
        {
            if (copy) key = Editor.CopyPivot(place.Table, to, corner).Key;
            else Editor.MovePivot(place.Table, to, corner);
        }) is not null) return false;
        if (_book.Pivot(key) is { } now && ReferenceEquals(now.Sheet, Sheet)) Selection!.Select(now.Range, now.Range.TopLeft);
        return true;
    }

    /// <summary>What the ribbon shows as the active field: the value field of a number, else the field of a label.</summary>
    internal string? ActivePivotFieldName => ActivePivot is not { } t ? null : ActivePivotCell is { Kind: PivotCellKind.Value or PivotCellKind.ValueHeader } && ActivePivotValue is >= 0 and var value ? t.ValueFields[value].Name
        : ActivePivotField is >= 0 and var f ? t.NameOf(f) : null;

    /// <summary>Another name for the active field; an empty one gives back the name of the source.</summary>
    internal void RenamePivotField(string name)
    {
        name = name.Trim();
        if (name == ActivePivotFieldName) return;
        if (ActivePivotCell is { Kind: PivotCellKind.Value or PivotCellKind.ValueHeader } && ActivePivotValue is >= 0 and var value)
            ChangePivot(t => name.Length == 0 ? t : t.WithValue(value, v => v with { Name = name }), "Edit.PivotValue");
        else if (ActivePivotField is >= 0 and var field) ChangePivot(t => t.With(field, f => f with { Caption = name.Length == 0 || name == t.Cache.Fields[field].Name ? null : name }), "Edit.PivotField");
    }

    /// <summary>The whole report is selected: Delete takes it away, as in Excel.</summary>
    private bool DeletesPivot()
    {
        if (ActivePivot is not { } t || _surface.SelectedObject is not null || _book!.Pivot(t.Key) is not { } place) return false;
        var all = SelectionModel.Disjoint(Selection!.Ranges);
        if (!all.Exists(r => r.Contains(place.Range.Top, place.Range.Left) && r.Contains(place.Range.Bottom, place.Range.Right)) || all.Count > 1 || all[0] != place.Range) return false;
        DeletePivot();
        return true;
    }
}
