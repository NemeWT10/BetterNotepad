using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>A field in one of the boxes of the pane: which one, and for the values which of them.</summary>
internal readonly record struct PivotPart(PivotAxis Area, int Field, int Value = -1);

/// <summary>What the pane, the menus and the ribbon do with the fields of a pivot table, on top of what the table can do itself.</summary>
internal static class PivotMoves
{
    public static readonly PivotAxis[] Areas = [PivotAxis.Page, PivotAxis.Column, PivotAxis.Row, PivotAxis.Value];

    /// <summary>What stands in a box, in its order.</summary>
    public static IReadOnlyList<PivotPart> In(this PivotTable t, PivotAxis area) => area switch
    {
        PivotAxis.Page => [.. t.PageFields.Select(static p => new PivotPart(PivotAxis.Page, p.Field))],
        PivotAxis.Column => [.. t.ColumnFields.Select(static f => new PivotPart(PivotAxis.Column, f))],
        PivotAxis.Row => [.. t.RowFields.Select(static f => new PivotPart(PivotAxis.Row, f))],
        _ => [.. t.ValueFields.Select(static (v, i) => new PivotPart(PivotAxis.Value, v.Field, i))],
    };

    public static string NameOf(this PivotTable t, PivotPart p) => p.Area == PivotAxis.Value ? t.ValueFields[p.Value].Name : t.NameOf(p.Field);

    /// <summary>Whether a field may stand in a box at all; what is only possible sometimes is refused when it is tried.</summary>
    public static bool Fits(this PivotTable t, int field, PivotAxis area) =>
        field == PivotTable.Values ? area is PivotAxis.Row or PivotAxis.Column : area == PivotAxis.Value || !t.Cache.Fields[field].IsCalculated;

    /// <summary>
    /// Moves a field (from the list when <paramref name="from"/> has no box) to a place in a box, counted as the box looks now. Between the
    /// values and the other boxes a field really moves: Excel does the same.
    /// </summary>
    public static PivotTable Move(this PivotTable t, PivotPart from, PivotAxis to, int position = -1)
    {
        if (to == PivotAxis.None) return t.Drop(from);
        if (from.Area == PivotAxis.Value && to == PivotAxis.Value)
        {
            var last = t.ValueFields.Count - 1;
            return t.MoveValue(from.Value, position < 0 ? last : position > from.Value ? position - 1 : position);
        }
        if (to == PivotAxis.Value) return (from.Area == PivotAxis.None ? t : t.Drop(from)).AddWithFormat(from.Field, position);
        if (from.Area == PivotAxis.Value) t = t.RemoveValue(from.Value);
        // the place counts without the field itself
        if (position >= 0 && t.AxisOf(from.Field) == to && t.In(to).ToList().FindIndex(p => p.Field == from.Field) is >= 0 and var now && now < position) position--;
        return t.Place(from.Field, to, position);
    }

    public static PivotTable Drop(this PivotTable t, PivotPart p) => p.Area == PivotAxis.Value ? t.RemoveValue(p.Value) : t.Remove(p.Field, p.Area);

    /// <summary>The check box of the list.</summary>
    public static PivotTable Tick(this PivotTable t, int field, bool on) => on && (t.Cache.Fields[field].IsCalculated || t.Cache.HasOnlyNumbers(field)) ? t.AddWithFormat(field) : t.Check(field, on);

    /// <summary>A new value field that is written like the column it comes from (money as money), which Excel leaves to its user.</summary>
    public static PivotTable AddWithFormat(this PivotTable t, int field, int position = -1)
    {
        var next = t.AddValue(field, position);
        if (next.ValueFields.Count == t.ValueFields.Count) return next;
        var at = position < 0 || position > t.ValueFields.Count ? next.ValueFields.Count - 1 : position;
        return FormatOf(t, field, next.ValueFields[at].Function) is { } format ? next.WithValue(at, v => v with { NumberFormat = v.NumberFormat ?? format }) : next;
    }

    /// <summary>Another function; a number of items is no money: the format taken from the column goes and comes with the function.</summary>
    public static PivotTable SummarizeWithFormat(this PivotTable t, int index, PivotFunction function)
    {
        var v = t.ValueFields[index];
        var own = v.NumberFormat is { } f && f != FormatOf(t, v.Field, PivotFunction.Sum);
        var next = t.Summarize(index, function);
        return own ? next : next.WithValue(index, x => x with { NumberFormat = FormatOf(t, v.Field, function) });
    }

    /// <summary>"Show values as": parts as percents, ranks as plain numbers, and values themselves again in the format of their column.</summary>
    public static PivotTable ShowWithFormat(this PivotTable t, int index, PivotShowAs way, int baseField = -1, int baseItem = -1)
    {
        var next = t.ShowAs(index, way, baseField, baseItem);
        return way is PivotShowAs.Index or PivotShowAs.RankAscending or PivotShowAs.RankDescending ? next : next.WithValue(index, v => v with { NumberFormat = v.NumberFormat ?? FormatOf(t, v.Field, v.Function) });
    }

    private static string? FormatOf(PivotTable t, int field, PivotFunction function) =>
        function is PivotFunction.Sum or PivotFunction.Average or PivotFunction.Max or PivotFunction.Min && t.Cache.Fields[field].NumberFormat is { Length: > 0 } f && f != "General" && f != "@" ? f : null;
}
