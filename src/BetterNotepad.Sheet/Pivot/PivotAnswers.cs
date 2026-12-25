using System.Globalization;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Finding the line of a report that names of items describe.</summary>
internal static class PivotAnswers
{
    /// <summary>The cells of a line have values: not a blank line, not a heading whose subtotal stands elsewhere.</summary>
    public static bool ShowsValues(PivotTable t, PivotLine l, bool isRow)
    {
        if (l.Kind == PivotLineKind.Blank) return false;
        if (l.Kind != PivotLineKind.Heading) return true;
        var values = (isRow ? t.RowFields : t.ColumnFields).IndexOf(f => f == PivotTable.Values);
        if (values == l.Level || l.Items.Count == 0) return false;
        return isRow && values <= l.Level && t.Fields[l.Items[^1].Field].SubtotalOnTop && IsOnly(t, l.Items[^1].Field);
    }

    /// <summary>The field has a single subtotal, so its item alone says which.</summary>
    public static bool IsOnly(PivotTable t, int field) => PivotSubtotalsOf.Single(t.Fields[field].Subtotals) is not null;

    /// <summary>
    /// The one line with all asked items of its axis, of which the innermost is its own; outer items need not be named as long as only
    /// one line fits. -1 = none, or several.
    /// </summary>
    public static int Line(PivotTable t, IReadOnlyList<PivotLine> lines, bool isRow, Dictionary<int, int> asked, int value)
    {
        var axis = isRow ? t.RowFields : t.ColumnFields;
        var wanted = asked.Where(a => axis.IndexOf(f => f == a.Key) >= 0).ToArray();
        var plain = axis.IndexOf(f => f != PivotTable.Values) < 0;
        var found = -1;
        for (var i = 0; i < lines.Count; i++)
        {
            var l = lines[i];
            if (!ShowsValues(t, l, isRow) || (l.Value >= 0 && t.ValueFields.Count > 1 && axis.IndexOf(f => f == PivotTable.Values) >= 0 && l.Value != value)) continue;
            if (wanted.Length == 0)
            {
                if (!plain && l.Kind != PivotLineKind.GrandTotal) continue;
            }
            else
            {
                // a folded item with the values inside of it has a place without item behind it
                var own = ((IEnumerable<PivotCoordinate>)l.Items).LastOrDefault(x => x.Item >= 0, new PivotCoordinate(-1, -1)).Field;
                if (!Array.Exists(wanted, w => w.Key == own) || !Array.TrueForAll(wanted, w => l.Items.IndexOf(x => x.Field == w.Key && x.Item == w.Value) >= 0)) continue;
                if (l.Function is not null && !IsOnly(t, l.Items[^1].Field)) continue;
            }
            if (found >= 0) return -1;
            found = i;
        }
        return found;
    }

    /// <summary>The item a value names: its text as shown (any case), its number, or the number of a group (3 = March); -1 = none.</summary>
    public static int Item(PivotTable t, int field, CellValue v)
    {
        var items = t.Cache.Items(field);
        if (v.IsEmpty) // an argument left out; an empty text names nothing
        {
            for (var i = 0; i < items.Count; i++)
                if (items[i].Kind == PivotValueKind.Blank) return Renamed(i) ? -1 : i;
            return -1;
        }
        if (v.Kind == ValueKind.Number)
        {
            switch (t.Cache.Fields[field].Group)
            {
                case PivotDateGrouping { Unit: not PivotDateUnits.Years } g:
                {
                    // hours, minutes and seconds count from 0, the list has "before the start" in front
                    var at = (int)Math.Clamp(v.Number, -1, items.Count) + (g.Unit is PivotDateUnits.Hours or PivotDateUnits.Minutes or PivotDateUnits.Seconds ? 1 : 0);
                    return at >= 0 && at < items.Count ? at : -1;
                }
                case PivotNumberGrouping g:
                {
                    // only the number a group starts with
                    var at = Math.Round((v.Number - g.Start) / g.Step);
                    return at >= 0 && at < items.Count - 2 && Math.Abs(g.Start + at * g.Step - v.Number) < 1e-9 * Math.Max(1, Math.Abs(v.Number)) ? (int)at + 1 : -1;
                }
            }
            for (var i = 0; i < items.Count; i++)
                if (items[i].IsNumeric && items[i].Number == v.Number && !Renamed(i)) return i;
        }
        var text = v.Kind == ValueKind.Text ? v.Text : PivotTexts.Of(PivotValue.Of(v, false), t.Cache.Region);
        for (var i = 0; i < items.Count; i++)
            if (string.Equals(t.ItemText(field, i), text, StringComparison.OrdinalIgnoreCase)) return i;
        for (var i = 0; i < items.Count; i++)
            if (!Renamed(i) && string.Equals(PivotTexts.Of(items[i], t.Cache.Region), text, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;

        // an item with a name of its own answers to no other
        bool Renamed(int i) => t.Fields[field].IndexOf(i) is >= 0 and var at && t.Fields[field].Items[at].Caption is not null;
    }

    /// <summary>An item as Excel writes it into the function: numbers, DATE(…), numbers of groups, texts.</summary>
    public static string Literal(PivotTable t, int field, int item)
    {
        var v = t.Cache.Items(field)[item];
        var own = t.Fields[field].IndexOf(item) is >= 0 and var i && t.Fields[field].Items[i].Caption is not null;
        if (!own && item > 0 && item < t.Cache.Items(field).Count - 1)
            switch (t.Cache.Fields[field].Group)
            {
                case PivotDateGrouping { Unit: PivotDateUnits.Years }: return v.Text;
                case PivotDateGrouping { Unit: PivotDateUnits.Hours or PivotDateUnits.Minutes or PivotDateUnits.Seconds }: return (item - 1).ToString(CultureInfo.InvariantCulture);
                case PivotDateGrouping: return item.ToString(CultureInfo.InvariantCulture);
                case PivotNumberGrouping g: return (g.Start + (item - 1) * g.Step).ToString("R", CultureInfo.InvariantCulture);
            }
        if (!own && v.Kind == PivotValueKind.Number) return v.Number.ToString("R", CultureInfo.InvariantCulture);
        if (!own && v.Kind == PivotValueKind.Date && SheetDates.FromSerial(v.Number, t.Cache.Region.Date1904) is { } d)
            return $"DATE({d.Year},{d.Month},{d.Day})" + (d.TimeOfDay == default ? "" : $"+TIME({d.Hour},{d.Minute},{d.Second})");
        return v.Kind == PivotValueKind.Blank && !own ? "" : "\"" + t.ItemText(field, item).Replace("\"", "\"\"") + "\"";
    }
}
