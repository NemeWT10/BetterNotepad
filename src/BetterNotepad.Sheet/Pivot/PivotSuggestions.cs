namespace BetterNotepad.Sheet.Pivots;

/// <summary>First layouts for a source: names on the rows, numbers summed up, dates by time.</summary>
internal static class PivotSuggestions
{
    public static List<PivotSuggestion> For(PivotCache c)
    {
        var list = new List<PivotSuggestion>();
        var t = PivotTable.Empty("", c, 0);
        var numbers = new List<int>();
        var names = new List<(int Field, int Items)>();
        for (var i = 0; i < c.Fields.Count; i++)
        {
            var items = c.Items(i).Count;
            // a column where nearly every row is different (a number of an order) says nothing as a sum, nor as a label
            if (c.HasOnlyNumbers(i))
            {
                if (!(items == c.RecordCount && c.RecordCount > 10 && IsCounter(c, i))) numbers.Add(i);
            }
            else if (!c.HasOnlyDates(i) && items is > 1 and <= 200 && (items < c.RecordCount || c.RecordCount <= 10)) names.Add((i, items));
        }
        if (names.Count == 0) return list;
        // sums of money are what people look for first, then numbers written with decimals, then pieces
        numbers = [.. numbers.OrderBy(n => Weight(c.Fields[n].NumberFormat))];
        // few items read well as columns, more as rows
        var rows = names.OrderBy(n => n.Items is >= 3 and <= 30 ? 0 : 1).ThenBy(n => n.Field).Select(n => n.Field).Take(3).ToArray();
        foreach (var r in rows)
        {
            if (r == rows[1 % rows.Length] && list.Count > 0) Cross(); // a table with columns comes right after the first list
            if (numbers.Count == 0) Suggest(x => x.Place(r, PivotAxis.Row).AddValue(r, function: PivotFunction.Count), c.Words.ValueName(PivotFunction.Count, t.NameOf(r)), r);
            foreach (var n in numbers.Take(2)) Suggest(x => x.Place(r, PivotAxis.Row).AddValue(n), c.Words.ValueName(PivotFunction.Sum, t.NameOf(n)), r);
        }
        return list;

        void Cross()
        {
            if (names.Where(n => n.Field != rows[0] && n.Items <= 12 && !Belongs(c, n.Field, rows[0]) && !Belongs(c, rows[0], n.Field)).Select(n => (int?)n.Field).FirstOrDefault() is { } column && numbers.Count > 0)
                Suggest(x => x.Place(rows[0], PivotAxis.Row).Place(column, PivotAxis.Column).AddValue(numbers[0]), c.Words.ValueName(PivotFunction.Sum, t.NameOf(numbers[0])), rows[0], column);
        }

        void Suggest(Func<PivotTable, PivotTable> arrange, string what, params int[] by) => list.Add(new PivotSuggestion($"{what}: {string.Join(" × ", by.Select(t.NameOf))}", arrange));
    }

    /// <summary>Every item of a field comes with only one of the other (a city and its region): crossed, such fields give an almost empty table.</summary>
    private static bool Belongs(PivotCache c, int field, int to)
    {
        int[] items = c.ItemsOfRecords(field), others = c.ItemsOfRecords(to);
        var with = new Dictionary<int, int>();
        for (var i = 0; i < items.Length; i++)
            if (!with.TryAdd(items[i], others[i]) && with[items[i]] != others[i]) return false;
        return true;
    }

    private static int Weight(string format) => NumberFormats.Get(format).Category is FormatCategory.Currency or FormatCategory.Accounting || format.Contains('"') ? 0 : format.Contains(".0", StringComparison.Ordinal) && !format.Contains('%') ? 1 : 2;

    /// <summary>1, 2, 3…: numbers rows, nothing to add up.</summary>
    private static bool IsCounter(PivotCache c, int field)
    {
        var column = c.Records!.Columns[c.Fields[field].Column];
        for (var i = 1; i < Math.Min(50, c.RecordCount); i++)
            if (column[i].Number != column[i - 1].Number + 1) return false;
        return true;
    }
}
