namespace BetterNotepad.Sheet.Pivots;

/// <summary>What the filters of a pivot table let through.</summary>
internal static class PivotFilters
{
    /// <summary>Which items of a field are let through by check marks, page filters, label and date filters; null = all.</summary>
    public static bool[]? Shown(PivotTable t, int field, DateTime today)
    {
        var f = t.Fields[field];
        bool[]? shown = null;
        if (f.Axis == PivotAxis.Page && t.PageFields.IndexOf(p => p.Field == field) is >= 0 and var at && t.PageFields[at].Item >= 0)
        {
            shown = new bool[t.Cache.Items(field).Count];
            if (t.PageFields[at].Item < shown.Length) shown[t.PageFields[at].Item] = true;
        }
        // a calculated item may need the hidden ones: they are taken out after it is computed
        if (f.HasHidden && !PivotCalculated.IsOn(t, field) && (t.KeepsItems(field) || f.Axis is PivotAxis.Row or PivotAxis.Column || (f.Axis == PivotAxis.Page && f.SeveralPageItems)))
        {
            shown ??= All();
            foreach (var i in f.Items)
                if (i.Hidden) shown[i.Item] = false;
        }
        foreach (var filter in t.Filters)
        {
            if (filter.Field != field || filter.IsValue || (f.Axis == PivotAxis.None && filter.Timeline is null)) continue; // only that of a timeline works on a field that is not placed
            shown ??= All();
            foreach (var i in f.Items)
                if (shown[i.Item]) shown[i.Item] = filter.IsDate ? DateMatches(t, field, i.Item, filter, today) : LabelMatches(t, field, i.Item, filter);
        }
        return shown;

        bool[] All()
        {
            var all = new bool[t.Cache.Items(field).Count];
            Array.Fill(all, true);
            return all;
        }
    }

    /// <summary>Which items of a field have records under all other filters of some tables: the others are pale in a slicer.</summary>
    public static bool[] WithData(IReadOnlyList<PivotTable> tables, int field)
    {
        var c = tables[0].Cache;
        var result = new bool[c.Items(field).Count];
        var items = c.ItemsOfRecords(field);
        foreach (var t in tables)
        {
            var others = Enumerable.Range(0, t.Fields.Count).Where(f => f != field).Select(f => (Field: f, Shown: Shown(t, f, DateTime.Today))).Where(x => x.Shown is not null).Select(x => (Items: c.ItemsOfRecords(x.Field), Shown: x.Shown!)).ToArray();
            for (var i = 0; i < items.Length; i++)
            {
                if ((uint)items[i] >= (uint)result.Length || result[items[i]]) continue;
                var pass = true;
                foreach (var (of, shown) in others) pass &= (uint)of[i] < (uint)shown.Length && shown[of[i]];
                if (pass) result[items[i]] = true;
            }
        }
        return result;
    }

    // ───────────── labels ─────────────

    private static bool LabelMatches(PivotTable t, int field, int item, PivotFilter f)
    {
        var text = t.ItemText(field, item);
        var v = t.Cache.Items(field)[item];
        switch (f.Kind)
        {
            case PivotFilterKind.CaptionEqual: return Like(text, f.Value1);
            case PivotFilterKind.CaptionNotEqual: return !Like(text, f.Value1);
            case PivotFilterKind.CaptionBeginsWith: return Like(text, f.Value1 + "*");
            case PivotFilterKind.CaptionNotBeginsWith: return !Like(text, f.Value1 + "*");
            case PivotFilterKind.CaptionEndsWith: return Like(text, "*" + f.Value1);
            case PivotFilterKind.CaptionNotEndsWith: return !Like(text, "*" + f.Value1);
            case PivotFilterKind.CaptionContains: return Like(text, "*" + f.Value1 + "*");
            case PivotFilterKind.CaptionNotContains: return !Like(text, "*" + f.Value1 + "*");
            case PivotFilterKind.CaptionGreaterThan: return Compared(f.Value1) > 0;
            case PivotFilterKind.CaptionGreaterThanOrEqual: return Compared(f.Value1) >= 0;
            case PivotFilterKind.CaptionLessThan: return Compared(f.Value1) < 0;
            case PivotFilterKind.CaptionLessThanOrEqual: return Compared(f.Value1) <= 0;
            case PivotFilterKind.CaptionBetween: return Compared(f.Value1) >= 0 && Compared(f.Value2) <= 0;
            case PivotFilterKind.CaptionNotBetween: return Compared(f.Value1) < 0 || Compared(f.Value2) > 0;
            default: return true;
        }

        int Compared(string? with) => v.IsNumeric && Number(with) is { } n ? v.Number.CompareTo(n) : Formulas.Values.CompareText(text, with ?? "");
    }

    private static double? Number(string? s) => double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var n) && double.IsFinite(n) ? n : null;

    /// <summary>With * and ?; ~ takes their meaning away.</summary>
    internal static bool Like(string text, string pattern)
    {
        int t = 0, p = 0, star = -1, from = 0;
        while (t < text.Length)
        {
            if (p < pattern.Length && pattern[p] == '*')
            {
                star = p++;
                from = t;
                continue;
            }
            var escaped = p + 1 < pattern.Length && pattern[p] == '~' && pattern[p + 1] is '*' or '?' or '~';
            if (p < pattern.Length && (escaped ? Same(text[t], pattern[p + 1]) : pattern[p] == '?' || Same(text[t], pattern[p])))
            {
                t++;
                p += escaped ? 2 : 1;
                continue;
            }
            if (star < 0) return false;
            p = star + 1;
            t = ++from;
        }
        while (p < pattern.Length && pattern[p] == '*') p++;
        return p == pattern.Length;

        static bool Same(char a, char b) => a == b || char.ToUpperInvariant(a) == char.ToUpperInvariant(b);
    }

    // ───────────── dates ─────────────

    private static bool DateMatches(PivotTable t, int field, int item, PivotFilter f, DateTime today)
    {
        var v = t.Cache.Items(field)[item];
        if (!v.IsNumeric) return f.Kind is PivotFilterKind.DateNotEqual;
        // times of a day belong to the day
        var day = Math.Floor(v.Number);
        double a = Math.Floor(Number(f.Value1) ?? 0), b = Math.Floor(Number(f.Value2) ?? 0);
        switch (f.Kind)
        {
            case PivotFilterKind.DateEqual: return day == a;
            case PivotFilterKind.DateNotEqual: return day != a;
            case PivotFilterKind.DateOlderThan: return day < a;
            case PivotFilterKind.DateOlderThanOrEqual: return day <= a;
            case PivotFilterKind.DateNewerThan: return day > a;
            case PivotFilterKind.DateNewerThanOrEqual: return day >= a;
            case PivotFilterKind.DateBetween: return day >= a && day <= b;
            case PivotFilterKind.DateNotBetween: return day < a || day > b;
        }
        if (SheetDates.FromSerial(day, t.Cache.Region.Date1904) is not { } date) return false;
        if (f.Kind is >= PivotFilterKind.Q1 and <= PivotFilterKind.Q4) return (date.Month - 1) / 3 == f.Kind - PivotFilterKind.Q1;
        if (f.Kind >= PivotFilterKind.M1) return date.Month - 1 == f.Kind - PivotFilterKind.M1;
        var (from, to) = Period(f.Kind, today.Date);
        return date >= from && date < to;
    }

    /// <summary>The days a moving filter means; the second one is no longer in it. Weeks begin on Sunday whatever the region says, as in Excel.</summary>
    internal static (DateTime From, DateTime To) Period(PivotFilterKind kind, DateTime today)
    {
        DateTime week = today.AddDays(-(int)today.DayOfWeek), month = new(today.Year, today.Month, 1), quarter = new(today.Year, (today.Month - 1) / 3 * 3 + 1, 1), year = new(today.Year, 1, 1);
        return kind switch
        {
            PivotFilterKind.Tomorrow => (today.AddDays(1), today.AddDays(2)), PivotFilterKind.Today => (today, today.AddDays(1)), PivotFilterKind.Yesterday => (today.AddDays(-1), today),
            PivotFilterKind.NextWeek => (week.AddDays(7), week.AddDays(14)), PivotFilterKind.ThisWeek => (week, week.AddDays(7)), PivotFilterKind.LastWeek => (week.AddDays(-7), week),
            PivotFilterKind.NextMonth => (month.AddMonths(1), month.AddMonths(2)), PivotFilterKind.ThisMonth => (month, month.AddMonths(1)), PivotFilterKind.LastMonth => (month.AddMonths(-1), month),
            PivotFilterKind.NextQuarter => (quarter.AddMonths(3), quarter.AddMonths(6)), PivotFilterKind.ThisQuarter => (quarter, quarter.AddMonths(3)), PivotFilterKind.LastQuarter => (quarter.AddMonths(-3), quarter),
            PivotFilterKind.NextYear => (year.AddYears(1), year.AddYears(2)), PivotFilterKind.ThisYear => (year, year.AddYears(1)), PivotFilterKind.LastYear => (year.AddYears(-1), year), _ => (year, today.AddDays(1)),
        };
    }

    // ───────────── values ─────────────

    /// <summary>Value and top filters: items are compared inside their group by their totals. Outer fields come first, and what they take away counts no more for the inner ones.</summary>
    public static void ByValue(PivotTable t, PivotCube cube)
    {
        if (t.Filters.IndexOf(f => f.IsValue) < 0) return;
        foreach (var (tree, fields, isRow) in ((PivotTree, int[], bool)[])[(cube.Rows, cube.RowFields, true), (cube.Columns, cube.ColumnFields, false)])
            for (var level = 0; level < fields.Length; level++)
                foreach (var f in t.Filters)
                {
                    if (f.Field != fields[level] || !f.IsValue || (uint)f.ValueField >= (uint)t.ValueFields.Count) continue;
                    var gone = new HashSet<int>();
                    for (var n = 0; n < tree.Count; n++)
                        if (tree.Level(n) == level - 1 && tree.Children(n) is { Count: > 0 } items)
                        {
                            var values = items.Select(i => (Node: i, Value: isRow ? cube.Value(i, 0, f.ValueField) : cube.Value(0, i, f.ValueField))).Select(x => (x.Node, Number: x.Value.Kind == ValueKind.Number ? x.Value.Number : x.Value.IsError ? double.PositiveInfinity : double.NaN)).ToArray();
                            // among the first and last ones an item without a sum counts as 0; one with an error does not count, unless all have one
                            var sums = f.IsTop ? values.Where(x => !double.IsPositiveInfinity(x.Number)).Select(x => (x.Node, double.IsNaN(x.Number) ? 0.0 : x.Number)).ToArray() : [];
                            var kept = !f.IsTop ? [.. values.Where(x => double.IsFinite(x.Number) && Matches(x.Number, f)).Select(x => x.Node)] : sums.Length > 0 ? Top(sums, f) : values.Select(x => x.Node).ToHashSet();
                            gone.UnionWith(items.Where(i => !kept.Contains(i)));
                        }
                    cube.Remove(tree, gone);
                }
    }

    private static bool Matches(double v, PivotFilter f)
    {
        double a = Number(f.Value1) ?? 0, b = Number(f.Value2) ?? 0;
        return f.Kind switch
        {
            PivotFilterKind.ValueEqual => v == a, PivotFilterKind.ValueNotEqual => v != a, PivotFilterKind.ValueGreaterThan => v > a, PivotFilterKind.ValueGreaterThanOrEqual => v >= a, PivotFilterKind.ValueLessThan => v < a, PivotFilterKind.ValueLessThanOrEqual => v <= a,
            PivotFilterKind.ValueBetween => v >= a && v <= b, PivotFilterKind.ValueNotBetween => v < a || v > b, _ => true,
        };
    }

    private static HashSet<int> Top((int Node, double Number)[] items, PivotFilter f)
    {
        var ordered = (f.Bottom ? items.Where(i => !double.IsNaN(i.Number)).OrderBy(i => i.Number) : items.Where(i => !double.IsNaN(i.Number)).OrderByDescending(i => i.Number)).ToArray();
        var limit = Number(f.Value1) ?? 10;
        if (f.Kind == PivotFilterKind.Count)
        {
            var n = (int)Math.Clamp(limit, 1, int.MaxValue);
            // equal ones at the border all stay
            return ordered.Length <= n ? [.. ordered.Select(i => i.Node)] : [.. ordered.Where(i => f.Bottom ? i.Number <= ordered[n - 1].Number : i.Number >= ordered[n - 1].Number).Select(i => i.Node)];
        }
        // as many as it takes to reach the sum
        var wanted = f.Kind == PivotFilterKind.Percent ? ordered.Sum(i => i.Number) * limit / 100 : limit;
        var kept = new HashSet<int>();
        var sum = 0.0;
        foreach (var i in ordered)
        {
            if (sum >= wanted) break;
            kept.Add(i.Node);
            sum += i.Number;
        }
        return kept;
    }
}
