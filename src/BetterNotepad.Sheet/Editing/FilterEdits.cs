using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>A different value of a filtered column for the list behind the arrow.</summary>
public sealed record FilterValue(string Text, CellValue Value, bool IsDate, int Count);

/// <summary>Automatic filters of sheets and tables.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// Switches the arrows on over a range (one cell: the block around it) or off. Inside a table its own filter is meant. Switching off
    /// shows all rows again.
    /// </summary>
    public void ToggleFilter(Worksheet s, CellRange range) => Edit("Edit.Filter", s, () =>
    {
        if (_guarded == s) throw new SheetEditException(EditError.Protected); // choosing in a filter that is there may be allowed, making one not
        if (s.TableAt(range.Top, range.Left) is { } t)
        {
            if (t.Filter is { } old)
            {
                ShowFiltered(s, t.Body);
                ReplaceTable(s, t, t with { Filter = null });
                _ = old;
            }
            else if (!t.HasHeader) SetHeaderRow(s, t, true); // the buttons need a place; the filter comes with it
            else ReplaceTable(s, t, t with { Filter = new AutoFilter(t.Range with { Bottom = t.Body.Bottom }) });
            return;
        }
        if (s.Filter is { } f)
        {
            ShowFiltered(s, f.Range);
            SetFilterAndName(s, null);
            return;
        }
        if (range.IsSingle) range = CurrentRegion(s, range.Top, range.Left);
        range = Limit(s, range);
        if (s.UsedRange is null) throw new SheetEditException(EditError.NothingToDo);
        foreach (var x in s.Tables)
            if (x.Range.Intersects(range)) throw new SheetEditException(EditError.Table); // a table filters itself
        SetFilterAndName(s, new AutoFilter(range));
    });

    /// <summary>A table that came over the range of the sheet's filter (moved, grown) ends that filter: Excel does not take both.</summary>
    private void EndCoveredFilters(Editing.UndoStep step)
    {
        foreach (var s in step.Changes.Where(c => (c.Kind & (ChangeKind.Tables | ChangeKind.Structure | ChangeKind.Filter)) != 0 && c.Sheet is { Index: >= 0 }).Select(c => c.Sheet!).Distinct().ToArray())
            if (s.Filter is { } f && s.Tables.IndexOf(t => t.Range.Intersects(f.Range)) >= 0)
            {
                ShowFiltered(s, f.Range);
                SetFilterAndName(s, null);
            }
    }

    /// <summary>Excel keeps the range of a sheet's filter also as a hidden name.</summary>
    private void SetFilterAndName(Worksheet s, AutoFilter? f)
    {
        SetFilter(s, f);
        var names = _book.Names.Where(n => !(n.Sheet == s && string.Equals(n.Name, DefinedName.FilterDatabase, StringComparison.OrdinalIgnoreCase)));
        SetNames(f is null ? names : names.Add(new DefinedName(DefinedName.FilterDatabase, SheetRef(s, f.Range), s) { Hidden = true }));
    }

    /// <summary>"'My sheet'!$A$1:$B$5".</summary>
    public static string SheetRef(Worksheet s, CellRange r)
    {
        var kind = r.Top == 0 && r.Bottom == CellRef.MaxRows - 1 ? Formulas.RefKind.Columns : r.Left == 0 && r.Right == CellRef.MaxColumns - 1 ? Formulas.RefKind.Rows : r.IsSingle ? Formulas.RefKind.Cell : Formulas.RefKind.Range;
        return Formulas.ReferenceText.Write(new Formulas.RefInfo(null, s.Name, null, kind, new Formulas.RefPart(r.Top, r.Left, true, true), new Formulas.RefPart(r.Bottom, r.Right, true, true)));
    }

    /// <summary>What a column of a filter lets through (null = everything); the column counts from the left edge of the filter.</summary>
    public void SetFilterCriteria(Worksheet s, SheetTable? table, int column, FilterCriteria? criteria) => Edit("Edit.Filter", s, () =>
    {
        if ((table is null ? s.Filter : table.Filter) is not { } f) throw new SheetEditException(EditError.NothingToDo);
        var at = f.Columns.IndexOf(c => c.Column == column);
        var columns = f.Columns;
        if (criteria is null) columns = at < 0 ? columns : columns[at].HideButton ? columns.SetAt(at, columns[at] with { Criteria = null }) : columns.RemoveAt(at);
        else if (at >= 0) columns = columns.SetAt(at, columns[at] with { Criteria = criteria });
        else columns = Seq<FilterColumn>.Of(((IEnumerable<FilterColumn>)columns.Add(new FilterColumn(column, criteria))).OrderBy(c => c.Column));
        var next = f with { Columns = columns };
        if (table is null) SetFilter(s, next);
        else ReplaceTable(s, table, table with { Filter = next });
        ApplyFilter(s, next, table?.Body ?? next.Range with { Top = next.Range.Top + 1 });
    });

    /// <summary>All rows again; the arrows stay.</summary>
    public void ClearFilter(Worksheet s, SheetTable? table = null) => Edit("Edit.ClearFilter", s, () =>
    {
        if ((table is null ? s.Filter : table.Filter) is not { } f) return;
        var next = f with { Columns = f.Columns.Where(c => c.HideButton).Map(c => c with { Criteria = null }) };
        if (table is null) SetFilter(s, next);
        else ReplaceTable(s, table, table with { Filter = next });
        ShowFiltered(s, table?.Body ?? f.Range);
    });

    /// <summary>Applies the filters again after values changed.</summary>
    public void ReapplyFilter(Worksheet s, SheetTable? table = null) => Edit("Edit.Filter", s, () =>
    {
        if ((table is null ? s.Filter : table.Filter) is { } f) ApplyFilter(s, f, table?.Body ?? f.Range with { Top = f.Range.Top + 1 });
    });

    /// <summary>
    /// The parts of a range a filter does not hide: what is done to filtered cells is meant for those that are seen. Rows hidden by hand
    /// count as seen, as in Excel.
    /// </summary>
    public static IReadOnlyList<CellRange> Shown(Worksheet s, CellRange r)
    {
        if (s.Filter?.IsActive != true && s.Tables.IndexOf(t => t.Filter?.IsActive == true) < 0) return [r];
        List<CellRange> parts = [];
        var top = r.Top;
        for (var row = s.Store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = s.Store.NextRow(row + 1))
        {
            if (!s.Store.Properties(row).Has(RowFlags.Filtered)) continue;
            if (row > top) parts.Add(r with { Top = top, Bottom = row - 1 });
            top = row + 1;
        }
        if (top <= r.Bottom) parts.Add(top == r.Top ? r : r with { Top = top });
        return parts;
    }

    private void ShowFiltered(Worksheet s, CellRange r)
    {
        for (var row = s.Store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = s.Store.NextRow(row + 1))
            if (s.Store.Properties(row).Has(RowFlags.Filtered)) SetRow(s, row, (ref RowData x) => x.Flags &= ~(RowFlags.Hidden | RowFlags.Filtered));
        VisibilityChanged();
    }

    private void ApplyFilter(Worksheet s, AutoFilter f, CellRange body)
    {
        var tests = new List<Func<int, bool>>();
        foreach (var c in f.Columns)
            if (c.Criteria is { } criteria) tests.Add(Test(s, criteria, body, f.Range.Left + c.Column));
        for (var row = body.Top; row <= body.Bottom; row++)
        {
            var show = tests.TrueForAll(t => t(row));
            var p = s.Store.Properties(row);
            if (show ? p.Has(RowFlags.Filtered) : !(p.Has(RowFlags.Filtered) && p.Has(RowFlags.Hidden)))
                SetRow(s, row, (ref RowData x) => x.Flags = show ? x.Flags & ~(RowFlags.Hidden | RowFlags.Filtered) : x.Flags | RowFlags.Hidden | RowFlags.Filtered);
        }
        VisibilityChanged();
    }

    /// <summary>SUBTOTAL and AGGREGATE see only the rows shown: wherever they stand, they are computed again.</summary>
    private void VisibilityChanged()
    {
        foreach (var s in _book.Sheets) FindFeeling(s, visibility: true);
    }

    /// <summary>The different values of a column in the rows the other columns' filters let through, in sort order; empty cells as "". Dates count by their day, whatever of it is shown.</summary>
    public IReadOnlyList<FilterValue> FilterValues(Worksheet s, SheetTable? table, int column)
    {
        if ((table is null ? s.Filter : table.Filter) is not { } f) return [];
        var body = table?.Body ?? f.Range with { Top = f.Range.Top + 1 };
        var others = new List<Func<int, bool>>();
        foreach (var c in f.Columns)
            if (c.Column != column && c.Criteria is { } criteria) others.Add(Test(s, criteria, body, f.Range.Left + c.Column));
        var found = new Dictionary<string, FilterValue>(StringComparer.CurrentCultureIgnoreCase);
        for (var row = body.Top; row <= body.Bottom; row++)
        {
            if (!others.TrueForAll(t => t(row))) continue;
            var text = Shown(s, row, f.Range.Left + column);
            var value = s.Value(row, f.Range.Left + column);
            var date = text.Length > 0 && value.Kind == ValueKind.Number && _book.Styles.FormatOf(s.StyleId(row, f.Range.Left + column)) is { IsDate: true, Category: FormatCategory.Date };
            var key = date ? "\u0001" + Math.Floor(value.Number).ToString(CultureInfo.InvariantCulture) : text;
            if (found.TryGetValue(key, out var v)) found[key] = v with { Count = v.Count + 1 };
            else found[key] = new FilterValue(text, value, date, 1);
        }
        var culture = CultureInfo.GetCultureInfo(_book.Culture.Name).CompareInfo;
        return [.. found.Values.OrderBy(v => v.Value.Kind switch { ValueKind.Number => 0, ValueKind.Text => 1, ValueKind.Bool => 2, ValueKind.Error => 3, _ => 9 })
            .ThenBy(v => v.Value.Kind == ValueKind.Number ? v.Value.Number : 0).ThenBy(v => v.Text, Comparer<string>.Create((a, b) => culture.Compare(a, b, CompareOptions.IgnoreCase)))];
    }

    private static string Shown(Worksheet s, int row, int column) => s.Text(row, column).Text.Trim();

    private Func<int, bool> Test(Worksheet s, FilterCriteria criteria, CellRange body, int column)
    {
        switch (criteria)
        {
            case ValueFilter v:
                var set = new HashSet<string>(((IEnumerable<string>)v.Values).Select(Plain), StringComparer.CurrentCultureIgnoreCase);
                return row =>
                {
                    var text = Plain(Shown(s, row, column));
                    if (text.Length == 0) return v.Blanks;
                    return set.Contains(text) || (v.Dates.Count > 0 && s.Value(row, column) is { Kind: ValueKind.Number } n && SheetDates.FromSerial(n.Number, _book.Date1904) is { } d && v.Dates.IndexOf(g => In(g, d)) >= 0);
                };
            case CustomFilter c:
                var first = Compare(s, column, c.Op1, c.Value1);
                if (c.Op2 is not { } op2) return first;
                var second = Compare(s, column, op2, c.Value2 ?? "");
                return c.And ? row => first(row) && second(row) : row => first(row) || second(row);
            case Top10Filter t:
                var numbers = Numbers(s, body, column);
                numbers.Sort();
                if (!t.Bottom) numbers.Reverse();
                var n = Math.Clamp((int)(t.Percent ? Math.Floor(numbers.Count * t.Count / 100) : t.Count), 1, Math.Max(1, numbers.Count));
                if (numbers.Count == 0) return _ => false;
                var border = numbers[n - 1];
                return row => s.Value(row, column) is { Kind: ValueKind.Number } x && (t.Bottom ? x.Number <= border : x.Number >= border);
            case DynamicFilter d: return Dynamic(s, d, body, column);
            case ColorFilter c:
                var wanted = _book.Palette.Resolve(c.Color);
                return row =>
                {
                    var look = _book.Look(s, row, column);
                    return (c.Font ? _book.Palette.Resolve(look.Font.Color) ?? (c.Color.IsSet ? null : wanted) : FillColor(look.Fill)) == wanted;
                };
            case IconFilter i:
                return row => _book.IconOf(s, row, column) is var icon && (i.Index is null ? icon is null : icon is { } x && x.Index == i.Index && string.Equals(x.Set, i.Set, StringComparison.OrdinalIgnoreCase));
            default: return _ => true;
        }

        static string Plain(string t) => t.Replace('\u00A0', ' ').Trim();
    }

    private Rgba? FillColor(CellFill f) => f.Pattern == FillPattern.Solid ? _book.Palette.Resolve(f.Foreground) : null;

    private static bool In(DateGroup g, DateTime d) => d.Year == g.Year && g.Grouping switch
    {
        "year" => true, "month" => d.Month == g.Month, "day" => d.Month == g.Month && d.Day == g.Day, "hour" => d.Month == g.Month && d.Day == g.Day && d.Hour == g.Hour,
        "minute" => d.Month == g.Month && d.Day == g.Day && d.Hour == g.Hour && d.Minute == g.Minute, _ => d.Month == g.Month && d.Day == g.Day && d.Hour == g.Hour && d.Minute == g.Minute && d.Second == g.Second,
    };

    private static List<double> Numbers(Worksheet s, CellRange body, int column)
    {
        var list = new List<double>();
        for (var row = body.Top; row <= body.Bottom; row++)
            if (s.Value(row, column) is { Kind: ValueKind.Number } n) list.Add(n.Number);
        return list;
    }

    private Func<int, bool> Compare(Worksheet s, int column, CompareOp op, string value)
    {
        var numeric = double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number);
        if (op is CompareOp.Equal or CompareOp.NotEqual)
        {
            var pattern = Wildcards(value);
            bool Is(int row)
            {
                var v = s.Value(row, column);
                if (value.Length == 0) return v.IsEmpty || (v.Kind == ValueKind.Text && v.Text.Length == 0);
                if (numeric && v.Kind == ValueKind.Number) return v.Number == number;
                return pattern.IsMatch(Shown(s, row, column));
            }
            return op == CompareOp.Equal ? Is : row => !Is(row);
        }
        var culture = CultureInfo.GetCultureInfo(_book.Culture.Name).CompareInfo;
        return row =>
        {
            var v = s.Value(row, column);
            int c;
            if (numeric)
            {
                if (v.Kind != ValueKind.Number) return false;
                c = v.Number.CompareTo(number);
            }
            else if (v.Kind == ValueKind.Text) c = culture.Compare(v.Text, value, CompareOptions.IgnoreCase);
            else return false;
            return op switch { CompareOp.Greater => c > 0, CompareOp.GreaterOrEqual => c >= 0, CompareOp.Less => c < 0, _ => c <= 0 };
        };
    }

    /// <summary>Excel's * and ? (with ~ before a real one) over the whole text.</summary>
    internal static Regex Wildcards(string pattern)
    {
        var sb = new System.Text.StringBuilder("^");
        for (var i = 0; i < pattern.Length; i++)
        {
            if (pattern[i] == '~' && i + 1 < pattern.Length && pattern[i + 1] is '*' or '?' or '~') sb.Append(Regex.Escape(pattern[++i].ToString()));
            else sb.Append(pattern[i] switch { '*' => ".*", '?' => ".", var c => Regex.Escape(c.ToString()) });
        }
        return new Regex(sb.Append('$').ToString(), RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    }

    private Func<int, bool> Dynamic(Worksheet s, DynamicFilter d, CellRange body, int column)
    {
        if (d.Type is "aboveAverage" or "belowAverage")
        {
            var numbers = Numbers(s, body, column);
            var average = numbers.Count == 0 ? 0 : numbers.Average();
            return row => s.Value(row, column) is { Kind: ValueKind.Number } n && (d.Type[0] == 'a' ? n.Number > average : n.Number < average);
        }
        if (d.Type is ['M', .. var m] && int.TryParse(m, out var month)) return On(t => t.Month == month);
        if (d.Type is ['Q', .. var q] && int.TryParse(q, out var quarter)) return On(t => (t.Month + 2) / 3 == quarter);
        if (Period(d.Type, DateTime.Today) is not { } p) return _ => true;
        return On(t => t >= p.From && t < p.To);

        Func<int, bool> On(Func<DateTime, bool> test) => row => s.Value(row, column) is { Kind: ValueKind.Number } n && SheetDates.FromSerial(n.Number, _book.Date1904) is { } t && test(t);
    }

    /// <summary>"today", "lastWeek", "yearToDate"…: from its first day to before the day after; weeks begin on Sunday, as in Excel.</summary>
    internal static (DateTime From, DateTime To)? Period(string type, DateTime today)
    {
        var week = today.AddDays(-(int)today.DayOfWeek);
        var month = new DateTime(today.Year, today.Month, 1);
        var quarter = new DateTime(today.Year, (today.Month - 1) / 3 * 3 + 1, 1);
        var year = new DateTime(today.Year, 1, 1);
        return type switch
        {
            "today" => (today, today.AddDays(1)), "yesterday" => (today.AddDays(-1), today), "tomorrow" => (today.AddDays(1), today.AddDays(2)), "last7Days" => (today.AddDays(-6), today.AddDays(1)),
            "thisWeek" => (week, week.AddDays(7)), "lastWeek" => (week.AddDays(-7), week), "nextWeek" => (week.AddDays(7), week.AddDays(14)),
            "thisMonth" => (month, month.AddMonths(1)), "lastMonth" => (month.AddMonths(-1), month), "nextMonth" => (month.AddMonths(1), month.AddMonths(2)),
            "thisQuarter" => (quarter, quarter.AddMonths(3)), "lastQuarter" => (quarter.AddMonths(-3), quarter), "nextQuarter" => (quarter.AddMonths(3), quarter.AddMonths(6)),
            "thisYear" => (year, year.AddYears(1)), "lastYear" => (year.AddYears(-1), year), "nextYear" => (year.AddYears(1), year.AddYears(2)), "yearToDate" => (year, today.AddDays(1)), _ => null,
        };
    }
}
