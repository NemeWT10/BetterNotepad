using System.Globalization;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Items made of items: numbers in steps, dates by units, groups by hand.</summary>
internal static class PivotGroups
{
    // ───────────── which group a value belongs to ─────────────

    /// <summary>For every record the group it is in.</summary>
    public static int[] ItemsOfRecords(PivotCache c, int field)
    {
        var f = c.Fields[field];
        var g = f.Group!;
        var records = c.Records!;
        // groups of columns read the values, groups of groups the groups
        var ofItself = g.Base == field;
        var items = ofItself || c.Fields[g.Base].Group is null ? Raw(c, g.Base) : c.Items(g.Base);
        var index = ofItself || c.Fields[g.Base].Group is null ? RawIndex(c, g.Base) : c.ItemsOfRecords(g.Base);
        var map = new int[items.Count];
        for (var i = 0; i < map.Length; i++) map[i] = Math.Clamp(Of(g, items[i], i, f.Groups.Count, c.Region.Date1904), 0, Math.Max(0, f.Groups.Count - 1));
        var result = new int[records.Count];
        for (var i = 0; i < result.Length; i++) result[i] = (uint)index[i] < (uint)map.Length ? map[index[i]] : 0;
        return result;
    }

    private static IReadOnlyList<PivotValue> Raw(PivotCache c, int field)
    {
        var f = c.Fields[field];
        if (c.Fields[field].Group is null) return c.Items(field);
        if (f.Listed.Count > 0) return f.Listed;
        var column = c.Records!.Columns[f.Column];
        column.Share();
        return column.Items;
    }

    private static int[] RawIndex(PivotCache c, int field)
    {
        var column = c.Records!.Columns[c.Fields[field].Column];
        column.Share();
        return column.Index!;
    }

    private static int Of(PivotGrouping g, in PivotValue v, int item, int groups, bool date1904)
    {
        switch (g)
        {
            case PivotItemGrouping i: return item < i.GroupOf.Count ? i.GroupOf[item] : 0;
            case PivotNumberGrouping n:
                if (!v.IsNumeric) return 0; // blanks are put before the start
                if (v.Number < n.Start) return 0;
                if (v.Number > n.End) return Math.Min(NumberCount(n) + 1, groups - 1);
                return Math.Clamp((int)Math.Floor((v.Number - n.Start) / n.Step + 1e-9) + 1, 1, Math.Max(1, NumberCount(n)));
            case PivotDateGrouping d:
                if (!v.IsNumeric) return 0;
                var last = DateCount(d, date1904) + 1;
                if (v.Number < d.Start - 1e-9) return 0;
                if (v.Number > d.End + 1e-9) return Math.Min(last, groups - 1);
                if (SheetDates.FromSerial(v.Number, date1904) is not { } t) return 0;
                t = t.AddMilliseconds(1); // 02:59:59.9999 is three o'clock
                return d.Unit switch
                {
                    PivotDateUnits.Seconds => t.Second + 1, PivotDateUnits.Minutes => t.Minute + 1, PivotDateUnits.Hours => t.Hour + 1,
                    PivotDateUnits.Days => d.Days > 1 ? (int)Math.Floor((v.Number - Math.Floor(d.Start)) / d.Days + 1e-9) + 1 : DayOfLeapYear(t) + 1,
                    PivotDateUnits.Months => t.Month, PivotDateUnits.Quarters => (t.Month - 1) / 3 + 1, _ => t.Year - (SheetDates.FromSerial(d.Start, date1904)?.Year ?? t.Year) + 1,
                };
            default: return 0;
        }
    }

    private static int DayOfLeapYear(DateTime t) => new DateTime(2000, t.Month, t.Day).DayOfYear - 1;

    private static bool IsWhole(double v) => v == Math.Floor(v);

    /// <summary>With whole limits and steps the groups read 1-5, 6-10; else 0-2.5, 2.5-5.</summary>
    private static bool IsWhole(PivotNumberGrouping n) => IsWhole(n.Start) && IsWhole(n.End) && IsWhole(n.Step);

    private static int NumberCount(PivotNumberGrouping n) => (int)Math.Min(1_000_000, IsWhole(n) ? Math.Floor((n.End - n.Start) / n.Step) + 1 : Math.Max(1, Math.Ceiling((n.End - n.Start) / n.Step - 1e-9)));

    private static int DateCount(PivotDateGrouping d, bool date1904) => d.Unit switch
    {
        PivotDateUnits.Seconds or PivotDateUnits.Minutes => 60, PivotDateUnits.Hours => 24, PivotDateUnits.Days => d.Days > 1 ? (int)Math.Ceiling((d.End - Math.Floor(d.Start)) / d.Days - 1e-9) : 366, PivotDateUnits.Months => 12, PivotDateUnits.Quarters => 4,
        _ => (SheetDates.FromSerial(d.End - 1e-6, date1904)?.Year ?? 0) - (SheetDates.FromSerial(d.Start, date1904)?.Year ?? 0) + 1,
    };

    // ───────────── the names of the groups ─────────────

    /// <summary>Some record has nothing in this field.</summary>
    public static bool HasBlanks(PivotCache c, int field)
    {
        var values = Raw(c, field);
        for (var i = 0; i < values.Count; i++)
            if (values[i].Kind == PivotValueKind.Blank && !(c.Fields[field].Unused is { } u && i < u.Length && u[i])) return true;
        return false;
    }

    /// <summary>The items of a grouping of a field: among numbers the first one also says that blanks are in it.</summary>
    public static Seq<PivotValue> Names(PivotCache c, PivotGrouping g)
    {
        var names = Names(g, c.Region);
        return g is PivotNumberGrouping n && HasBlanks(c, g.Base) ? names.SetAt(0, PivotValue.Of(n.AutoStart ? c.Words.Blank : names[0].Text + c.Words.Or + c.Words.Blank)) : names;
    }

    /// <summary>The items a grouping makes, with the one before the start and the one behind the end.</summary>
    public static Seq<PivotValue> Names(PivotGrouping g, PivotCulture region)
    {
        var c = region.Culture;
        var list = new List<PivotValue>();
        void Add(string s) => list.Add(PivotValue.Of(s));
        string Number(double v) => NumberFormats.Get("General").Format(v, c).Text;
        string Day(double v) => NumberFormats.Get(c.ShortDate).Format(Math.Floor(v), c, region.Date1904).Text;
        switch (g)
        {
            case PivotNumberGrouping n:
                var count = NumberCount(n);
                var whole = IsWhole(n);
                Add("<" + Number(n.Start));
                for (var i = 0; i < count; i++) Add(Number(n.Start + i * n.Step) + "-" + Number(n.Start + (i + 1) * n.Step - (whole ? 1 : 0)));
                Add(">" + Number(n.Start + count * n.Step));
                break;
            case PivotDateGrouping d:
                var dates = DateCount(d, region.Date1904);
                Add("<" + Day(d.Start));
                for (var i = 0; i < dates; i++)
                    Add(d.Unit switch
                    {
                        PivotDateUnits.Seconds or PivotDateUnits.Minutes => ":" + i.ToString("00", CultureInfo.InvariantCulture), PivotDateUnits.Hours => i.ToString("00", CultureInfo.InvariantCulture),
                        PivotDateUnits.Days when d.Days > 1 => Day(d.Start + i * d.Days) + " - " + Day(d.Start + (i + 1) * d.Days - 1),
                        PivotDateUnits.Days => new DateTime(2000, 1, 1).AddDays(i) is var t && true ? t.Day.ToString(CultureInfo.InvariantCulture) + (c.DateSeparator == "." ? "." : "-") + c.Names.ShortMonths[t.Month - 1] : "",
                        PivotDateUnits.Months => c.Names.ShortMonths[i], PivotDateUnits.Quarters => region.Words.Quarter + (i + 1).ToString(CultureInfo.InvariantCulture),
                        _ => ((SheetDates.FromSerial(d.Start, region.Date1904)?.Year ?? 0) + i).ToString(CultureInfo.InvariantCulture),
                    });
                Add(">" + Day(d.End));
                break;
        }
        return Seq<PivotValue>.Of(list);
    }

    // ───────────── limits ─────────────

    /// <summary>The smallest and greatest value of a field that records have; null when it has no numbers, or also has texts.</summary>
    public static (double Min, double Max, bool Dates)? Limits(PivotCache c, int field)
    {
        var values = Raw(c, field);
        var unused = c.Fields[field].Group is null ? c.Fields[field].Unused : null;
        double min = double.MaxValue, max = double.MinValue;
        bool dates = false, numbers = false;
        for (var i = 0; i < values.Count; i++)
        {
            if (unused is not null && i < unused.Length && unused[i]) continue;
            var v = values[i];
            if (v.Kind == PivotValueKind.Blank) continue;
            if (!v.IsNumeric) return null;
            dates |= v.Kind == PivotValueKind.Date;
            numbers |= v.Kind == PivotValueKind.Number;
            (min, max) = (Math.Min(min, v.Number), Math.Max(max, v.Number));
        }
        return max < min || (dates && numbers) ? null : (min, max, dates);
    }

    /// <summary>Where the last day ends: the next midnight, or the time itself.</summary>
    public static double EndOf(double max) => max == Math.Floor(max) ? max + 1 : max;

    /// <summary>A grouping with the limits the data has now, as far as they are to follow it.</summary>
    public static PivotGrouping WithLimits(PivotCache c, PivotGrouping g)
    {
        if (g is PivotItemGrouping || Limits(c, g.Base) is not { } l) return g;
        return g switch
        {
            PivotNumberGrouping n => n with { Start = n.AutoStart ? l.Min : n.Start, End = n.AutoEnd ? l.Max : n.End }, PivotDateGrouping d => d with { Start = d.AutoStart ? l.Min : d.Start, End = d.AutoEnd ? EndOf(l.Max) : d.End }, _ => g,
        };
    }

    /// <summary>After a refresh: limits that follow the data, new items of groups by hand. <paramref name="items"/> takes the new numbers of items by the old number of their field.</summary>
    public static PivotCache Again(PivotCache old, PivotCache cache, int[] map, Dictionary<int, int[]> items)
    {
        for (var was = 0; was < map.Length; was++)
        {
            var at = map[was];
            if (at < 0 || cache.Fields[at] is not { Group: { } g } f) continue;
            if (g is PivotItemGrouping by)
            {
                // an item nobody grouped yet is a group of its own
                var values = by.Base == at || cache.Fields[by.Base].Group is null ? Raw(cache, by.Base) : cache.Items(by.Base);
                if (values.Count <= by.GroupOf.Count) continue;
                var groups = ((IEnumerable<PivotValue>)f.Groups).ToList();
                var of = ((IEnumerable<int>)by.GroupOf).ToList();
                for (var i = of.Count; i < values.Count; i++)
                {
                    of.Add(groups.Count);
                    groups.Add(values[i]);
                }
                f = f with { Group = by with { GroupOf = Seq<int>.Of(of) }, Groups = Seq<PivotValue>.Of(groups) };
            }
            else
            {
                var now = WithLimits(cache, g);
                if (now == g) continue;
                var names = Names(cache, now);
                // months are the same twelve whatever the limits (and whatever language wrote the file)
                items[was] = g is PivotDateGrouping { Unit: not PivotDateUnits.Years, Days: 1 } && names.Count == f.Groups.Count ? [.. Enumerable.Range(0, names.Count)] : Matching(f.Groups, names);
                f = f with { Group = now, Groups = names };
            }
            cache = cache with { Fields = cache.Fields.SetAt(at, f) };
        }
        return cache;
    }

    /// <summary>The same groups in another list: by name, the first and last by their place.</summary>
    private static int[] Matching(Seq<PivotValue> old, Seq<PivotValue> now)
    {
        var places = new Dictionary<string, int>();
        for (var i = 1; i < now.Count - 1; i++) places.TryAdd(now[i].Text, i);
        var map = new int[old.Count];
        for (var i = 0; i < map.Length; i++) map[i] = i == 0 ? 0 : i == map.Length - 1 ? now.Count - 1 : places.GetValueOrDefault(old[i].Text, -1);
        return map;
    }
}
