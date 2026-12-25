namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    private static double Sum(IReadOnlyList<double> x)
    {
        double s = 0;
        for (var i = 0; i < x.Count - 1; i++) s += x[i];
        return x.Count == 0 ? 0 : Values.Add(s, x[^1]);
    }

    private static double Mean(IReadOnlyList<double> x) => x.Count == 0 ? throw new EvalError(CellError.Div0) : Sum(x) / x.Count;

    private static double SquaredDeviations(IReadOnlyList<double> x)
    {
        var m = Mean(x);
        double s = 0;
        foreach (var v in x) s += (v - m) * (v - m);
        return s;
    }

    private static double Variance(IReadOnlyList<double> x, bool sample)
    {
        var n = x.Count - (sample ? 1 : 0);
        return n <= 0 ? throw new EvalError(CellError.Div0) : SquaredDeviations(x) / n;
    }

    private static double Median(List<double> x)
    {
        Args.Require(x.Count > 0);
        x.Sort();
        var h = x.Count / 2;
        return x.Count % 2 == 1 ? x[h] : (x[h - 1] + x[h]) / 2;
    }

    private static Dictionary<double, int> Frequencies(List<double> x)
    {
        var counts = new Dictionary<double, int>();
        foreach (var v in x) counts[v] = counts.GetValueOrDefault(v) + 1;
        return counts;
    }

    /// <summary>What MODE counts: numbers of ranges and arrays, single numbers; a single cell has to hold one, other values given directly are passed over.</summary>
    private static List<double> ModeNumbers(Evaluator ev, Operand[] a)
    {
        var x = new List<double>();
        foreach (var o in a)
        {
            if (o.Ref is null && o.Value.Kind is ValueKind.Text or ValueKind.Bool) continue;
            var t = ev.Cells(o);
            Args.Require(!(o.Ref is { IsSingleCell: true } && t[0, 0].Kind != ValueKind.Number), CellError.Value);
            foreach (var v in t)
                if (v.Kind == ValueKind.Number) x.Add(v.Number);
                else if (v.IsError) throw new EvalError(v.Error);
        }
        return x;
    }

    private static double Mode(List<double> x)
    {
        var counts = Frequencies(x);
        double best = 0;
        var most = 1;
        foreach (var v in x)
            if (counts[v] > most) { most = counts[v]; best = v; }
        return most > 1 ? best : throw new EvalError(CellError.NA);
    }

    private static double PercentileInclusive(List<double> sorted, double k)
    {
        Args.Require(sorted.Count > 0 && k is >= 0 and <= 1);
        var h = k * (sorted.Count - 1);
        var i = (int)Math.Floor(h);
        return i + 1 < sorted.Count ? sorted[i] + (h - i) * (sorted[i + 1] - sorted[i]) : sorted[i];
    }

    private static double PercentileExclusive(List<double> sorted, double k)
    {
        var h = k * (sorted.Count + 1) - 1;
        Args.Require(sorted.Count > 0 && k is > 0 and < 1 && h >= -1e-12 && h <= sorted.Count - 1 + 1e-12);
        h = Math.Clamp(h, 0, sorted.Count - 1);
        var i = (int)Math.Floor(h);
        return i + 1 < sorted.Count ? sorted[i] + (h - i) * (sorted[i + 1] - sorted[i]) : sorted[i];
    }

    /// <summary>MINA, AVERAGEA and friends: text counts as 0 and booleans as 0 / 1 even inside references.</summary>
    private static List<double> AllValues(Evaluator ev, Operand[] args, bool averaged = false)
    {
        var list = new List<double>();
        if (args.Length > 1)
            foreach (var a in args)
                if (a.Ref is null && a.Value.Kind is ValueKind.Text or ValueKind.Error) ev.Number(a.Value);
        foreach (var a in args)
        {
            var inside = a.Ref is null;
            if (inside && a.Value.Kind != ValueKind.Array) list.Add(ev.Number(a.Value));
            else
                ev.Each(a, v =>
                {
                    if (v.IsError) throw new EvalError(v.Error);
                    // Of arrays only numbers count (and for the average the texts, as 0).
                    if (inside ? v.Kind == ValueKind.Number || averaged && v.Kind == ValueKind.Text : v.Kind != ValueKind.Empty) list.Add(v.Kind == ValueKind.Text ? 0 : v.Number);
                });
        }
        return list;
    }

    private static void OfNumbers(string name, Func<List<double>, Operand> of) => Fn(name, 1, Many, "R", (ev, a) => of(ev.NumberList(a)));

    /// <summary>The usual case of one block of cells, whose totals can go on from where a formula above stopped.</summary>
    private static Area? Block(Operand[] a) => a.Length == 1 && a[0].Ref is { Areas: [var one] } ? one : null;

    static partial void RegisterAggregates()
    {
        Fn("SUM", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block) is var t && t.Error is { } e ? e : t.Sum;
            // The last number is added by itself: only there rounding noise is cleaned.
            double s = 0, last = 0;
            ev.Numbers(a, x => { s += last; last = x; });
            return Values.Add(s, last);
        });
        Fn("PRODUCT", 1, Many, "R", (ev, a) =>
        {
            double p = 1;
            var any = false;
            ev.Numbers(a, x => { p *= x; any = true; });
            return any ? Checked(p) : 0;
        });
        Fn("AVERAGE", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block) is var t && t.Error is { } e ? e : t.Numbers == 0 ? CellError.Div0 : t.Sum / t.Numbers;
            double s = 0, last = 0;
            var n = 0;
            ev.Numbers(a, x => { s += last; last = x; n++; });
            return n == 0 ? CellError.Div0 : Values.Add(s, last) / n;
        });
        Fn("MIN", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block) is var t && t.Error is { } e ? e : t.Min;
            var m = double.PositiveInfinity;
            ev.Numbers(a, x => m = Math.Min(m, x));
            return double.IsPositiveInfinity(m) ? 0 : m;
        });
        Fn("MAX", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block) is var t && t.Error is { } e ? e : t.Max;
            var m = double.NegativeInfinity;
            ev.Numbers(a, x => m = Math.Max(m, x));
            return double.IsNegativeInfinity(m) ? 0 : m;
        });
        Fn("COUNT", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block).Numbers;
            var n = 0;
            foreach (var o in a)
                if (o.Ref is not null || o.Value.Kind == ValueKind.Array) ev.Each(o, v => { if (v.Kind == ValueKind.Number) n++; });
                else if (o.Value.Kind is ValueKind.Number or ValueKind.Bool or ValueKind.Empty || o.Value.Kind == ValueKind.Text && ev.TryNumber(o.Value.Text, out _)) n++;
            return n;
        });
        Fn("COUNTA", 1, Many, "R", (ev, a) =>
        {
            if (Block(a) is { } block) return ev.Tally(block).Filled;
            var n = 0;
            foreach (var o in a)
                if (o.Ref is not null || o.Value.Kind == ValueKind.Array) ev.Each(o, v => { if (v.Kind != ValueKind.Empty) n++; });
                else n++;
            return n;
        });
        Fn("COUNTBLANK", 1, 1, "R", (ev, a) =>
        {
            if (a[0].Ref is not { } r) return CellError.Value;
            double blank = 0;
            foreach (var area in r.Areas)
            {
                long filled = 0;
                ev.Each(new Operand(new RefValue(area)), v => { if (!(v.Kind == ValueKind.Empty || v.Kind == ValueKind.Text && v.Text.Length == 0)) filled++; });
                blank += (double)area.Range.Rows * area.Range.Columns - filled;
            }
            return blank;
        });
        Fn("AVERAGEA", 1, Many, "R", (ev, a) => Mean(AllValues(ev, a, true)));
        Fn("MINA", 1, Many, "R", (ev, a) => AllValues(ev, a) is { Count: > 0 } x ? x.Min() : 0);
        Fn("MAXA", 1, Many, "R", (ev, a) => AllValues(ev, a) is { Count: > 0 } x ? x.Max() : 0);
        Fn("VARA", 1, Many, "R", (ev, a) => Variance(AllValues(ev, a), true));
        Fn("VARPA", 1, Many, "R", (ev, a) => Variance(AllValues(ev, a), false));
        Fn("STDEVA", 1, Many, "R", (ev, a) => Math.Sqrt(Variance(AllValues(ev, a), true)));
        Fn("STDEVPA", 1, Many, "R", (ev, a) => Math.Sqrt(Variance(AllValues(ev, a), false)));

        OfNumbers("MEDIAN", x => Median(x));
        Fn("MODE", 1, Many, "R", (ev, a) => Mode(ModeNumbers(ev, a)));
        Alias("MODE.SNGL", "MODE");
        Fn("MODE.MULT", 1, Many, "R", (ev, a) =>
        {
            var x = ModeNumbers(ev, a);
            var counts = Frequencies(x);
            var most = counts.Count == 0 ? 0 : counts.Values.Max();
            Args.Require(most > 1, CellError.NA);
            var modes = x.Distinct().Where(v => counts[v] == most).ToList();
            var r = new CellValue[modes.Count, 1];
            for (var i = 0; i < modes.Count; i++) r[i, 0] = CellValue.Of(modes[i]);
            return r;
        });
        OfNumbers("VAR", x => Variance(x, true));
        Alias("VAR.S", "VAR");
        OfNumbers("VARP", x => Variance(x, false));
        Alias("VAR.P", "VARP");
        OfNumbers("STDEV", x => Math.Sqrt(Variance(x, true)));
        Alias("STDEV.S", "STDEV");
        OfNumbers("STDEVP", x => Math.Sqrt(Variance(x, false)));
        Alias("STDEV.P", "STDEVP");
        OfNumbers("DEVSQ", x => x.Count == 0 ? CellError.Num : SquaredDeviations(x));
        OfNumbers("AVEDEV", x =>
        {
            Args.Require(x.Count > 0);
            var m = Mean(x);
            return x.Sum(v => Math.Abs(v - m)) / x.Count;
        });
        OfNumbers("GEOMEAN", x =>
        {
            Args.Require(x.Count > 0 && x.All(v => v > 0));
            return Math.Exp(x.Sum(Math.Log) / x.Count);
        });
        OfNumbers("HARMEAN", x =>
        {
            Args.Require(x.Count > 0, CellError.NA);
            Args.Require(x.All(v => v > 0));
            return x.Count / x.Sum(v => 1 / v);
        });
        OfNumbers("SKEW", x =>
        {
            double n = x.Count;
            if (n < 3) return CellError.Div0;
            double m = Mean(x), s = Math.Sqrt(Variance(x, true));
            if (s == 0) return CellError.Div0;
            return x.Sum(v => Math.Pow((v - m) / s, 3)) * n / ((n - 1) * (n - 2));
        });
        OfNumbers("SKEW.P", x =>
        {
            if (x.Count < 3) return CellError.Div0;
            double m = Mean(x), s = Math.Sqrt(Variance(x, false));
            if (s == 0) return CellError.Div0;
            return x.Sum(v => Math.Pow((v - m) / s, 3)) / x.Count;
        });
        OfNumbers("KURT", x =>
        {
            double n = x.Count;
            if (n < 4) return CellError.Div0;
            double m = Mean(x), s = Math.Sqrt(Variance(x, true));
            if (s == 0) return CellError.Div0;
            return x.Sum(v => Math.Pow((v - m) / s, 4)) * n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) - 3 * (n - 1) * (n - 1) / ((n - 2) * (n - 3));
        });

        Ordered("LARGE", (sorted, k) =>
        {
            Args.Require(k >= 1 && Math.Ceiling(k) <= sorted.Count);
            return sorted[^(int)Math.Ceiling(k)];
        });
        Ordered("SMALL", (sorted, k) =>
        {
            Args.Require(k >= 1 && k <= sorted.Count);
            return sorted[(int)Math.Floor(k) - 1];
        });
        Ordered("PERCENTILE", PercentileInclusive);
        Alias("PERCENTILE.INC", "PERCENTILE");
        Ordered("PERCENTILE.EXC", PercentileExclusive);
        Ordered("QUARTILE", (s, q) =>
        {
            var i = Math.Floor(q);
            Args.Require(i is >= 0 and <= 4);
            return PercentileInclusive(s, i / 4);
        });
        Alias("QUARTILE.INC", "QUARTILE");
        Ordered("QUARTILE.EXC", (s, q) =>
        {
            var i = Math.Floor(q);
            Args.Require(i is >= 1 and <= 3);
            return PercentileExclusive(s, i / 4);
        });
        Fn("TRIMMEAN", 2, 2, "RS", (ev, a) =>
        {
            var x = ev.NumberList([a[0]]);
            var share = ev.Num(a, 1);
            Args.Require(x.Count > 0 && share is >= 0 and < 1);
            x.Sort();
            var cut = (int)Math.Floor(x.Count * share / 2);
            return Mean(x.GetRange(cut, x.Count - 2 * cut));
        });

        Ranking("RANK", false);
        Ranking("RANK.EQ", false);
        Ranking("RANK.AVG", true);
        Fn("PERCENTRANK", 2, 3, "RSS", (ev, a) => PercentRank(ev, a, false));
        Alias("PERCENTRANK.INC", "PERCENTRANK");
        Fn("PERCENTRANK.EXC", 2, 3, "RSS", (ev, a) => PercentRank(ev, a, true));
        Fn("FREQUENCY", 2, 2, "R", (ev, a) =>
        {
            // Only what is a number already counts, also among values given directly.
            Args.Require(!a.Any(x => x.Ref is null && x.Value.IsEmpty), CellError.Value);
            var data = Only(ev.Table(a[0]));
            List<double> bins = [.. ev.Table(a[1]).Cast<CellValue>().Where(v => v.Kind == ValueKind.Number).Select(v => v.Number)]; // errors among them do no harm
            // No bins at all are one of 0.
            if (bins.Count == 0) bins.Add(0);
            var r = ev.NewArray(bins.Count + 1, 1);
            var order = Enumerable.Range(0, bins.Count).OrderBy(i => bins[i]).ToArray();
            var counts = new int[bins.Count + 1];
            foreach (var v in data)
            {
                var slot = Array.FindIndex(order, i => v <= bins[i]);
                counts[slot < 0 ? bins.Count : order[slot]]++;
            }
            for (var i = 0; i <= bins.Count; i++) r[i, 0] = CellValue.Of((double)counts[i]);
            return r;
        });
        Fn("PROB", 3, 4, "RRSS", (ev, a) =>
        {
            var (x, p) = NumberPairs(ev, a[0], a[1]);
            double lo = ev.Num(a, 2), hi = ev.Num(a, 3, lo), total = 0, all = 0;
            Args.Require(p.All(v => v is >= 0 and <= 1));
            for (var i = 0; i < x.Count; i++)
            {
                all += p[i];
                if (x[i] >= lo && x[i] <= hi) total += p[i];
            }
            Args.Require(Math.Abs(all - 1) < 1e-7);
            return total;
        });

        // ---- conditions ----
        const string pairs = "RSRSRSRSRSRSRSRSRSRSRSRSRSRSRSRS", after = "RRSRSRSRSRSRSRSRSRSRSRSRSRSRSRSRS";
        Conditional("COUNTIF", 2, 2, "RS", CountIfs);
        Conditional("COUNTIFS", 2, 32, pairs, CountIfs);
        Conditional("SUMIF", 2, 3, "RSR", (ev, a) => IfAggregate(ev, a, t => t.Sum));
        Conditional("AVERAGEIF", 2, 3, "RSR", (ev, a) => IfAggregate(ev, a, t => t.Count == 0 ? throw new EvalError(CellError.Div0) : t.Sum / t.Count));
        Conditional("SUMIFS", 3, 33, after, (ev, a) => IfsAggregate(ev, a).Sum);
        Conditional("AVERAGEIFS", 3, 33, after, (ev, a) => IfsAggregate(ev, a) is var t && t.Count > 0 ? t.Sum / t.Count : throw new EvalError(CellError.Div0));
        Conditional("MINIFS", 3, 33, after, (ev, a) => IfsAggregate(ev, a) is var t && t.Count > 0 ? t.Min : 0);
        Conditional("MAXIFS", 3, 33, after, (ev, a) => IfsAggregate(ev, a) is var t && t.Count > 0 ? t.Max : 0);

        Fn("SUBTOTAL", 2, Many, "SR", (ev, a) =>
        {
            var code = ev.Int(a, 0);
            var skipHidden = code > 100;
            if (skipHidden) code -= 100;
            Args.Require(code is >= 1 and <= 11, CellError.Value);
            return Summary(code, Visible(ev, a.AsSpan(1), skipHidden, true, false));
        });
        Fn("AGGREGATE", 3, Many, "SSAR", (ev, a) =>
        {
            var code = ev.Int(a, 0);
            var option = ev.Int(a, 1);
            Args.Require(code is >= 1 and <= 19 && option is >= 0 and <= 7, CellError.Value);
            bool nested = option < 4, hidden = (option & 1) != 0, errors = (option & 2) != 0;
            if (code <= 13)
            {
                var values = Visible(ev, a.AsSpan(2), hidden, nested, errors);
                return code switch
                {
                    12 => Median(Only(values)),
                    13 => Mode(Only(values)),
                    _ => Summary(code, values),
                };
            }
            Args.Require(a.Length == 4, CellError.Value);
            List<double> x;
            if (a[2].Ref is not null) x = Only(Visible(ev, a.AsSpan(2, 1), hidden, nested, errors));
            else
            {
                x = [];
                foreach (var v in ev.Table(a[2]))
                    if (v.Kind == ValueKind.Number) x.Add(v.Number);
                    else if (v.IsError && !errors) return v;
            }
            x.Sort();
            var k = ev.Num(a, 3);
            switch (code)
            {
                case 14:
                    Args.Require(k > 0 && Math.Ceiling(k) <= x.Count);
                    return x[^(int)Math.Ceiling(k)];
                case 15:
                    Args.Require(k >= 1 && k <= x.Count);
                    return x[(int)Math.Floor(k) - 1];
                case 16: return PercentileInclusive(x, k);
                case 17: return PercentileInclusive(x, Math.Floor(k) / 4);
                case 18: return PercentileExclusive(x, k);
                default: return PercentileExclusive(x, Math.Floor(k) / 4);
            }
        });
    }

    /// <summary>A condition may be an error value: it finds the same error.</summary>
    private static void Conditional(string name, int min, int max, string spec, Func<Evaluator, Operand[], Operand> body) =>
        Add(new FunctionDef { Name = name, Min = min, Max = max, Spec = spec, Body = new FunctionBody(body), AcceptsErrors = true });

    private static void Ordered(string name, Func<List<double>, double, double> pick) => Fn(name, 2, 2, "RS", (ev, a) =>
    {
        // The place is read before the list.
        var k = ev.Num(a, 1);
        var x = ev.NumberList([a[0]]);
        x.Sort();
        return pick(x, k);
    });

    private static void Ranking(string name, bool average) => Fn(name, 2, 3, "SRS", (ev, a) =>
    {
        var v = ev.Num(a, 0);
        var x = ev.NumberList([a[1]]);
        Args.Require(!a.Has(2) || ev.Single(a[2]).Kind != ValueKind.Text, CellError.Value);
        var ascending = ev.Num(a, 2) != 0;
        int before = 0, equal = 0;
        foreach (var y in x)
        {
            var c = Values.Compare(y, v);
            if (c == 0) equal++;
            else if (ascending ? c < 0 : c > 0) before++;
        }
        if (equal == 0) return CellError.NA;
        return average ? before + (equal + 1) / 2.0 : before + 1;
    });

    private static Operand PercentRank(Evaluator ev, Operand[] a, bool exclusive)
    {
        var x = ev.NumberList([a[0]]);
        var v = ev.Num(a, 1);
        var digits = ev.Int(a, 2, 3);
        Args.Require(x.Count > 0, CellError.NA);
        Args.Require(digits >= 1);
        x.Sort();
        if (v < x[0] || v > x[^1]) return CellError.NA;
        var i = 0;
        while (i < x.Count && x[i] < v) i++;
        double position = x[i] == v ? i : i - 1 + (v - x[i - 1]) / (x[i] - x[i - 1]);
        var rank = exclusive ? (position + 1) / (x.Count + 1) : x.Count == 1 ? 1 : position / (x.Count - 1);
        return RoundTo(rank, digits, MidpointRounding.ToZero);
    }

    /// <summary>The values SUBTOTAL and AGGREGATE work on: without filtered / hidden rows and without other subtotals.</summary>
    private static List<CellValue> Visible(Evaluator ev, ReadOnlySpan<Operand> args, bool skipHidden, bool skipNested, bool skipErrors)
    {
        var list = new List<CellValue>();
        foreach (var o in args)
        {
            if (o.Ref is not { } r) throw new EvalError(CellError.Value);
            foreach (var area in r.Areas)
            {
                ev.Host?.Require(area);
                var found = new List<(int Row, int Column, CellValue Value)>();
                ev.Source.ForEach(area.Sheet, area.Range, (int row, int column, in CellValue v) => found.Add((row, column, v)));
                foreach (var (row, column, v) in found)
                {
                    // Filtered rows are always left out, rows hidden by hand only when asked.
                    if (ev.Source.IsRowHidden(area.Sheet, row, !skipHidden)) continue;
                    if (skipErrors && v.IsError) continue;
                    if (skipNested && ev.Source.Formula(area.Sheet, row, column) is { } f
                        && (f.Contains("SUBTOTAL(", StringComparison.OrdinalIgnoreCase) || f.Contains("AGGREGATE(", StringComparison.OrdinalIgnoreCase))) continue;
                    list.Add(v);
                }
            }
        }
        return list;
    }

    private static List<double> Only(CellValue[,] values) => Only([.. values.Cast<CellValue>()]);

    private static List<double> Only(List<CellValue> values)
    {
        var x = new List<double>(values.Count);
        foreach (var v in values)
            if (v.Kind == ValueKind.Number) x.Add(v.Number);
            else if (v.IsError) throw new EvalError(v.Error);
        return x;
    }

    private static Operand Summary(int code, List<CellValue> values)
    {
        if (code == 3) return values.Count(v => v.Kind != ValueKind.Empty);
        if (code == 2) return values.Count(v => v.Kind == ValueKind.Number);
        var x = Only(values);
        return code switch
        {
            1 => Mean(x),
            4 => x.Count == 0 ? 0 : x.Max(),
            5 => x.Count == 0 ? 0 : x.Min(),
            6 => x.Count == 0 ? 0 : Checked(x.Aggregate(1.0, (p, v) => p * v)),
            7 => Math.Sqrt(Variance(x, true)),
            8 => Math.Sqrt(Variance(x, false)),
            9 => Sum(x),
            10 => Variance(x, true),
            _ => Variance(x, false),
        };
    }

    /// <summary>Criteria ranges of equal shape, read once; rows and columns beyond the used area are all empty.</summary>
    private sealed class Matching
    {
        private readonly List<(CellValue[,] Cells, Criterion Test)> _tests = [];
        private readonly Evaluator _ev;
        public int Rows { get; } = 1;
        public int Columns { get; } = 1;

        public Matching(Evaluator ev, Operand[] a, int from, (int, int) shape)
        {
            _ev = ev;
            var ranges = new List<(Area? Area, CellValue[,]? Cells, Criterion Test)>();
            for (var i = from; i < a.Length; i += 2)
            {
                Args.Require(i + 1 < a.Length, CellError.Value);
                var test = new Criterion(ev.Single(a[i + 1]), ev);
                if (a[i].Ref is { Areas.Length: 1 } r)
                {
                    var area = r.Areas[0];
                    Args.Require((area.Range.Rows, area.Range.Columns) == shape, CellError.Value);
                    var (rows, columns) = ev.Extent(area);
                    (Rows, Columns) = (Math.Max(Rows, rows), Math.Max(Columns, columns));
                    ranges.Add((area, null, test));
                }
                else
                {
                    var t = ev.Table(a[i]);
                    Args.Require((t.GetLength(0), t.GetLength(1)) == shape, CellError.Value);
                    (Rows, Columns) = (Math.Max(Rows, t.GetLength(0)), Math.Max(Columns, t.GetLength(1)));
                    ranges.Add((null, t, test));
                }
            }
            foreach (var (area, cells, test) in ranges)
                _tests.Add((cells ?? ev.Read(area!.Value, Rows, Columns), test));
        }

        public bool At(int r, int c)
        {
            foreach (var (cells, test) in _tests)
                if (!test.Matches(r < cells.GetLength(0) && c < cells.GetLength(1) ? cells[r, c] : CellValue.Empty)) return false;
            return true;
        }

        public bool EmptyPasses => _tests.All(t => t.Test.MatchesEmpty);

        /// <summary>The cells that fulfil all conditions, through an index where one of them asks for a certain value.</summary>
        public void ForEach(int rows, int columns, Action<int, int> visit)
        {
            List<int>? fewest = null;
            var width = 1;
            foreach (var (cells, test) in _tests)
                if (test.Key is { } key && MatchIndex.Find(cells, key, _ev) is { } places && (fewest is null || places.Count < fewest.Count)) (fewest, width) = (places, cells.GetLength(1));
            if (fewest is not null)
            {
                foreach (var at in fewest)
                {
                    var (r, c) = (at / width, at % width);
                    if (r < rows && c < columns && At(r, c)) visit(r, c);
                }
                return;
            }
            for (var r = 0; r < rows; r++)
                for (var c = 0; c < columns; c++)
                    if (At(r, c)) visit(r, c);
        }
    }

    private static (int, int) Shape(Evaluator ev, in Operand o)
    {
        if (o.Ref is { } r) return r.Areas.Length == 1 ? (r.Areas[0].Range.Rows, r.Areas[0].Range.Columns) : throw new EvalError(CellError.Value);
        var t = ev.Table(o);
        return (t.GetLength(0), t.GetLength(1));
    }

    private static Operand CountIfs(Evaluator ev, Operand[] a)
    {
        var shape = Shape(ev, a[0]);
        var m = new Matching(ev, a, 0, shape);
        double n = 0;
        m.ForEach(m.Rows, m.Columns, (_, _) => n++);
        if (m.EmptyPasses) n += (double)shape.Item1 * shape.Item2 - (double)m.Rows * m.Columns;
        return n;
    }

    private readonly record struct Totals(double Sum, int Count, double Min, double Max);

    private static Totals Total(Matching m, CellValue[,] values)
    {
        double sum = 0, min = double.PositiveInfinity, max = double.NegativeInfinity;
        var count = 0;
        var rows = Math.Min(m.Rows, values.GetLength(0));
        var columns = Math.Min(m.Columns, values.GetLength(1));
        m.ForEach(rows, columns, (r, c) =>
        {
            var v = values[r, c];
            if (v.IsError) throw new EvalError(v.Error);
            if (v.Kind != ValueKind.Number) return;
            sum += v.Number;
            count++;
            min = Math.Min(min, v.Number);
            max = Math.Max(max, v.Number);
        });
        return new Totals(sum, count, min, max);
    }

    private static Operand IfAggregate(Evaluator ev, Operand[] a, Func<Totals, double> result)
    {
        var shape = Shape(ev, a[0]);
        var m = new Matching(ev, a.Take(2).ToArray(), 0, shape);
        CellValue[,] values;
        if (a.Has(2) && a[2].Ref is { } r)
        {
            // The sum range takes the criteria range's shape from its first cell.
            var area = r.Areas[0];
            var bottom = Math.Min(CellRef.MaxRows - 1, area.Range.Top + shape.Item1 - 1);
            var right = Math.Min(CellRef.MaxColumns - 1, area.Range.Left + shape.Item2 - 1);
            values = ev.Read(new Area(area.Sheet, new CellRange(area.Range.Top, area.Range.Left, bottom, right)), m.Rows, m.Columns);
        }
        else values = ev.Table(a.Has(2) ? a[2] : a[0]);
        return result(Total(m, values));
    }

    private static Totals IfsAggregate(Evaluator ev, Operand[] a)
    {
        var shape = Shape(ev, a[0]);
        var m = new Matching(ev, a, 1, shape);
        return Total(m, a[0].Ref is { } r ? ev.Read(r.Areas[0], m.Rows, m.Columns) : ev.Table(a[0]));
    }
}
