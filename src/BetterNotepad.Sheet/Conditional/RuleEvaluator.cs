using System.Globalization;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Conditional;

/// <summary>
/// Conditional formats of a sheet: which rules hold for a cell and what comes out of them together. For every property the rule with the
/// smallest priority wins. What a rule needs to know about all its cells (minimum, average, ranks) is counted once and kept.
/// </summary>
internal sealed class RuleEvaluator
{
    private readonly Worksheet _sheet;
    private readonly ConditionalFormat[] _rules;
    private readonly Dictionary<ConditionalFormat, Statistics> _statistics = new(ReferenceEqualityComparer.Instance);

    public RuleEvaluator(Worksheet sheet)
    {
        _sheet = sheet;
        _rules = [.. ((IEnumerable<ConditionalFormat>)sheet.Rules).OrderBy(r => r.Priority)];
    }

    /// <summary>Numbers of all cells of a rule.</summary>
    private sealed class Statistics
    {
        public double[] Sorted = [];
        public double Average, Deviation;
        public Dictionary<CellValue, int>? Counts;
        public readonly Dictionary<RuleThreshold, double?> Thresholds = new(ReferenceEqualityComparer.Instance);

        public double Min => Sorted.Length > 0 ? Sorted[0] : 0;
        public double Max => Sorted.Length > 0 ? Sorted[^1] : 0;

        public double Percentile(double p)
        {
            if (Sorted.Length == 0) return 0;
            var x = Math.Clamp(p, 0, 1) * (Sorted.Length - 1);
            var i = (int)x;
            return i + 1 < Sorted.Length ? Sorted[i] + (x - i) * (Sorted[i + 1] - Sorted[i]) : Sorted[i];
        }
    }

    public CellLook Over(CellStyle style, int row, int column)
    {
        DiffStyle? sum = null;
        Rgba? scale = null;
        BarLook? bar = null;
        IconRef? icon = null;
        bool hide = false, hasScale = false, hasBar = false, hasIcon = false;
        CellValue? cached = null;
        foreach (var r in _rules)
        {
            if (!r.Contains(row, column)) continue;
            var value = cached ??= _sheet.Value(row, column);
            switch (r.Kind)
            {
                case RuleKind.ColorScale when !hasScale && value.Kind == ValueKind.Number && sum?.Fill is null:
                    scale = Scale(r, value.Number, row, column);
                    hasScale = true;
                    break;
                case RuleKind.DataBar when !hasBar && value.Kind == ValueKind.Number:
                    bar = Bar(r, value.Number, row, column);
                    hasBar = true;
                    hide |= !r.DataBar!.ShowValue;
                    break;
                case RuleKind.IconSet when !hasIcon && value.Kind == ValueKind.Number:
                    icon = Icon(r, value.Number, row, column);
                    hasIcon = true;
                    hide |= !r.IconSet!.ShowValue;
                    break;
                case RuleKind.ColorScale or RuleKind.DataBar or RuleKind.IconSet: break;
                default:
                    if (!Holds(r, value, row, column)) continue;
                    if (r.Style is { } d) sum = sum is null ? d : Under(sum, d, scale is not null);
                    if (r.StopIfTrue) goto done;
                    break;
            }
        }
        done:
        return new CellLook(sum is null ? style : sum.Over(style)) { Scale = scale, Bar = bar, Icon = icon, HideValue = hide, NumberFormat = sum?.NumberFormat };
    }

    /// <summary>What the weaker rule adds to the stronger one.</summary>
    private static DiffStyle Under(DiffStyle strong, DiffStyle weak, bool scaled) => strong with
    {
        Bold = strong.Bold ?? weak.Bold, Italic = strong.Italic ?? weak.Italic, Strike = strong.Strike ?? weak.Strike, Underline = strong.Underline ?? weak.Underline,
        FontColor = strong.FontColor.IsSet ? strong.FontColor : weak.FontColor, Fill = strong.Fill ?? (scaled ? null : weak.Fill), Border = strong.Border ?? weak.Border, NumberFormat = strong.NumberFormat ?? weak.NumberFormat,
    };

    // ───────────── conditions ─────────────

    private bool Holds(ConditionalFormat r, in CellValue v, int row, int column)
    {
        switch (r.Kind)
        {
            case RuleKind.CellIs:
            {
                if (v.Kind == ValueKind.Error || r.Formulas.Count == 0) return false;
                var a = Evaluate(r, 0, row, column);
                if (a.Kind == ValueKind.Error) return false;
                if (r.Operator is not (CompareOp.Between or CompareOp.NotBetween)) return Test(Compare(v, a), r.Operator);
                if (r.Formulas.Count < 2) return false;
                var b = Evaluate(r, 1, row, column);
                if (b.Kind == ValueKind.Error) return false;
                if (Compare(a, b) > 0) (a, b) = (b, a);
                return (Compare(v, a) >= 0 && Compare(v, b) <= 0) == (r.Operator == CompareOp.Between);
            }
            case RuleKind.Expression: return r.Formulas.Count > 0 && True(Evaluate(r, 0, row, column));
            case RuleKind.ContainsBlanks: return v.IsEmpty || (v.Kind == ValueKind.Text && v.Text.AsSpan().Trim().Length == 0);
            case RuleKind.NotContainsBlanks: return !v.IsEmpty && !(v.Kind == ValueKind.Text && v.Text.AsSpan().Trim().Length == 0);
            case RuleKind.ContainsErrors: return v.IsError;
            case RuleKind.NotContainsErrors: return !v.IsError;
            case RuleKind.ContainsText or RuleKind.NotContainsText or RuleKind.BeginsWith or RuleKind.EndsWith:
            {
                // the text may stand in a cell: then only the formula knows it
                if (r.Text is not { } t || t.StartsWith('=')) return r.Formulas.Count > 0 && True(Evaluate(r, 0, row, column));
                if (v.IsError) return r.Kind == RuleKind.NotContainsText;
                var text = v.Kind == ValueKind.Text ? v.Text : v.IsEmpty ? "" : NumberFormats.Get("General").Format(v, _sheet.Workbook.Culture).Text;
                return r.Kind switch
                {
                    RuleKind.ContainsText => Find(text, t), RuleKind.NotContainsText => !Find(text, t), RuleKind.BeginsWith => text.StartsWith(t, StringComparison.CurrentCultureIgnoreCase), _ => text.EndsWith(t, StringComparison.CurrentCultureIgnoreCase),
                };
            }
            case RuleKind.TimePeriod:
                return v.Kind == ValueKind.Number && r.TimePeriod is { } type && WorkbookEditor.Period(type, DateTime.Today) is { } p && SheetDates.FromSerial(v.Number, _sheet.Workbook.Date1904) is { } d && d >= p.From && d < p.To;
            case RuleKind.UniqueValues or RuleKind.DuplicateValues:
                return !v.IsEmpty && !(v.Kind == ValueKind.Text && v.Text.Length == 0) && Counts(r).TryGetValue(Key(v), out var n) && (n > 1) == (r.Kind == RuleKind.DuplicateValues);
            case RuleKind.Top10:
            {
                if (v.Kind != ValueKind.Number) return false;
                var s = Of(r);
                if (s.Sorted.Length == 0) return false;
                var count = Math.Clamp(r.Percent ? (int)(s.Sorted.Length * (long)r.Rank / 100) : r.Rank, 1, s.Sorted.Length);
                return r.Bottom ? v.Number <= s.Sorted[count - 1] : v.Number >= s.Sorted[^count];
            }
            case RuleKind.AboveAverage:
            {
                if (v.Kind != ValueKind.Number) return false;
                var s = Of(r);
                var border = s.Average + (r.Below ? -1 : 1) * r.StdDev * s.Deviation;
                return r.Below ? v.Number < border || (r.EqualAverage && v.Number == border) : v.Number > border || (r.EqualAverage && v.Number == border);
            }
            default: return false;
        }
    }

    private static bool Find(string text, string what)
    {
        if (what.AsSpan().IndexOfAny('*', '?') < 0) return text.Contains(what, StringComparison.CurrentCultureIgnoreCase);
        return WorkbookEditor.Wildcards("*" + what + "*").IsMatch(text);
    }

    private CellValue Evaluate(ConditionalFormat r, int i, int row, int column) => Evaluate(r.Formulas[i], r.Origin, row, column);

    private CellValue Evaluate(string f, CellRef origin, int row, int column)
    {
        // constants need no engine
        if (double.TryParse(f, NumberStyles.Float, CultureInfo.InvariantCulture, out var n)) return CellValue.Of(n);
        if (f.Length > 1 && f[0] == '"' && f.IndexOf('"', 1) == f.Length - 1) return CellValue.Of(f[1..^1]);
        var v = _sheet.Workbook.Recalculator.Evaluate(f, _sheet.Index, origin, new CellRef(row, column));
        return v.Kind == ValueKind.Array ? v.Array[0, 0] : v;
    }

    private static bool True(in CellValue v) => v.Kind is ValueKind.Bool or ValueKind.Number && v.Number != 0;

    private static bool Test(int c, CompareOp op) => op switch
    {
        CompareOp.Equal => c == 0, CompareOp.NotEqual => c != 0, CompareOp.Greater => c > 0, CompareOp.GreaterOrEqual => c >= 0, CompareOp.Less => c < 0, _ => c <= 0,
    };

    /// <summary>Excel's order: numbers, texts, FALSE, TRUE; an empty cell equals 0 and "".</summary>
    private static int Compare(in CellValue a, in CellValue b)
    {
        if (a.IsEmpty && b.IsEmpty) return 0;
        if (a.IsEmpty) return Compare(b.Kind == ValueKind.Text ? CellValue.Of("") : b.Kind == ValueKind.Bool ? CellValue.False : CellValue.Of(0.0), b);
        if (b.IsEmpty) return -Compare(b, a);
        if (a.Kind != b.Kind) return a.Kind.CompareTo(b.Kind);
        return a.Kind == ValueKind.Text ? string.Compare(a.Text, b.Text, StringComparison.CurrentCultureIgnoreCase) : a.Number.CompareTo(b.Number);
    }

    // ───────────── numbers over all cells ─────────────

    private Statistics Of(ConditionalFormat r)
    {
        if (_statistics.TryGetValue(r, out var s)) return s;
        var list = new List<double>();
        foreach (var range in r.Ranges)
            _sheet.ForEachCell(range, (in SheetCell c) =>
            {
                if (c.Value.Kind == ValueKind.Number) list.Add(c.Value.Number);
            });
        s = new Statistics();
        if (list.Count > 0)
        {
            s.Average = list.Average();
            var average = s.Average;
            s.Deviation = Math.Sqrt(list.Sum(x => (x - average) * (x - average)) / list.Count);
            list.Sort();
            s.Sorted = [.. list];
        }
        return _statistics[r] = s;
    }

    private Dictionary<CellValue, int> Counts(ConditionalFormat r)
    {
        var s = Of(r);
        if (s.Counts is not null) return s.Counts;
        var counts = new Dictionary<CellValue, int>();
        foreach (var range in r.Ranges)
            _sheet.ForEachCell(range, (in SheetCell c) =>
            {
                if (!c.Value.IsEmpty) counts[Key(c.Value)] = counts.GetValueOrDefault(Key(c.Value)) + 1;
            });
        return s.Counts = counts;
    }

    private static CellValue Key(in CellValue v) => v.Kind == ValueKind.Text ? CellValue.Of(v.Text.ToUpperInvariant()) : v;

    private double? Value(ConditionalFormat r, RuleThreshold t, int row, int column)
    {
        var s = Of(r);
        if (s.Thresholds.TryGetValue(t, out var known)) return known;
        double? v = t.Kind switch
        {
            ThresholdKind.Min => s.Min, ThresholdKind.Max => s.Max, ThresholdKind.AutoMin => Math.Min(0, s.Min), ThresholdKind.AutoMax => Math.Max(0, s.Max),
            ThresholdKind.Percent => Number(t) is { } p ? s.Min + (s.Max - s.Min) * p / 100 : null, ThresholdKind.Percentile => Number(t) is { } p ? s.Percentile(p / 100) : null, _ => Number(t),
        };
        return s.Thresholds[t] = v;

        double? Number(RuleThreshold x)
        {
            if (x.Value is not { Length: > 0 } f) return null;
            var e = Evaluate(f.StartsWith('=') ? f[1..] : f, r.Origin, row, column);
            return e.Kind == ValueKind.Number ? e.Number : null;
        }
    }

    // ───────────── scales, bars, icons ─────────────

    private Rgba? Scale(ConditionalFormat r, double v, int row, int column)
    {
        if (r.ColorScale is not { } c || c.Points.Count < 2 || c.Colors.Count < c.Points.Count) return null;
        var at = new double[c.Points.Count];
        for (var i = 0; i < at.Length; i++)
        {
            if (Value(r, c.Points[i], row, column) is not { } x) return null;
            at[i] = i > 0 ? Math.Max(x, at[i - 1]) : x;
        }
        var palette = _sheet.Workbook.Palette;
        Rgba Color(int i) => palette.Resolve(c.Colors[i]) ?? Rgba.White;
        if (v <= at[0]) return Color(0);
        for (var i = 1; i < at.Length; i++)
        {
            if (v > at[i]) continue;
            var t = at[i] > at[i - 1] ? (v - at[i - 1]) / (at[i] - at[i - 1]) : 1;
            Rgba a = Color(i - 1), b = Color(i);
            return Rgba.From(255, Mix(a.R, b.R, t), Mix(a.G, b.G, t), Mix(a.B, b.B, t));
        }
        return Color(at.Length - 1);

        static byte Mix(byte a, byte b, double t) => (byte)Math.Round(a + (b - a) * t);
    }

    private BarLook? Bar(ConditionalFormat r, double v, int row, int column)
    {
        var b = r.DataBar!;
        if (Value(r, b.Min, row, column) is not { } min || Value(r, b.Max, row, column) is not { } max) return null;
        if (max < min) (min, max) = (max, min);
        var palette = _sheet.Workbook.Palette;
        var color = palette.Resolve(b.Color) ?? new Rgba(0xFF638EC6);
        var x = Math.Clamp(v, min, max);
        var span = max - min;
        if (b.ExtendedId is null)
        {
            // Excel 2007: always from the left, between the shortest and the longest length
            var length = (b.MinLength + (span > 0 ? (x - min) / span : 1) * (b.MaxLength - b.MinLength)) / 100;
            return new BarLook(0, length, null, color, true, null, null, false);
        }
        double from, to, scale = (b.MaxLength - b.MinLength) / 100.0, shortest = b.MinLength / 100.0;
        double? axis = null;
        var negative = x < 0 && min < 0 && b.Axis != BarAxis.None;
        if (b.Axis == BarAxis.None || min >= 0 || (max <= 0 && b.Axis == BarAxis.Automatic && min >= 0)) (from, to) = (0, shortest + (span > 0 ? (x - min) / span : 1) * scale);
        else
        {
            var zero = b.Axis == BarAxis.Middle ? 0.5 : max <= 0 ? 1 : -min / span;
            var most = b.Axis == BarAxis.Middle ? Math.Max(Math.Abs(min), Math.Abs(max)) * 2 : max <= 0 ? -min : span;
            var length = most > 0 ? Math.Abs(x) / most : 0;
            axis = zero;
            (from, to) = x < 0 ? (zero - length, zero) : (zero, zero + length);
        }
        if (b.RightToLeft == true)
        {
            (from, to) = (1 - to, 1 - from);
            axis = 1 - axis;
        }
        if (negative && b.NegativeColor.IsSet) color = palette.Resolve(b.NegativeColor) ?? color;
        var border = negative && b.NegativeBorderColor.IsSet ? palette.Resolve(b.NegativeBorderColor) : palette.Resolve(b.BorderColor);
        return new BarLook(from, to, axis, color, b.Gradient, border, axis is null ? null : palette.Resolve(b.AxisColor) ?? Rgba.Black, negative);
    }

    private IconRef? Icon(ConditionalFormat r, double v, int row, int column)
    {
        var set = r.IconSet!;
        var n = set.Points.Count;
        if (n == 0) return null;
        var i = 0;
        for (var k = n - 1; k > 0; k--)
        {
            if (Value(r, set.Points[k], row, column) is not { } t || (set.Points[k].OrEqual ? v < t : v <= t)) continue;
            i = k;
            break;
        }
        if (set.Reverse) i = n - 1 - i;
        if (set.Custom.Count == n) return set.Custom[i].Set == "NoIcons" ? null : set.Custom[i];
        return new IconRef(set.Set, i);
    }
}
