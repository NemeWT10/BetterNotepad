using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

public enum FillMode : byte { Auto, Copy, Series, FormatsOnly, WithoutFormats, Days, Weekdays, Months, Years, Linear, Growth }

/// <summary>The fill handle: numbers, dates, months, weekdays and numbered texts go on, everything else repeats.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// Goes on with the cells of <paramref name="source"/> until <paramref name="target"/> (which holds the source and reaches beyond it on
    /// one side) is full.
    /// </summary>
    public void Fill(Worksheet s, CellRange source, CellRange target, FillMode mode = FillMode.Auto) => Edit("Edit.Fill", s, () =>
    {
        var vertical = target.Left == source.Left && target.Right == source.Right;
        if (!vertical && !(target.Top == source.Top && target.Bottom == source.Bottom)) throw new SheetEditException(EditError.NothingToDo);
        var added = vertical ? target.Top < source.Top ? target with { Bottom = source.Top - 1 } : target with { Top = source.Bottom + 1 } : target.Left < source.Left ? target with { Right = source.Left - 1 } : target with { Left = source.Right + 1 };
        if (added.Top > added.Bottom || added.Left > added.Right) return;
        if (added.Bottom >= CellRef.MaxRows || added.Right >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
        LeaveArray(s, added);
        var backwards = vertical ? added.Top < source.Top : added.Left < source.Left;
        int length = vertical ? source.Rows : source.Columns, lines = vertical ? source.Columns : source.Rows, count = vertical ? added.Rows : added.Columns;
        for (var line = 0; line < lines; line++)
        {
            var cells = new Cell[length];
            var places = new CellRef[length];
            for (var i = 0; i < length; i++)
            {
                places[i] = vertical ? new CellRef(source.Top + i, source.Left + line) : new CellRef(source.Top + line, source.Left + i);
                cells[i] = CellAt(s, places[i].Row, places[i].Column);
            }
            var series = mode is FillMode.Copy or FillMode.FormatsOnly ? null : SeriesOf(s, cells, mode, length);
            for (var k = 0; k < count; k++)
            {
                // position in the endless series: …, -1 | 0 … length-1 | length, …
                var position = backwards ? -1 - k : length + k;
                var i = ((position % length) + length) % length;
                var at = vertical ? new CellRef(source.Top + position, source.Left + line) : new CellRef(source.Top + line, source.Left + position);
                var parts = mode switch { FillMode.FormatsOnly => PasteParts.Formats, FillMode.WithoutFormats => PasteParts.Formulas, _ => PasteParts.Formulas | PasteParts.Formats };
                if (vertical && s.Store.Properties(at.Row).Has(RowFlags.Filtered)) continue; // hidden by a filter: not meant
                CopyCell(s, cells[i], places[i].Row, s, at.Row, at.Column, parts);
                if (series?[i] is { } next && next(position) is var v && !v.IsEmpty) Put(s, at.Row, CellOf(s, at.Column, CellAt(s, at.Row, at.Column).Style, v));
            }
        }
        if (mode is not (FillMode.WithoutFormats or FillMode.FormatsOnly)) FillMerges(s, source, added, vertical, backwards);
        for (var at = 0; at < (vertical ? added.Rows : added.Columns) && mode != FillMode.FormatsOnly; at += length)
        {
            var piece = Math.Min(length, (vertical ? added.Rows : added.Columns) - at);
            var from = vertical ? source with { Bottom = source.Top + piece - 1 } : source with { Right = source.Left + piece - 1 };
            CopyItems(s, from, s, vertical ? new CellRef(added.Top + at, added.Left) : new CellRef(added.Top, added.Left + at), PasteParts.Validations | (mode == FillMode.WithoutFormats ? 0 : PasteParts.Rules));
        }
    });

    private void FillMerges(Worksheet s, CellRange source, CellRange added, bool vertical, bool backwards)
    {
        var inside = ((IEnumerable<CellRange>)s.Merges).Where(m => Covers(source, m)).ToArray();
        if (inside.Length == 0 || backwards) return;
        var list = new List<CellRange>();
        var length = vertical ? source.Rows : source.Columns;
        for (var by = length; by <= (vertical ? added.Rows : added.Columns); by += length)
            foreach (var m in inside) list.Add(vertical ? m with { Top = m.Top + by, Bottom = m.Bottom + by } : m with { Left = m.Left + by, Right = m.Right + by });
        SetMerges(s, Join(s.Merges.Where(m => !m.Intersects(added)), list.Where(m => Covers(added, m))));
    }

    /// <summary>Ctrl+D: the first row of a range into the others (a single row: the row above into it).</summary>
    public void FillDown(Worksheet s, CellRange range)
    {
        range = Limit(s, range);
        var first = range.Rows == 1 ? range.Top - 1 : range.Top;
        if (first < 0) return;
        Fill(s, new CellRange(first, range.Left, first, range.Right), new CellRange(first, range.Left, range.Bottom, range.Right), FillMode.Copy);
    }

    /// <summary>Ctrl+R: the first column of a range into the others.</summary>
    public void FillRight(Worksheet s, CellRange range)
    {
        range = Limit(s, range);
        var first = range.Columns == 1 ? range.Left - 1 : range.Left;
        if (first < 0) return;
        Fill(s, new CellRange(range.Top, first, range.Bottom, first), new CellRange(range.Top, first, range.Bottom, range.Right), FillMode.Copy);
    }

    private enum Piece : byte { Other, Blank, Number, Date, Time, Text, Name }

    /// <summary>For every cell of the source how it goes on (by position in the series), null = it repeats.</summary>
    private Func<int, CellValue>?[] SeriesOf(Worksheet s, Cell[] cells, FillMode mode, int length)
    {
        var result = new Func<int, CellValue>?[length];
        var kinds = new Piece[length];
        for (var i = 0; i < length; i++)
        {
            var c = cells[i];
            if (c.Extra != 0 && s.Extras[c.Extra].HasFormula) kinds[i] = Piece.Other;
            else if (c.Kind == CellKind.Blank) kinds[i] = Piece.Blank;
            else if (c.Kind == CellKind.Number) kinds[i] = _book.Styles.FormatOf(c.Style).Category switch { FormatCategory.Date => Piece.Date, FormatCategory.Time => Piece.Time, _ => Piece.Number };
            else if (c.Kind == CellKind.Text) kinds[i] = NameList(s.TextOf(c)) is not null ? Piece.Name : NumberIn(s.TextOf(c)) is not null ? Piece.Text : Piece.Other;
        }
        // neighbours of one kind are one series
        for (var from = 0; from < length;)
        {
            var to = from + 1;
            var members = new List<int> { from };
            // empty cells between stay empty and do not end a series
            for (var i = to; i < length && (kinds[i] == Piece.Blank || kinds[i] == kinds[from] && (kinds[from] is not (Piece.Text or Piece.Name) || SameSeries(s, cells[from], cells[i], kinds[from]))); i++)
            {
                if (kinds[i] == Piece.Blank) continue;
                members.Add(i);
                to = i + 1;
            }
            var n = members.Count;
            double[] Numbers() => [.. members.Select(i => cells[i].Number)];
            string[] Words() => [.. members.Select(i => s.TextOf(cells[i]))];
            var usual = mode is FillMode.Auto or FillMode.Series or FillMode.WithoutFormats;
            var next = kinds[from] switch
            {
                Piece.Number when mode == FillMode.Growth => Growth(Numbers()),
                Piece.Number when mode == FillMode.Linear || usual && (n > 1 || mode == FillMode.Series || length > 1) => Linear(Numbers(), 1),
                Piece.Time when usual => Linear(Numbers(), 1.0 / 24),
                Piece.Date when mode is not (FillMode.Linear or FillMode.Growth) => Dates(Numbers(), mode),
                Piece.Text when usual => Texts(Words()),
                Piece.Name when usual || mode is FillMode.Days or FillMode.Weekdays => NamesSeries(Words(), mode == FillMode.Weekdays),
                _ => null,
            };
            if (next is not null)
                for (var k = 0; k < n; k++)
                {
                    // which member of the series stands at a position in the whole source
                    var own = k;
                    result[members[k]] = position => next((int)Math.Floor((double)position / length) * n + own);
                }
            from = to;
        }
        return result;
    }

    private bool SameSeries(Worksheet s, in Cell a, in Cell b, Piece kind)
    {
        string x = s.TextOf(a), y = s.TextOf(b);
        if (kind == Piece.Name) return NameList(x, y) is not null;
        return NumberIn(x) is { } p && NumberIn(y) is { } q && p.Before == q.Before && p.After == q.After;
    }

    /// <summary>The straight line through the values (least squares, like Excel); one value goes on by <paramref name="step"/>.</summary>
    private static Func<int, CellValue> Linear(double[] v, double step)
    {
        if (v.Length == 1) return k => CellValue.Of(Clean(v[0] + k * step));
        double n = v.Length, mx = (n - 1) / 2, my = v.Average(), up = 0, down = 0;
        for (var i = 0; i < v.Length; i++)
        {
            up += (i - mx) * (v[i] - my);
            down += (i - mx) * (i - mx);
        }
        var slope = up / down;
        var exact = v.Length == 2 || v.Select((x, i) => Math.Abs(v[0] + i * (v[1] - v[0]) - x) < 1e-9 * Math.Max(1, Math.Abs(x))).All(x => x);
        return exact ? k => CellValue.Of(Clean(v[0] + k * (v[1] - v[0]))) : k => CellValue.Of(Clean(my + (k - mx) * slope));

        // 0.1 + 0.2 is meant to be 0.3
        static double Clean(double x) => double.Parse(x.ToString("G15", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>Every value the same number of times the one before (the best fit through several).</summary>
    private static Func<int, CellValue>? Growth(double[] v)
    {
        if (v.Any(x => x <= 0)) return null;
        double n = v.Length, mx = (n - 1) / 2, my = v.Average(Math.Log), up = 0, down = 0;
        for (var i = 0; i < v.Length; i++) (up, down) = (up + (i - mx) * (Math.Log(v[i]) - my), down + (i - mx) * (i - mx));
        var times = v.Length == 1 ? 1 : v.Length == 2 ? v[1] / v[0] : Math.Exp(up / down);
        var start = v.Length <= 2 ? v[0] : Math.Exp(my - mx * up / down);
        return k => start * Math.Pow(times, k) is var x && double.IsFinite(x) ? CellValue.Of(double.Parse(x.ToString("G15", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture)) : default;
    }

    private Func<int, CellValue>? Dates(double[] v, FillMode mode)
    {
        var first = SheetDates.FromSerial(v[0], _book.Date1904);
        if (first is not { } d) return Linear(v, 1);
        CellValue Of(DateTime t) => CellValue.Of(SheetDates.ToSerial(t, _book.Date1904));
        // months counted from the first date, so the 31st comes back after a short month
        CellValue Month(int by) => by + (d.Year * 12L) is > 0 and < 119988 ? Of(d.AddMonths(by)) : default;
        if (mode is FillMode.Months or FillMode.Years)
        {
            // several dates: each goes on for itself
            var by = mode == FillMode.Years ? 12 : 1;
            return k => SheetDates.FromSerial(v[((k % v.Length) + v.Length) % v.Length], _book.Date1904) is { } own && (int)Math.Floor((double)k / v.Length) * by is var months && months + own.Year * 12L is > 0 and < 119988 ? Of(own.AddMonths(months)) : default;
        }
        if (mode == FillMode.Weekdays)
            return k =>
            {
                var t = d;
                for (var i = Math.Abs(k); i > 0;)
                {
                    t = t.AddDays(Math.Sign(k));
                    if (t.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday)) i--;
                }
                return Of(t);
            };
        if (v.Length > 1 && mode != FillMode.Days && SheetDates.FromSerial(v[1], _book.Date1904) is { } second && v[1] != v[0])
        {
            var months = (second.Year - d.Year) * 12 + second.Month - d.Month;
            var regular = months != 0;
            for (var i = 0; i < v.Length && regular; i++) regular = SheetDates.ToSerial(d.AddMonths(i * months), _book.Date1904) == v[i];
            if (regular) return k => Month(k * months);
            // dates without a rule are repeated
            for (var i = 2; i < v.Length; i++)
                if (Math.Abs(v[i] - v[i - 1] - (v[1] - v[0])) > 1e-9) return null;
        }
        return Linear(v, 1);
    }

    /// <summary>"Item 7", "7 apples", "Q3": the number at the end, else at the start.</summary>
    private static (string Before, long Number, int Width, string After)? NumberIn(string t)
    {
        var from = t.Length;
        while (from > 0 && char.IsAsciiDigit(t[from - 1])) from--;
        if (from < t.Length) return t.Length - from <= 15 ? (t[..from], long.Parse(t.AsSpan(from), System.Globalization.CultureInfo.InvariantCulture), t[from] == '0' ? t.Length - from : 1, "") : null;
        var to = 0;
        while (to < t.Length && char.IsAsciiDigit(t[to])) to++;
        // "7 apples", "7." and "3rd" go on, "7kg" and "1st" of something else do not
        var after = t[to..];
        return to is > 0 and <= 15 && (after.Length == 0 || after[0] is ' ' or '.' || IsOrdinal(t.AsSpan(0, to), after)) ? ("", long.Parse(t.AsSpan(0, to), System.Globalization.CultureInfo.InvariantCulture), t[0] == '0' ? to : 1, t[to..]) : null;
    }

    private static string Ordinal(long n) => (n % 100) is >= 11 and <= 13 ? "th" : (n % 10) switch { 1 => "st", 2 => "nd", 3 => "rd", _ => "th" };

    private static bool IsOrdinal(ReadOnlySpan<char> number, string after) => after.Length >= 2 && (after.Length == 2 || after[2] == ' ') && long.TryParse(number, out var n) && after.StartsWith(Ordinal(n), StringComparison.Ordinal);

    private static Func<int, CellValue> Texts(string[] v)
    {
        var first = NumberIn(v[0])!.Value;
        var step = v.Length > 1 ? NumberIn(v[1])!.Value.Number - first.Number : 1;
        // quarters go round
        var quarter = first.After.Length == 0 && first.Number is >= 1 and <= 4 && first.Before.Trim().ToUpperInvariant() is "Q" or "QTR" or "QUARTER" or "KW." or "KW" or "KWARTAŁ" or "K";
        return k =>
        {
            var n = first.Number + k * step;
            if (quarter) n = ((n - 1) % 4 + 4) % 4 + 1;
            n = Math.Abs(n);
            var after = first.Before.Length == 0 && IsOrdinal(first.Number.ToString(System.Globalization.CultureInfo.InvariantCulture), first.After) ? Ordinal(n) + first.After[2..] : first.After;
            return CellValue.Of(first.Before + n.ToString(new string('0', first.Width), System.Globalization.CultureInfo.InvariantCulture) + after);
        };
    }

    /// <summary>The list of names holding all the texts ("mar" is Polish next to "sty" and English next to "Feb").</summary>
    private (string[] Names, int Index)? NameList(params ReadOnlySpan<string> texts)
    {
        foreach (var n in new[] { _book.Culture.Names, DateNames.English, DateNames.Polish })
            foreach (var list in new[] { n.Months, n.ShortMonths, n.Days, n.ShortDays, Dotted(n.ShortDays), Dotted(n.ShortMonths) })
            {
                var first = -1;
                foreach (var t in texts)
                {
                    var i = IndexIn(list, t);
                    if (first < 0) first = i;
                    if (i >= 0) continue;
                    first = -1;
                    break;
                }
                if (first >= 0) return (list, first);
            }
        return null;
    }

    /// <summary>"wt." as well as "wt".</summary>
    private static string[] Dotted(string[] names) => [.. names.Select(n => n.TrimEnd('.') + ".")];

    private static int IndexIn(string[] names, string t) => Array.FindIndex(names, x => string.Equals(x, t, StringComparison.CurrentCultureIgnoreCase));

    private Func<int, CellValue> NamesSeries(string[] v, bool workdays = false)
    {
        var (names, first) = (v.Length > 1 ? NameList(v[0], v[1]) : NameList(v[0]))!.Value;
        var step = v.Length > 1 ? IndexIn(names, v[1]) - first : 1;
        if (step == 0) step = v.Length > 1 ? 0 : 1;
        if (workdays && names.Length == 7)
        {
            // the week without its end; which names those are tells the place of Sunday
            var sunday = Array.FindIndex(names, x => x.StartsWith("nie", StringComparison.OrdinalIgnoreCase) || x.StartsWith("Sun", StringComparison.OrdinalIgnoreCase));
            string[] week = [.. Enumerable.Range(1, 5).Select(i => names[(sunday + i) % 7])];
            if (sunday >= 0 && IndexIn(week, v[0]) is >= 0 and var at) (names, first, step) = (week, at, v.Length > 1 && IndexIn(week, v[1]) is >= 0 and var second ? second - at : 1);
        }
        bool upper = v[0].Length > 1 && v[0] == v[0].ToUpperInvariant(), capital = char.IsUpper(v[0][0]);
        return k =>
        {
            var name = names[((first + k * step) % names.Length + names.Length) % names.Length];
            return CellValue.Of(upper ? name.ToUpperInvariant() : capital ? char.ToUpperInvariant(name[0]) + name[1..] : char.ToLowerInvariant(name[0]) + name[1..]);
        };
    }
}
