namespace BetterNotepad.Sheet.Formulas;

/// <summary>Day counting of the five bases used by YEARFRAC and the securities functions.</summary>
internal static class DayCount
{
    public static double Days360(DateTime a, DateTime b, bool european)
    {
        int d1 = a.Day, d2 = b.Day;
        if (european)
        {
            d1 = Math.Min(d1, 30);
            d2 = Math.Min(d2, 30);
        }
        else
        {
            var lastOfFebruary1 = a.Month == 2 && d1 == DateTime.DaysInMonth(a.Year, 2);
            if (lastOfFebruary1 && b.Month == 2 && d2 == DateTime.DaysInMonth(b.Year, 2)) d2 = 30;
            if (d2 == 31 && d1 >= 30) d2 = 30;
            if (d1 == 31 || lastOfFebruary1) d1 = 30;
        }
        return (b.Year - a.Year) * 360 + (b.Month - a.Month) * 30 + d2 - d1;
    }

    /// <summary>The American count of the function DAYS360, which treats the end of February a little differently.</summary>
    public static double Days360Function(DateTime a, DateTime b)
    {
        int d1 = a.Day, d2 = b.Day;
        if (d1 == DateTime.DaysInMonth(a.Year, a.Month)) d1 = 30;
        if (d2 == 31 && d1 >= 30) d2 = 30;
        return (b.Year - a.Year) * 360 + (b.Month - a.Month) * 30 + d2 - d1;
    }

    /// <summary>Days between two dates as the basis counts them.</summary>
    public static double Days(DateTime a, DateTime b, int basis) => basis switch
    {
        0 => Days360(a, b, false),
        4 => Days360(a, b, true),
        _ => (b - a).TotalDays,
    };

    public static double YearLength(DateTime a, DateTime b, int basis)
    {
        if (basis is 0 or 2 or 4) return 360;
        if (basis == 3) return 365;
        // Actual / actual: the year's own length within a year, the average of the years spanned otherwise.
        if (b.Year == a.Year) return DateTime.IsLeapYear(a.Year) ? 366 : 365;
        if (b.Year == a.Year + 1 && (b.Month < a.Month || b.Month == a.Month && b.Day <= a.Day))
        {
            for (var y = a.Year; y <= b.Year; y++)
            {
                if (!DateTime.IsLeapYear(y)) continue;
                var leap = new DateTime(y, 2, 29);
                if (leap >= a && leap <= b) return 366;
            }
            return 365;
        }
        double total = 0;
        for (var y = a.Year; y <= b.Year; y++) total += DateTime.IsLeapYear(y) ? 366 : 365;
        return total / (b.Year - a.Year + 1);
    }

    public static double Fraction(DateTime a, DateTime b, int basis)
    {
        if (a > b) (a, b) = (b, a);
        return a == b ? 0 : Days(a, b, basis) / YearLength(a, b, basis);
    }
}

internal static partial class FunctionLibrary
{
    private static double Serial(Evaluator ev, in CellValue v)
    {
        var d = ev.Number(v);
        return d >= 0 && d < 2958466 ? d : throw new EvalError(CellError.Num);
    }

    private static double Day(Evaluator ev, Operand[] a, int i) => Math.Floor(Serial(ev, ev.Single(a[i])));

    private static DateTime Date(Evaluator ev, Operand[] a, int i) => Dates.ToDate(Day(ev, a, i), ev.Date1904);

    private static double AddMonths(Evaluator ev, double serial, int months, bool endOfMonth)
    {
        var (y, m, d) = Dates.Parts(serial, ev.Date1904);
        var total = (long)y * 12 + m - 1 + months;
        Args.Require(total is >= 22800 and < 120000);
        int year = (int)(total / 12), month = (int)(total % 12) + 1;
        var last = DateTime.DaysInMonth(year, month);
        return Dates.Serial(year, month, endOfMonth ? last : Math.Min(d, last), ev.Date1904);
    }

    /// <summary>Which weekdays are free, indexed Sunday = 0.</summary>
    private static bool[] Weekend(Evaluator ev, Operand[] a, int i)
    {
        var free = new bool[7];
        if (!a.Has(i)) { free[0] = free[6] = true; return free; }
        var v = ev.Single(a[i]);
        if (v.Kind == ValueKind.Text)
        {
            var s = v.Text;
            Args.Require(s.Length == 7 && s.All(c => c is '0' or '1'), CellError.Value);
            // The text runs Monday to Sunday.
            for (var k = 0; k < 7; k++) free[(k + 1) % 7] = s[k] == '1';
            return free;
        }
        var n = (int)ev.Number(v);
        if (n is >= 1 and <= 7) { free[(n + 5) % 7] = true; free[(n + 6) % 7] = true; }
        else if (n is >= 11 and <= 17) free[n - 11] = true;
        else throw new EvalError(CellError.Num);
        return free;
    }

    private static HashSet<double> Holidays(Evaluator ev, Operand[] a, int i)
    {
        var days = new HashSet<double>();
        if (a.Has(i))
            ev.Each(a[i], v =>
            {
                if (v.Kind != ValueKind.Empty) days.Add(Math.Floor(Serial(ev, v)));
            });
        return days;
    }

    private static Operand NetworkDays(Evaluator ev, Operand[] a, int holidaysAt, bool[] free)
    {
        double from = Day(ev, a, 0), to = Day(ev, a, 1);
        var sign = 1;
        if (from > to) { (from, to) = (to, from); sign = -1; }
        var holidays = Holidays(ev, a, holidaysAt);
        var working = free.Count(f => !f);
        var weeks = Math.Floor((to - from + 1) / 7);
        var n = weeks * working;
        for (var d = from + weeks * 7; d <= to; d++)
            if (!free[Dates.DayOfWeek(d, ev.Date1904)]) n++;
        foreach (var h in holidays)
            if (h >= from && h <= to && !free[Dates.DayOfWeek(h, ev.Date1904)]) n--;
        return sign * n;
    }

    private static Operand WorkDay(Evaluator ev, Operand[] a, int holidaysAt, bool[] free)
    {
        var day = Day(ev, a, 0);
        var n = Math.Truncate(ev.Num(a, 1));
        Args.Require(Math.Abs(n) < 3_000_000);
        Args.Require(free.Any(f => !f), CellError.Value);
        var holidays = Holidays(ev, a, holidaysAt);
        var step = Math.Sign(n);
        for (var left = Math.Abs(n); left > 0;)
        {
            day += step;
            Args.Require(day >= 0 && day < 2958466);
            if (!free[Dates.DayOfWeek(day, ev.Date1904)] && !holidays.Contains(day)) left--;
        }
        return day;
    }

    /// <summary>ISO week by Excel's weekdays, which are one off before March 1900.</summary>
    private static int IsoWeek(Evaluator ev, double serial)
    {
        serial = Math.Floor(serial);
        var thursday = serial - (Dates.DayOfWeek(serial, ev.Date1904) + 6) % 7 + 3;
        if (thursday < 1 && !ev.Date1904) return 52;
        return (int)((thursday - Dates.Serial(Dates.Parts(thursday, ev.Date1904).Year, 1, 1, ev.Date1904)) / 7) + 1;
    }

    static partial void RegisterDates()
    {
        Fn("NOW", 0, 0, "S", (ev, _) => Dates.FromDate(ev.Options.Clock(), ev.Date1904), isVolatile: true);
        Fn("TODAY", 0, 0, "S", (ev, _) => Math.Floor(Dates.FromDate(ev.Options.Clock(), ev.Date1904)), isVolatile: true);
        Scalar("DATE", 3, 3, (ev, a) =>
        {
            int y = ev.Int(a, 0), m = ev.Int(a, 1), d = ev.Int(a, 2);
            if (y is >= 0 and < 1900) y += 1900;
            Args.Require(y is >= 1900 and <= 9999 && Math.Abs(m) < 1_000_000 && Math.Abs(d) < 10_000_000);
            var serial = Dates.Serial(y, m, d, ev.Date1904);
            return serial >= 0 && serial < 2958466 ? serial : CellError.Num;
        });
        Scalar("TIME", 3, 3, (ev, a) =>
        {
            double h = ev.Int(a, 0), m = ev.Int(a, 1), s = ev.Int(a, 2);
            Args.Require(Math.Abs(h) < 32768 && Math.Abs(m) < 32768 && Math.Abs(s) < 32768);
            var seconds = h * 3600 + m * 60 + s;
            return seconds < 0 ? CellError.Num : seconds % 86400 / 86400;
        });
        Scalar("YEAR", 1, 1, (ev, a) => Dates.Parts(Serial(ev, a[0].Value), ev.Date1904).Year);
        Scalar("MONTH", 1, 1, (ev, a) => Dates.Parts(Serial(ev, a[0].Value), ev.Date1904).Month);
        Scalar("DAY", 1, 1, (ev, a) => Dates.Parts(Serial(ev, a[0].Value), ev.Date1904).Day);
        Scalar("HOUR", 1, 1, (ev, a) => (int)(Seconds(ev, a) / 3600));
        Scalar("MINUTE", 1, 1, (ev, a) => (int)(Seconds(ev, a) / 60 % 60));
        Scalar("SECOND", 1, 1, (ev, a) => (int)(Seconds(ev, a) % 60));
        Scalar("DATEVALUE", 1, 1, (ev, a) =>
            a[0].Value.Kind == ValueKind.Text && Values.TryParseDateTime(a[0].Value.Text, ev.Options, ev.Date1904, out var d) ? Math.Floor(d) : CellError.Value);
        Scalar("TIMEVALUE", 1, 1, (ev, a) =>
            a[0].Value.Kind == ValueKind.Text && Values.TryParseDateTime(a[0].Value.Text, ev.Options, ev.Date1904, out var d) ? d - Math.Floor(d) : CellError.Value);
        Scalar("WEEKDAY", 1, 2, (ev, a) =>
        {
            var sunday = Dates.DayOfWeek(Serial(ev, a[0].Value), ev.Date1904);
            var type = ev.Int(a, 1, 1);
            if (type == 1 || type == 17) return sunday + 1;
            if (type == 2 || type == 11) return (sunday + 6) % 7 + 1;
            if (type == 3) return (sunday + 6) % 7;
            return type is >= 12 and <= 16 ? (sunday - (type - 10) + 7) % 7 + 1 : CellError.Num;
        });
        Scalar("WEEKNUM", 1, 2, (ev, a) =>
        {
            var serial = Math.Floor(Serial(ev, a[0].Value));
            var type = ev.Int(a, 1, 1);
            var (year, month, day) = Dates.Parts(serial, ev.Date1904);
            var date = new DateTime(year, month, 1).AddDays(day - 1);
            if (type == 21) return IsoWeek(ev, serial);
            if (serial == 0 && !ev.Date1904) return 0;
            var first = type switch { 1 or 17 => 0, 2 or 11 => 1, >= 12 and <= 16 => type - 10, _ => throw new EvalError(CellError.Num) };
            var january = new DateTime(date.Year, 1, 1);
            var offset = ((int)january.DayOfWeek - first + 7) % 7;
            return (date.DayOfYear + offset - 1) / 7 + 1;
        });
        Scalar("ISOWEEKNUM", 1, 1, (ev, a) => IsoWeek(ev, Serial(ev, a[0].Value)));
        Scalar("DAYS", 2, 2, (ev, a) => Math.Floor(Serial(ev, a[0].Value)) - Math.Floor(Serial(ev, a[1].Value)));
        Scalar("DAYS360", 2, 3, (ev, a) => ev.Flag(a, 2) ? DayCount.Days360(Date(ev, a, 0), Date(ev, a, 1), true) : DayCount.Days360Function(Date(ev, a, 0), Date(ev, a, 1)));
        Scalar("EDATE", 2, 2, (ev, a) => AddMonths(ev, Day(ev, a, 0), (int)ev.Num(a, 1), false));
        Scalar("EOMONTH", 2, 2, (ev, a) => AddMonths(ev, Day(ev, a, 0), (int)ev.Num(a, 1), true));
        Scalar("DATEDIF", 3, 3, (ev, a) =>
        {
            double from = Day(ev, a, 0), to = Day(ev, a, 1);
            Args.Require(from <= to);
            var (y1, m1, d1) = Dates.Parts(from, ev.Date1904);
            var (y2, m2, d2) = Dates.Parts(to, ev.Date1904);
            var months = (y2 - y1) * 12 + m2 - m1 - (d2 < d1 ? 1 : 0);
            switch (ev.Str(a, 2).ToUpperInvariant())
            {
                case "Y": return months / 12;
                case "M": return months;
                case "D": return to - from;
                case "YM": return months % 12;
                case "MD":
                {
                    if (d2 >= d1) return d2 - d1;
                    var (year, month) = m2 == 1 ? (y2 - 1, 12) : (y2, m2 - 1);
                    return to - Dates.Serial(year, month, d1, ev.Date1904);
                }
                case "YD":
                {
                    var year = m2 > m1 || m2 == m1 && d2 >= d1 ? y2 : y2 - 1;
                    return to - Dates.Serial(year, m1, d1, ev.Date1904);
                }
                default: return CellError.Num;
            }
        });
        Scalar("YEARFRAC", 2, 3, (ev, a) =>
        {
            var basis = ev.Int(a, 2);
            Args.Require(basis is >= 0 and <= 4);
            return DayCount.Fraction(Date(ev, a, 0), Date(ev, a, 1), basis);
        });
        Fn("NETWORKDAYS", 2, 3, "SSR", (ev, a) => NetworkDays(ev, a, 2, Weekend(ev, [], 0)));
        Fn("NETWORKDAYS.INTL", 2, 4, "SSWR", (ev, a) => NetworkDays(ev, a, 3, Weekend(ev, a, 2)));
        Fn("WORKDAY", 2, 3, "SSR", (ev, a) => WorkDay(ev, a, 2, Weekend(ev, [], 0)));
        Fn("WORKDAY.INTL", 2, 4, "SSWR", (ev, a) => WorkDay(ev, a, 3, Weekend(ev, a, 2)));
    }

    private static double Seconds(Evaluator ev, Operand[] a)
    {
        var d = Serial(ev, a[0].Value);
        return Math.Floor((d - Math.Floor(d)) * 86400 + 0.5) % 86400;
    }
}
