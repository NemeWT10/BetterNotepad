namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// A day of Excel's calendar, in which 1900 had a 29th of February. Counted by its number (1 = 1900-01-01) and known by year, month and
/// day, so that counting days and counting months both come out as in Excel, also before March 1900.
/// </summary>
internal readonly record struct Day(int Serial, int Year, int Month, int DayOfMonth) : IComparable<Day>
{
    public static Day Of(double serial, bool date1904)
    {
        var (y, m, d) = Dates.Parts(serial, date1904);
        return new Day((int)Math.Floor(serial) + (date1904 ? 1462 : 0), y, m, d);
    }

    public static Day Of(int year, int month, int day) => new((int)Dates.Serial(year, month, day, false), year, month, day);

    /// <summary>Months end where they really did: the functions stepping by months do not know the 29th of February 1900.</summary>
    public static int DaysIn(int year, int month) => DateTime.DaysInMonth(year, month);

    public bool IsLastOfMonth => DayOfMonth == DaysIn(Year, Month);

    /// <summary>The same day some months on; one the month does not have is its last. What lies before the calendar has numbers of 0 and less.</summary>
    public Day AddMonths(int months, bool endOfMonth = false)
    {
        var total = Year * 12 + Month - 1 + months;
        int year = total / 12, month = total % 12 + 1;
        if (year > 9999) throw new EvalError(CellError.Num);
        var last = DaysIn(year, month);
        var day = endOfMonth ? last : Math.Min(DayOfMonth, last);
        return year < 1900 ? new Day((new DateTime(year, month, day) - new DateTime(1899, 12, 31)).Days, year, month, day) : Of(year, month, day);
    }

    public double Number(bool date1904) => Serial - (date1904 ? 1462 : 0);

    public int CompareTo(Day other) => Serial.CompareTo(other.Serial);

    public static double operator -(Day a, Day b) => a.Serial - b.Serial;
    public static bool operator <(Day a, Day b) => a.Serial < b.Serial;
    public static bool operator >(Day a, Day b) => a.Serial > b.Serial;
    public static bool operator <=(Day a, Day b) => a.Serial <= b.Serial;
    public static bool operator >=(Day a, Day b) => a.Serial >= b.Serial;
}
