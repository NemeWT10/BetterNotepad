namespace BetterNotepad.Sheet;

/// <summary>Dates as numbers: days since 1900 with Excel's extra 29 February 1900, or since 1904.</summary>
public static class SheetDates
{
    public const double MaxSerial = 2958465;

    public static double ToSerial(DateTime t, bool date1904 = false)
    {
        if (date1904) return (t - new DateTime(1904, 1, 1)).TotalDays;
        var days = (t - new DateTime(1899, 12, 31)).TotalDays;
        return days >= 60 ? days + 1 : days;
    }

    /// <summary>Null for a number that is no date. The day that never was (60) gives the 1st of March 1900.</summary>
    public static DateTime? FromSerial(double serial, bool date1904 = false)
    {
        if (!double.IsFinite(serial) || serial < 0 || serial >= MaxSerial + 1) return null;
        var ms = Math.Round(serial * 86400000);
        if (date1904) return new DateTime(1904, 1, 1).AddMilliseconds(ms);
        return new DateTime(1899, 12, 31).AddMilliseconds(serial >= 60 ? ms - 86400000 : ms);
    }
}
