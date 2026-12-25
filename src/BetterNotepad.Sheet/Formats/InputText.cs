using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Formats;

/// <summary>A value as it stands in the formula bar: what the user would type to get it.</summary>
internal static class InputText
{
    public static string For(in CellValue value, NumberFormat format, bool quoted, SheetCulture culture, bool date1904)
    {
        switch (value.Kind)
        {
            case ValueKind.Text: return quoted ? "'" + value.Text : value.Text;
            case ValueKind.Bool: return value.Bool ? culture.True : culture.False;
            case ValueKind.Error: return CellValue.ErrorText(value.Error, culture.PolishTerms);
            case ValueKind.Number: break;
            default: return "";
        }
        var v = value.Number;
        if (format.IsDate && v >= 0 && v + (date1904 ? 1462 : 0) <= SheetDates.MaxSerial)
        {
            var day = Math.Floor(v);
            var time = NumberFormats.Get(culture.LongTime).Format(v, culture, date1904).Text;
            if (day == 0 && v != 0) return time;
            var date = NumberFormats.Get(culture.ShortDate).Format(day, culture, date1904).Text;
            return v == day ? date : date + " " + time;
        }
        return format.IsPercent ? Number(v, culture, 2) + "%" : Number(v, culture);
    }

    /// <summary>All 15 digits; scientific only for very large and very small numbers. <paramref name="shift"/>: times ten to this power.</summary>
    public static string Number(double v, SheetCulture culture, int shift = 0)
    {
        if (v == 0) return "0";
        Span<byte> room = stackalloc byte[DecimalDigits.Size];
        var d = new DecimalDigits(Math.Abs(v), room);
        d.Shift(shift);
        var sb = new StringBuilder(24);
        if (v < 0) sb.Append('-');
        if (d.Exp is > 20 or < -8)
        {
            var e = d.Exp - 1;
            sb.Append((char)('0' + d.At(e)));
            if (d.Count > 1) sb.Append(culture.DecimalSeparator);
            for (var i = 1; i < d.Count; i++) sb.Append((char)('0' + d.At(e - i)));
            return sb.Append(e < 0 ? "E-" : "E+").Append(Math.Abs(e).ToString("00", CultureInfo.InvariantCulture)).ToString();
        }
        for (var p = Math.Max(0, d.Exp - 1); p >= 0; p--) sb.Append((char)('0' + d.At(p)));
        if (d.Decimals > 0) sb.Append(culture.DecimalSeparator);
        for (var p = 1; p <= d.Decimals; p++) sb.Append((char)('0' + d.At(-p)));
        return sb.ToString();
    }
}
