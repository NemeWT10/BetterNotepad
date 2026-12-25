using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Formats;

/// <summary>Numbers without a format: up to 11 characters, fewer in a narrow cell, scientific when that is not enough.</summary>
internal static class GeneralFormat
{
    public const int MaxChars = 11;

    /// <summary>
    /// The number in at most <paramref name="width"/> characters (decimal point included, minus sign not). Null when even the
    /// scientific form needs more: the cell shows ####.
    /// </summary>
    public static string? Format(double value, int width, string separator)
    {
        if (value == 0) return "0";
        var negative = value < 0;
        Span<byte> room = stackalloc byte[DecimalDigits.Size];
        var d = new DecimalDigits(Math.Abs(value), room);
        width = Math.Min(width, MaxChars);
        if (width < 1) return null;
        var intDigits = Math.Max(1, d.Exp);
        if (d.Exp <= -4 && d.Decimals + 2 > MaxChars) return Scientific(value, width, separator); // 0.0000123456: too small for its digits
        if (intDigits > width || d.Exp > MaxChars) return Scientific(value, width, separator);
        d.Round(Math.Max(0, width - intDigits - 1));
        if (d.IsZero) return Math.Abs(value) < 0.5 && d.Exp == 0 && width >= 5 && Scientific(value, width, separator) is { } s ? s : "0";
        var sb = new StringBuilder(16);
        if (negative) sb.Append('-');
        for (var p = Math.Max(0, d.Exp - 1); p >= 0; p--) sb.Append((char)('0' + d.At(p)));
        if (d.Decimals > 0)
        {
            sb.Append(separator);
            for (var p = 1; p <= d.Decimals; p++) sb.Append((char)('0' + d.At(-p)));
        }
        return sb.ToString();
    }

    private static string? Scientific(double value, int width, string separator)
    {
        Span<byte> room = stackalloc byte[DecimalDigits.Size];
        var d = new DecimalDigits(Math.Abs(value), room);
        var tail = Math.Abs(d.Exp - 1) >= 100 ? 5 : 4; // E+dd
        // digits after the point: five at most
        var decimals = Math.Min(5, width - 1 - tail - 1);
        if (width < 1 + tail) return null;
        decimals = Math.Max(0, decimals);
        d.Round(-(d.Exp - 1) + decimals);
        var e = d.Exp - 1;
        var sb = new StringBuilder(16);
        if (value < 0) sb.Append('-');
        sb.Append((char)('0' + d.At(e)));
        if (d.Count > 1)
        {
            sb.Append(separator);
            for (var i = 1; i < d.Count; i++) sb.Append((char)('0' + d.At(e - i)));
        }
        sb.Append(e < 0 ? "E-" : "E+").Append(Math.Abs(e).ToString("00", CultureInfo.InvariantCulture));
        return sb.ToString();
    }
}
