using System.Globalization;

namespace BetterNotepad.Sheet.Editing;

/// <summary>
/// A text read as a number both ways: with the comma and with the point as the decimal sign. When only one works, or both give the
/// same, the text says itself what it means; "1,234" does not.
/// </summary>
internal sealed record NumberText(double? Comma, double? Point, InputKind Kind, string? Currency, bool CurrencyBehind, bool CommaGrouped, bool PointGrouped, int CommaDecimals, int PointDecimals)
{
    private static readonly string[] Currencies = ["zł", "PLN", "€", "EUR", "$", "USD", "£", "GBP", "¥", "JPY", "CHF", "Kč", "CZK", "kr", "SEK", "NOK", "DKK", "₴", "UAH", "Ft", "HUF"];

    public static NumberText? Read(string text, SheetCulture culture)
    {
        var s = text.Replace('\u00A0', ' ').Replace('\u202F', ' ').Replace('\u2009', ' ').Trim();
        if (s.Length is 0 or > 40) return null;
        bool negative = false, percent = false, behind = false;
        string? currency = null;
        if (s.Length > 2 && s[0] == '(' && s[^1] == ')')
        {
            negative = true;
            s = s[1..^1].Trim();
        }
        for (var again = true; again && s.Length > 0;)
        {
            again = false;
            if (!negative && s[0] is '-' or '\u2212' && s.Length > 1)
            {
                negative = again = true;
                s = s[1..].TrimStart();
            }
            else if (!negative && s[^1] is '-' or '\u2212' && s.Length > 1) // "12,50-" of accounting programs
            {
                negative = again = true;
                s = s[..^1].TrimEnd();
            }
            else if (s[0] == '+' && s.Length > 1)
            {
                s = s[1..].TrimStart();
                again = true;
            }
            else if (!percent && s[^1] == '%')
            {
                percent = again = true;
                s = s[..^1].TrimEnd();
            }
            else if (currency is null)
                foreach (var c in Currencies.Prepend(culture.Currency))
                {
                    if (c.Length == 0) continue;
                    if (s.EndsWith(c, StringComparison.OrdinalIgnoreCase)) (currency, behind, s, again) = (c, true, s[..^c.Length].TrimEnd(), true);
                    else if (s.StartsWith(c, StringComparison.OrdinalIgnoreCase)) (currency, s, again) = (c, s[c.Length..].TrimStart(), true);
                    else continue;
                    break;
                }
        }
        if (s.Length == 0 || !(char.IsAsciiDigit(s[0]) || (s[0] is ',' or '.' && s.Length > 1)) || !char.IsAsciiDigit(s[^1])) return null;
        var digits = s.Count(char.IsAsciiDigit);
        // a code, not a number: 00123, an account number
        if (digits > 15 || (s.Length > 1 && s[0] == '0' && char.IsAsciiDigit(s[1]))) return null;
        double? comma = One(s, ',', '.', out var cd, out var g1), point = One(s, '.', ',', out var pd, out var g2);
        if (comma is null && point is null) return null;
        var by = (negative ? -1 : 1) * (percent ? 0.01 : 1);
        return new NumberText(By(comma, by), By(point, by), percent ? InputKind.Percent : currency is not null ? InputKind.Currency : InputKind.Number, currency, behind, g1, g2, cd, pd);
    }

    /// <summary>0.07 and not 0.07000000000000001.</summary>
    private static double? By(double? v, double by) => v is null ? null : by is 1 ? v : Math.Round(v.Value * by, 15) is var r && Math.Abs(r) < 1e15 ? double.Parse(r.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) : r;

    private static double? One(string s, char point, char group, out int decimals, out bool grouped)
    {
        decimals = 0;
        grouped = false;
        var at = s.IndexOf(point);
        if (at >= 0 && s.IndexOf(point, at + 1) >= 0) return null;
        var whole = at < 0 ? s : s[..at];
        var rest = at < 0 ? "" : s[(at + 1)..];
        foreach (var c in rest)
            if (!char.IsAsciiDigit(c)) return null;
        decimals = rest.Length;
        // thousands: one kind of separator, three digits each
        char? used = null;
        int run = 0, groups = 0;
        foreach (var c in whole)
        {
            if (char.IsAsciiDigit(c))
            {
                run++;
                continue;
            }
            if (c != group && c is not (' ' or '\'')) return null;
            if (used is not null && used != c || (groups == 0 ? run is 0 or > 3 : run != 3)) return null;
            used = c;
            groups++;
            run = 0;
        }
        if (groups > 0 && run != 3) return null;
        grouped = groups > 0;
        return double.TryParse(string.Concat(whole.Where(char.IsAsciiDigit)) + (rest.Length > 0 ? "." + rest : ""), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    private int Decimals(double value) => Comma == value || Point is null ? CommaDecimals : PointDecimals;

    private bool Grouped(double value) => Comma == value || Point is null ? CommaGrouped : PointGrouped;

    public int? BuiltIn(double value, SheetCulture culture)
    {
        var decimals = Decimals(value) > 0;
        return Kind switch
        {
            InputKind.Percent => decimals ? 10 : 9, InputKind.Currency when string.Equals(Currency, culture.Currency, StringComparison.OrdinalIgnoreCase) => decimals ? 8 : 6,
            InputKind.Number when Grouped(value) => decimals ? 4 : 3, _ => null,
        };
    }

    public string? Format(double value, SheetCulture culture)
    {
        if (Kind != InputKind.Currency || BuiltIn(value, culture) is not null) return null;
        var number = Decimals(value) > 0 ? "#,##0.00" : "#,##0";
        return CurrencyBehind ? $"{number}\\ \"{Currency}\"" : $"\"{Currency}\"{number}";
    }
}

/// <summary>A full date read both ways: 03/04/2026 as the 3rd of April and as March the 4th.</summary>
internal sealed record DateText(DateTime? DayFirst, DateTime? MonthFirst)
{
    public static DateText? Read(string text, SheetCulture culture)
    {
        var s = text.Trim();
        if (s.Length is < 8 or > 40 || s.Contains(':')) return null;
        DateTime? One(DateOrder order) => InputParser.Parse(s, NumberFormats.Get("General"), culture with { Order = order }, careful: true) is { Kind: InputKind.Date } p ? SheetDates.FromSerial(p.Value.Number) : null;
        var day = One(DateOrder.DayMonthYear);
        var month = s.Contains('.') ? null : One(DateOrder.MonthDayYear); // dots are only used with the day first
        return day is null && month is null ? null : new DateText(day, month);
    }
}
