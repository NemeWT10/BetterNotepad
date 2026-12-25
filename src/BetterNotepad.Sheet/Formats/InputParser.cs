using System.Globalization;

namespace BetterNotepad.Sheet;

/// <summary>What typed text was taken for.</summary>
public enum InputKind : byte { Text, Number, Percent, Currency, Date, Time, Fraction, Scientific, Boolean, Error, Formula }

/// <summary>What typed text means: a value, and the format Excel would give a cell that has none.</summary>
public readonly record struct ParsedInput(CellValue Value, int? BuiltInFormat = null, string? Format = null, bool QuotePrefix = false)
{
    /// <summary>Starts like a formula (the caller has to translate it).</summary>
    public bool IsFormula { get; init; }

    public InputKind Kind { get; init; }

    /// <summary>Text that Excel would have changed into this; it was kept as typed because the change would lose something.</summary>
    public InputKind KeptFrom { get; init; }
}

/// <summary>
/// Understands typed text with the regional settings: numbers with thousands, percent, money, dates and times in many forms, fractions,
/// scientific numbers, TRUE / PRAWDA, errors. Everything else is text. The careful way (the usual one here) keeps what a number or date
/// would silently change: 00123, account numbers, 1-2, 3.4, 1E5; Excel's own way takes everything it can.
/// </summary>
public static class InputParser
{
    /// <summary><paramref name="format"/> = the cell's present format ("@" keeps everything as text, percent formats multiply typed numbers, a chosen date or number format asks for one).</summary>
    public static ParsedInput Parse(string text, NumberFormat format, SheetCulture culture, bool date1904 = false, DateTime? today = null, bool careful = false)
    {
        if (text.Length == 0) return default;
        if (text[0] == '\'') return new ParsedInput(CellValue.Of(text[1..]), QuotePrefix: true);
        if (format.IsText) return new ParsedInput(CellValue.Of(text));
        if (text.Length > 1 && text[0] == '=') return new ParsedInput(CellValue.Of(text)) { IsFormula = true, Kind = InputKind.Formula };
        var s = text.Trim();
        if (s.Length is 0 or > 64) return new ParsedInput(CellValue.Of(text));
        if (Word(s, culture) is { } word) return new ParsedInput(word) { Kind = word.IsError ? InputKind.Error : InputKind.Boolean };
        var found = (format.Category is FormatCategory.General or FormatCategory.Date or FormatCategory.Time ? null : BareFraction(s)) ?? Number(s, culture, careful) ?? Date(s, culture, date1904, today ?? DateTime.Today, careful);
        if (found is { } p)
        {
            p = p with { Kind = p.Format is null ? KindOf(p.BuiltInFormat) : InputKind.Currency };
            if (careful && p.BuiltInFormat == 15) p = p with { BuiltInFormat = 14 }; // the year was typed in full: 12.03.2026, not 12.mar.26
            if (careful && format.IsGeneral && !Keeps(s, p.Kind, culture)) return new ParsedInput(CellValue.Of(text), QuotePrefix: true) { KeptFrom = p.Kind };
            // a percent cell takes 5 as 5 % and 0.05 as 5 %, but "5%" as it is
            if (format.IsPercent && p.Kind == InputKind.Number && Math.Abs(p.Value.Number) >= 1) return p with { Value = CellValue.Of(p.Value.Number / 100) };
            return p;
        }
        // "-A1", "+B2*3" are formulas, "-" and "+48 …" are not
        if (text[0] is '+' or '-' && text.Length > 1 && (char.IsAsciiLetter(text[1]) || text[1] is '(' or '$') && text.Any(char.IsAsciiLetter) && LooksLikeFormula(text)) return new ParsedInput(CellValue.Of(text)) { IsFormula = true, Kind = InputKind.Formula };
        return new ParsedInput(CellValue.Of(text));
    }

    private static InputKind KindOf(int? format) => format switch
    {
        9 or 10 => InputKind.Percent, 6 or 8 => InputKind.Currency, 11 => InputKind.Scientific, 12 or 13 => InputKind.Fraction, >= 14 and <= 17 or 22 => InputKind.Date, >= 18 and <= 21 or >= 45 and <= 47 => InputKind.Time, _ => InputKind.Number,
    };

    /// <summary>True when the cell will still show what was typed (at most with another date form or separators).</summary>
    private static bool Keeps(string s, InputKind kind, SheetCulture c)
    {
        switch (kind)
        {
            case InputKind.Scientific: return false; // 1E5 is as often a part number
            case InputKind.Date:
                // a full date: day, month and a year of four digits
                int groups = 0, longest = 0;
                for (var i = 0; i < s.Length;)
                {
                    if (s[i] == ':') break; // the time
                    if (!char.IsLetterOrDigit(s[i]))
                    {
                        i++;
                        continue;
                    }
                    var from = i;
                    while (i < s.Length && char.IsLetterOrDigit(s[i]) && char.IsDigit(s[i]) == char.IsDigit(s[from])) i++;
                    groups++;
                    if (char.IsDigit(s[from])) longest = Math.Max(longest, i - from);
                }
                return groups >= 3 && longest == 4;
            case InputKind.Number:
                if (s[0] == '(') return false;
                var digits = s.TrimStart('-', '+', '\u2212', ' ');
                if (digits.Length > 1 && digits[0] == '0' && char.IsAsciiDigit(digits[1])) return false;
                var point = digits.IndexOf(c.DecimalSeparator, StringComparison.Ordinal);
                return digits.AsSpan(0, point < 0 ? digits.Length : point).Count('0', '9') + (point < 0 ? 0 : digits.AsSpan(point).TrimEnd('0').Count('0', '9')) <= 15;
            case InputKind.Time: return !s.EndsWith(':');
            default: return true;
        }
    }

    private static int Count(this ReadOnlySpan<char> s, char from, char to)
    {
        var n = 0;
        foreach (var c in s)
            if (c >= from && c <= to) n++;
        return n;
    }

    /// <summary>A bracket pair or a cell address behind the sign.</summary>
    private static bool LooksLikeFormula(string s)
    {
        if (s[1] is '$' || (s.Contains('(') && s.Contains(')'))) return true;
        var end = 1;
        while (end < s.Length && char.IsAsciiLetterOrDigit(s[end])) end++;
        return CellRef.Parse(s.AsSpan(1, end - 1)) is not null;
    }

    private static CellValue? Word(string s, SheetCulture c)
    {
        if (Is("TRUE") || (c.PolishTerms && Is("PRAWDA"))) return CellValue.True;
        if (Is("FALSE") || (c.PolishTerms && Is("FAŁSZ"))) return CellValue.False;
        return s[0] == '#' && CellValue.ParseError(s.ToUpperInvariant()) is { } e ? CellValue.Of(e) : null;

        bool Is(string w) => string.Equals(s, w, StringComparison.OrdinalIgnoreCase);
    }

    // ───────────── numbers ─────────────

    /// <summary>"1/2" where numbers are expected is a half and no date.</summary>
    private static ParsedInput? BareFraction(string s)
    {
        var negative = s[0] == '-';
        return s.Contains('/') && !s.Contains(' ') ? Fraction("0 " + (negative ? s[1..] : s), negative) : null;
    }

    private static ParsedInput? Number(string s, SheetCulture c, bool careful)
    {
        bool negative = false, percent = false, money = false, signed = false, euro = false;
        if (s.Length > 2 && s[0] == '(' && s[^1] == ')')
        {
            negative = true;
            s = s[1..^1].Trim();
        }
        // signs, percent and currency in any reasonable order
        for (var changed = true; changed && s.Length > 0;)
        {
            changed = false;
            if (s[0] is '-' or '+' or '\u2212' && !signed)
            {
                signed = true;
                if (s[0] != '+') negative = !negative;
                s = s[1..].TrimStart();
                changed = true;
            }
            if (!percent && s.Length > 1 && (s[0] == '%' || s[^1] == '%'))
            {
                percent = true;
                s = (s[0] == '%' ? s[1..] : s[..^1]).Trim();
                changed = true;
            }
            if (!money && Currency(ref s, c.Currency)) money = changed = true;
            if (!money && Currency(ref s, "€")) money = euro = changed = true;
        }
        if (s.Length == 0 || !(char.IsAsciiDigit(s[0]) || s.StartsWith(c.DecimalSeparator, StringComparison.Ordinal))) return null;
        if (!money && !percent && Fraction(s, negative) is { } f) return f;
        // the digits with thousands separators where they belong
        var digits = new System.Text.StringBuilder(s.Length);
        int i = 0, group = 0, sinceGroup = 0, decimals = -1;
        var exponent = false;
        while (i < s.Length)
        {
            var ch = s[i];
            if (char.IsAsciiDigit(ch))
            {
                digits.Append(ch);
                if (decimals >= 0) decimals++;
                else sinceGroup++;
                i++;
            }
            else if (decimals < 0 && s.AsSpan(i).StartsWith(c.DecimalSeparator))
            {
                if (group > 0 && Bad()) return null;
                decimals = 0;
                digits.Append('.');
                i += c.DecimalSeparator.Length;
            }
            else if (decimals < 0 && IsGroup(s, i, c, out var length) && i + length < s.Length)
            {
                if (group > 0 ? Bad() : sinceGroup == 0 || careful && sinceGroup > 3 && c.GroupSeparator is "," or ".") return null;
                group++;
                sinceGroup = 0;
                i += length;
            }
            else if (ch is 'e' or 'E' && !money && i + 1 < s.Length && (char.IsAsciiDigit(s[i + 1]) || (s[i + 1] is '+' or '-' && i + 2 < s.Length)))
            {
                if (group > 0) return null;
                for (var k = i + 2; k < s.Length; k++)
                    if (!char.IsAsciiDigit(s[k])) return null;
                digits.Append(s, i, s.Length - i);
                exponent = true;
                break;
            }
            else return null;
        }
        if (group > 0 && decimals < 0 && Bad()) return null;
        Cut15(digits);
        if (!double.TryParse(digits.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) || !double.IsFinite(v)) return null;
        if (percent) v = double.Parse(v.ToString("R", CultureInfo.InvariantCulture) + (exponent ? "" : "E-2"), NumberStyles.Float, CultureInfo.InvariantCulture) / (exponent ? 100 : 1);
        var value = CellValue.Of(negative ? -v : v);
        if (percent) return new ParsedInput(value, decimals > 0 ? 10 : 9);
        if (euro) return new ParsedInput(value, Format: decimals > 0 ? "#,##0.00\\ [$€-1]" : "#,##0\\ [$€-1]");
        if (money) return new ParsedInput(value, decimals > 0 ? 8 : 6);
        if (exponent) return new ParsedInput(value, 11);
        return group > 0 ? new ParsedInput(value, decimals > 0 ? 4 : 3) : new ParsedInput(value);

        // Excel takes longer groups as well ("1,0000"); where the sign could be meant as a decimal one, that is not certain enough
        bool Bad() => careful ? sinceGroup != 3 : sinceGroup < 3;
    }

    /// <summary>Numbers have 15 digits: what is typed beyond them becomes zeros, as in Excel.</summary>
    private static void Cut15(System.Text.StringBuilder digits)
    {
        var seen = 0;
        for (var i = 0; i < digits.Length && digits[i] is not ('e' or 'E'); i++)
        {
            if (!char.IsAsciiDigit(digits[i]) || seen == 0 && digits[i] == '0') continue;
            if (++seen > 15) digits[i] = '0';
        }
    }

    private static bool IsGroup(string s, int i, SheetCulture c, out int length)
    {
        length = 1;
        if (c.GroupSeparator is "\u00A0" or " " or "\u202F") return s[i] is ' ' or '\u00A0' or '\u202F';
        length = c.GroupSeparator.Length;
        return length > 0 && s.AsSpan(i).StartsWith(c.GroupSeparator);
    }

    private static bool Currency(ref string s, string symbol)
    {
        if (s.StartsWith(symbol, StringComparison.OrdinalIgnoreCase))
        {
            s = s[symbol.Length..].TrimStart();
            return true;
        }
        if (s.EndsWith(symbol, StringComparison.OrdinalIgnoreCase))
        {
            s = s[..^symbol.Length].TrimEnd();
            return true;
        }
        return false;
    }

    /// <summary>"1 1/2", "0 3/4". Without the whole number it would be a date.</summary>
    private static ParsedInput? Fraction(string s, bool negative)
    {
        var slash = s.IndexOf('/');
        var space = s.IndexOf(' ');
        if (slash < 0 || space < 1 || space > slash) return null;
        if (!long.TryParse(s.AsSpan(0, space), NumberStyles.None, CultureInfo.InvariantCulture, out var whole) || !long.TryParse(s.AsSpan(space + 1, slash - space - 1).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var n)
            || !long.TryParse(s.AsSpan(slash + 1).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var d) || d == 0 || d > 32767 || n > 32767) return null;
        var v = whole + (double)n / d;
        return new ParsedInput(CellValue.Of(negative ? -v : v), d < 10 ? 12 : 13);
    }

    // ───────────── dates and times ─────────────

    private static ParsedInput? Date(string s, SheetCulture c, bool date1904, DateTime today, bool careful)
    {
        if (!char.IsLetterOrDigit(s[0])) return null;
        // the time part is what has colons (and AM / PM)
        double time = 0;
        int? timeFormat = null;
        // "14:30 2024-01-31": the time may stand first
        if (s.IndexOf(' ') is > 0 and var gap && s.AsSpan(0, gap).Contains(':') && !s.AsSpan(gap).Contains(':') && s[(gap + 1)..].Trim() is { Length: > 5 } day) s = day + " " + s[..gap];
        var datePart = s;
        var colon = s.IndexOf(':');
        var half = Half(ref datePart, c);
        if (colon > 0 || half is not null)
        {
            var from = colon > 0 ? datePart.LastIndexOf(' ', Math.Min(colon, datePart.Length - 1)) + 1 : datePart.LastIndexOf(' ') + 1;
            if (Time(datePart[from..], half, c, from > 0) is not { } t) return null;
            (time, timeFormat) = t;
            datePart = datePart[..from].TrimEnd(' ', 'T', ',');
        }
        if (datePart.Length == 0) return timeFormat is null ? null : new ParsedInput(CellValue.Of(time), timeFormat);
        if (Day(datePart, c, today, careful) is not { } d) return null;
        var serial = SheetDates.ToSerial(d.Date, date1904);
        if (serial < (date1904 ? 0 : 1) || serial > SheetDates.MaxSerial) return null;
        return new ParsedInput(CellValue.Of(serial + time), timeFormat is null ? d.Format : 22);
    }

    /// <summary>Cuts AM / PM off; false = AM, true = PM.</summary>
    private static bool? Half(ref string s, SheetCulture c)
    {
        _ = c;
        foreach (var (mark, pm) in new[] { ("AM", false), ("PM", true), ("A", false), ("P", true) })
        {
            if (!s.EndsWith(mark, StringComparison.OrdinalIgnoreCase) || s.Length <= mark.Length) continue;
            var before = s[..^mark.Length].TrimEnd();
            if (before.Length == 0 || !char.IsAsciiDigit(before[^1]) || (mark.Length == 1 && before.Length == s.Length - 1)) continue;
            s = before;
            return pm;
        }
        return null;
    }

    private static (double, int)? Time(string s, bool? pm, SheetCulture c, bool withDate)
    {
        if (s.EndsWith(':') && s.Count(x => x == ':') == 1 && !withDate) s += "00"; // "12:"
        var parts = s.Split(':');
        if (parts.Length > 3) return null;
        Span<double> v = stackalloc double[3];
        for (var i = 0; i < parts.Length; i++)
        {
            var p = parts[i].Trim();
            if (i == parts.Length - 1 && parts.Length > 1 && p.Contains(c.DecimalSeparator)) // seconds with a fraction
            {
                if (!double.TryParse(p.Replace(c.DecimalSeparator, "."), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v[i]) || v[i] >= 60) return null;
                if (parts.Length == 2) return pm is null && int.Parse(parts[0], CultureInfo.InvariantCulture) < 60 ? ((v[0] * 60 + v[1]) / 86400, 47) : null;
                return Finish(v, 3, 47);
            }
            if (p.Length is 0 or > 4 || !int.TryParse(p, NumberStyles.None, CultureInfo.InvariantCulture, out var n) || (i > 0 && n > 59)) return null;
            v[i] = n;
        }
        return Finish(v, parts.Length, null);

        (double, int)? Finish(Span<double> v, int count, int? format)
        {
            if (pm is not null)
            {
                if (v[0] is < 1 or > 12) return null;
                v[0] = v[0] % 12 + (pm.Value ? 12 : 0);
            }
            if (withDate && v[0] > 23) return null;
            if (v[0] > 9999) return null;
            return ((v[0] * 3600 + v[1] * 60 + v[2]) / 86400, format ?? (v[0] >= 24 ? 46 : pm is not null ? count == 3 ? 19 : 18 : count == 3 ? 21 : 20));
        }
    }

    internal static (DateTime Date, int Format)? Day(string s, SheetCulture c, DateTime today, bool dots)
    {
        // pieces: numbers and month names
        Span<int> n = stackalloc int[3];
        var count = 0;
        var month = 0; // from a name
        int monthAt = -1, firstLength = 0, lastLength = 0;
        var i = 0;
        while (i < s.Length)
        {
            if (char.IsAsciiDigit(s[i]))
            {
                var from = i;
                while (i < s.Length && char.IsAsciiDigit(s[i])) i++;
                if (count == 3 || i - from > 4) return null;
                if (count == 0) firstLength = i - from;
                lastLength = i - from;
                n[count++] = int.Parse(s.AsSpan(from, i - from), CultureInfo.InvariantCulture);
            }
            else if (char.IsLetter(s[i]))
            {
                var from = i;
                while (i < s.Length && char.IsLetter(s[i])) i++;
                if (month > 0 || (month = Month(s[from..i], c)) == 0) return null;
                monthAt = count;
            }
            else if (s[i] is '-' or '/' or '.' or ' ' or ',')
            {
                // 12.03.2026 is written with dots only where the day comes first; Excel knows it only in such regions
                if (s[i] == '.' && c.DecimalSeparator == "." && month == 0 && !dots) return null;
                if (i == 0 || (s[i] is not (' ' or ',') && !char.IsLetterOrDigit(s[i - 1]))) return null;
                i++;
            }
            else return null;
        }
        if (month == 0 && s.AsSpan().IndexOfAny(' ', ',') >= 0) return null; // "12 34": only names of months stand between spaces
        if (s[^1] is '-' or '/' || (s[^1] == '.' && month == 0)) return null;
        if (month > 0)
        {
            if (count == 2)
            {
                // 31 Jan 2024, Jan 31, 2024, 2024 Jan 31
                var (d, y) = firstLength == 4 ? (n[1], n[0]) : (n[0], n[1]);
                return Make(Year(y), month, d, 15);
            }
            if (count != 1) return null;
            // 31-Jan of this year; Jan-24, January 2024 (where the day comes first "sty 24" can only be a year)
            if (!(monthAt == 0 && c.Order == DateOrder.DayMonthYear) && n[0] <= DateTime.DaysInMonth(today.Year, month) && firstLength <= 2 && n[0] > 0) return Make(today.Year, month, n[0], 16);
            return Make(Year(n[0]), month, 1, 17);
        }
        if (count == 3)
        {
            if (firstLength == 4) return Make(n[0], n[1], n[2], 14);
            if (s.Contains('.') && c.DecimalSeparator == ".") return Make(Year(n[2]), n[1], n[0], 14);
            return c.Order switch
            {
                DateOrder.MonthDayYear => Make(Year(n[2]), n[0], n[1], 14),
                DateOrder.YearMonthDay when n[2] < 32 && firstLength <= 2 && Make(Year(n[0]), n[1], n[2], 14) is { } r => r,
                _ => Make(Year(n[2]), n[1], n[0], 14),
            };
        }
        if (count != 2 || lastLength == 3) return null;
        if (firstLength == 4) return c.Order == DateOrder.DayMonthYear ? null : Make(n[0], n[1], 1, 17); // "2024/01" is as often a number of a document
        if (n[1] > 31) return Make(Year(n[1]), n[0], 1, 17); // 5/2024
        var (a, b) = c.Order == DateOrder.DayMonthYear ? (n[1], n[0]) : (n[0], n[1]);
        return Make(today.Year, a, b, 16) ?? (n[1] is >= 0 and < 100 ? Make(Year(n[1]), n[0], 1, 17) : null);

        static (DateTime, int)? Make(int y, int m, int d, int format) =>
            y is >= 1900 and <= 9999 && m is >= 1 and <= 12 && d >= 1 && d <= DateTime.DaysInMonth(y, m) ? (new DateTime(y, m, d), format) : null;

        static int Year(int y) => y < 30 ? 2000 + y : y < 100 ? 1900 + y : y;
    }

    /// <summary>1…12 for a month's name (full, short, as it is after a day), in the region's language or English.</summary>
    internal static int Month(string s, SheetCulture c)
    {
        foreach (var names in new[] { c.Names, DateNames.English, DateNames.Polish })
            for (var m = 0; m < 12; m++)
                if (Same(names.Months[m]) || Same(names.MonthsGenitive[m]) || Same(names.ShortMonths[m].TrimEnd('.'))) return m + 1;
        return 0;

        bool Same(string name) => string.Equals(s, name, StringComparison.OrdinalIgnoreCase);
    }
}
