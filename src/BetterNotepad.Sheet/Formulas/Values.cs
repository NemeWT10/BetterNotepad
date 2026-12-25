using System.Globalization;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Excel's conversions between numbers, text, booleans and dates.</summary>
internal static class Values
{
    /// <summary>A number as Excel turns it into text: 15 significant digits, scientific only when very large or very small.</summary>
    public static string NumberText(double v, char decimalSeparator = '.', int longest = 20)
    {
        if (v == 0) return "0";
        if (Math.Abs(v) < 1e15 && v == Math.Floor(v)) return ((long)v).ToString(CultureInfo.InvariantCulture);
        var e = v.ToString("E14", CultureInfo.InvariantCulture);
        var cut = e.IndexOf('E');
        var exponent = int.Parse(e.AsSpan(cut + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        var digits = e[..cut].Replace("-", "").Replace(".", "").TrimEnd('0');
        var sign = v < 0 ? "-" : "";
        string s;
        // As a plain number while that does not get too long.
        if (exponent >= longest || exponent < 0 && digits.Length - exponent + 1 > 20)
            s = sign + digits[0] + (digits.Length > 1 ? "." + digits[1..] : "") + "E" + (exponent < 0 ? "-" : "+") + Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture);
        else if (exponent < 0) s = sign + "0." + new string('0', -exponent - 1) + digits;
        else if (digits.Length <= exponent + 1) s = sign + digits + new string('0', exponent + 1 - digits.Length);
        else s = sign + digits[..(exponent + 1)] + "." + digits[(exponent + 1)..];
        return decimalSeparator == '.' ? s : s.Replace('.', decimalSeparator);
    }

    /// <summary>Rounded to 15 significant digits, which is what Excel compares.</summary>
    public static double Round15(double v)
    {
        if (v == 0 || !double.IsFinite(v) || v == Math.Floor(v) && Math.Abs(v) < 1e15) return v;
        return double.Parse(v.ToString("E14", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
    }

    /// <summary>The last step of a sum: a + b, with results that only differ from zero by rounding noise made zero, as Excel does.</summary>
    public static double Add(double a, double b)
    {
        var r = a + b;
        // Noise is what lies in the last three of the 53 binary digits of what was there before.
        return r != 0 && Math.Abs(r) < Math.Abs(a) * 1e-14 && Math.ILogB(r) < Math.ILogB(a) - 49 ? 0 : r;
    }

    public static int Compare(double a, double b)
    {
        if (a == b) return 0;
        if (Math.Abs(a - b) <= 1e-13 * Math.Max(Math.Abs(a), Math.Abs(b)) && Round15(a) == Round15(b)) return 0;
        return a < b ? -1 : 1;
    }

    /// <summary>The order Excel sorts and compares by: numbers, then text (case ignored), then booleans.</summary>
    public static int Compare(in CellValue a, in CellValue b)
    {
        var x = a.Kind == ValueKind.Empty ? Blank(b) : a;
        var y = b.Kind == ValueKind.Empty ? Blank(a) : b;
        var rx = Rank(x.Kind);
        var ry = Rank(y.Kind);
        if (rx != ry) return rx - ry;
        return x.Kind switch
        {
            ValueKind.Number => Compare(x.Number, y.Number),
            ValueKind.Text => CompareText(x.Text, y.Text),
            ValueKind.Bool => x.Number.CompareTo(y.Number),
            _ => 0,
        };

        static CellValue Blank(in CellValue other) => other.Kind switch { ValueKind.Text => CellValue.Of(""), ValueKind.Bool => CellValue.False, _ => CellValue.Of(0.0) };

        static int Rank(ValueKind k) => k switch { ValueKind.Number => 0, ValueKind.Text => 1, ValueKind.Bool => 2, ValueKind.Empty => 0, _ => 3 };
    }

    /// <summary>
    /// Text in the order of Windows' own sorting, in which hyphens and apostrophes hardly count ("coop" before "co-op" before "cop").
    /// .NET sorts with ICU, which puts them before letters.
    /// </summary>
    public static int CompareText(string a, string b)
    {
        if (ReferenceEquals(a, b)) return 0;
        var i = 0;
        while (i < a.Length && i < b.Length && a[i] == b[i] && char.IsAsciiLetterOrDigit(a[i])) i++;
        if (i == a.Length && i == b.Length) return 0;
        // Plain letters and digits that differ decide right away.
        if (i < a.Length && i < b.Length && char.IsAsciiLetterOrDigit(a[i]) && char.IsAsciiLetterOrDigit(b[i]) && IsPlain(a) && IsPlain(b))
        {
            for (; i < a.Length && i < b.Length; i++)
            {
                int x = a[i] | 0x20, y = b[i] | 0x20;
                if (x != y) return char.IsAsciiDigit(a[i]) != char.IsAsciiDigit(b[i]) ? char.IsAsciiDigit(a[i]) ? -1 : 1 : x - y;
            }
            return a.Length - b.Length;
        }
        var r = OperatingSystem.IsWindows() ? CompareStringEx(null, IgnoreCase, a, a.Length, b, b.Length, 0, 0, 0) : 0;
        return r > 0 ? r - 2 : CultureInfo.InvariantCulture.CompareInfo.Compare(a, b, CompareOptions.IgnoreCase);

        static bool IsPlain(string s)
        {
            foreach (var c in s)
                if (!char.IsAsciiLetterOrDigit(c)) return false;
            return true;
        }
    }

    private const uint IgnoreCase = 1;

    /// <summary>A null locale name is the user's.</summary>
    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern int CompareStringEx(string? locale, uint flags, string a, int lengthA, string b, int lengthB, nint version, nint reserved, nint parameter);

    /// <summary>Reads text as Excel does when arithmetic meets it: numbers, percents, currency, thousands, fractions, dates and times.</summary>
    public static bool TryParseNumber(string text, CalcOptions options, bool date1904, out double value)
    {
        value = 0;
        var s = text.AsSpan().Trim();
        if (s.Length == 0) return false;
        // Most text is no number at all: what begins with a letter can only be a month.
        if (!char.IsAsciiDigit(s[0]) && !char.IsAsciiDigit(s[^1]) && s.IndexOfAnyInRange('0', '9') < 0) return s.IndexOfAnyInRange('\u0660', '\u0669') >= 0 && TryParseNumber(Western(text), options, date1904, out value);
        if (char.IsLetter(s[0]) && !IsMonth(s, options)) return false;
        return TryPlain(s, options, out value) || TryFraction(s, out value) || TryParseDateTime(text, options, date1904, out value);
    }

    /// <summary>Arabic digits in ours.</summary>
    private static string Western(string s) => string.Concat(s.Select(c => c is >= '\u0660' and <= '\u0669' ? (char)(c - '\u0660' + '0') : c));

    private static bool IsMonth(ReadOnlySpan<char> s, CalcOptions options)
    {
        if (s.Length < 3) return false;
        foreach (var m in options.Polish ? PolishMonths : EnglishMonths)
            if (s[..3].Equals(m.AsSpan(0, 3), StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private static bool TryPlain(ReadOnlySpan<char> s, CalcOptions options, out double value)
    {
        value = 0;
        var point = options.DecimalSeparator;
        var negative = false;
        if (s.Length > 1 && s[0] == '(' && s[^1] == ')') { negative = true; s = s[1..^1].Trim(); }
        var percent = false;
        if (s.Length > 0 && s[^1] == '%') { percent = true; s = s[..^1].TrimEnd(); }
        else if (s.Length > 0 && s[0] == '%') { percent = true; s = s[1..].TrimStart(); }
        if (s.Length > 1 && s[0] is '+' or '-') { negative ^= s[0] == '-'; s = s[1..].TrimStart(); }
        if (options.Polish && s.EndsWith("zł")) s = s[..^2].TrimEnd();
        else if (s.Length > 0 && (s[0] == '€' || s[0] is '$' or '£' && !options.Polish)) s = s[1..].TrimStart();
        else if (s.Length > 0 && s[^1] == '€') s = s[..^1].TrimEnd();
        if (s.Length == 0 || !char.IsAsciiDigit(s[0]) && s[0] != point) return false;
        var group = point == ',' ? ' ' : ',';
        Span<char> buffer = s.Length <= 64 ? stackalloc char[64] : new char[s.Length];
        var n = 0;
        var seenPoint = false;
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            if (char.IsAsciiDigit(c)) buffer[n++] = c;
            else if (c == point && !seenPoint) { seenPoint = true; buffer[n++] = '.'; }
            else if ((c == group || group == ' ' && c == '\u00A0') && !seenPoint && i + 3 < s.Length && char.IsAsciiDigit(s[i + 1]) && char.IsAsciiDigit(s[i + 2]) && char.IsAsciiDigit(s[i + 3])) continue;
            else if (c is 'e' or 'E' && n > 0 && i + 1 < s.Length)
            {
                buffer[n++] = 'E';
                if (s[i + 1] is '+' or '-') buffer[n++] = s[++i];
                if (i + 1 >= s.Length) return false;
                for (i++; i < s.Length; i++)
                {
                    if (!char.IsAsciiDigit(s[i])) return false;
                    buffer[n++] = s[i];
                }
            }
            else return false;
        }
        if (!double.TryParse(buffer[..n], NumberStyles.Float, CultureInfo.InvariantCulture, out value) || !double.IsFinite(value)) return false;
        if (percent) value /= 100;
        if (negative) value = -value;
        return true;
    }

    /// <summary>"1 1/2": a whole number, a space and a fraction. Without the whole number it is a date.</summary>
    private static bool TryFraction(ReadOnlySpan<char> s, out double value)
    {
        value = 0;
        if (s[^1] == '%')
        {
            if (!TryFraction(s[..^1].TrimEnd(), out value)) return false;
            value /= 100;
            return true;
        }
        if (s.Length == 0) return false;
        var negative = s[0] == '-';
        if (s[0] is '-' or '+') s = s[1..].TrimStart();
        int space = s.IndexOf(' '), slash = s.IndexOf('/');
        if (space <= 0 || slash < space) return false;
        ReadOnlySpan<char> whole = s[..space], top = s[(space + 1)..slash].Trim(), bottom = s[(slash + 1)..];
        if (top.Length is 0 or > 2 || bottom.Length is 0 or > 4 || !int.TryParse(whole, NumberStyles.None, CultureInfo.InvariantCulture, out var w)
            || !int.TryParse(top, NumberStyles.None, CultureInfo.InvariantCulture, out var t) || !int.TryParse(bottom, NumberStyles.None, CultureInfo.InvariantCulture, out var b) || b == 0) return false;
        value = w + (double)t / b;
        if (negative) value = -value;
        return true;
    }

    private static readonly string[] EnglishMonths = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
    private static readonly string[] PolishMonths = ["styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec", "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"];

    /// <summary>A date, a time or both. Day before month, except in the American way of a workbook with decimal points.</summary>
    public static bool TryParseDateTime(string text, CalcOptions options, bool date1904, out double serial)
    {
        serial = 0;
        var parts = text.Trim().Split((char[])[' ', '\u00A0'], StringSplitOptions.RemoveEmptyEntries).ToList();
        if (parts.Count == 0) return false;
        double time = 0;
        var hasTime = false;
        var colon = parts.FindIndex(p => p.Contains(':'));
        var meridiem = parts.FindIndex(p => p.ToUpperInvariant() is "AM" or "PM" or "A" or "P");
        if (meridiem >= 0 && meridiem != (colon >= 0 ? colon : meridiem - 1) + 1) return false;
        if (meridiem == 0) return false;
        if (colon >= 0 || meridiem > 0)
        {
            var at = colon >= 0 ? colon : meridiem - 1;
            if (!TryTime(parts[at], meridiem < 0 ? null : parts[meridiem][0] is 'p' or 'P', options.DecimalSeparator, out time)) return false;
            hasTime = true;
            if (meridiem >= 0) parts.RemoveAt(meridiem);
            parts.RemoveAt(at);
        }
        if (parts.Count == 0) { serial = time; return hasTime; }
        if (!TryDate(string.Join(' ', parts), options, date1904, out serial)) return false;
        serial += time;
        return serial >= 0;
    }

    private static bool TryTime(string text, bool? afternoon, char point, out double time)
    {
        time = 0;
        var t = text.Split(':');
        if (t.Length > 3 || t.Length < 2 && afternoon is null) return false;
        var last = t[^1].Split(point);
        double fraction = 0;
        if (last.Length > 2 || last.Length == 2 && (t.Length < 2 || !double.TryParse("0." + last[1], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out fraction))) return false;
        t[^1] = last[0];
        Span<int> n = stackalloc int[3];
        n.Clear();
        for (var i = 0; i < t.Length; i++)
            if (t[i].Length > 4 || !int.TryParse(t[i], NumberStyles.None, CultureInfo.InvariantCulture, out n[i])) return false;
        // "12:30,5" is minutes and seconds.
        if (last.Length == 2 && t.Length == 2) (n[0], n[1], n[2]) = (0, n[0], n[1]);
        if (afternoon is { } pm)
        {
            if (n[0] > 12) return false;
            n[0] = n[0] % 12 + (pm ? 12 : 0);
        }
        time = (n[0] * 3600.0 + n[1] * 60 + n[2] + fraction) / 86400;
        return true;
    }

    private static bool TryDate(string text, CalcOptions options, bool date1904, out double serial)
    {
        serial = 0;
        // "15mar2024" without anything between the parts.
        if (System.Text.RegularExpressions.Regex.Match(text, @"^(\d{0,2})(\p{L}{3,})(\d{2}|\d{4})?$") is { Success: true } run) text = string.Join(' ', run.Groups.Values.Skip(1).Select(g => g.Value).Where(g => g.Length > 0));
        var fields = text.Split(['-', '/', '.', ' '], StringSplitOptions.TrimEntries);
        if (fields.Length is < 2 or > 3) return false;
        // Points belong to dates only where they are no decimal separators.
        if (options.DecimalSeparator == '.' && text.Contains('.')) return false;
        var numbers = new int[3];
        int month = 0, monthAt = -1;
        for (var i = 0; i < fields.Length; i++)
        {
            if (fields[i].Length is > 0 and <= 4 && int.TryParse(fields[i], NumberStyles.None, CultureInfo.InvariantCulture, out numbers[i])) continue;
            if (monthAt >= 0) return false;
            var name = fields[i].ToLowerInvariant();
            month = Array.FindIndex(options.Polish ? PolishMonths : EnglishMonths, m => m == name || name.Length == 3 && m.StartsWith(name, StringComparison.Ordinal)) + 1;
            if (month == 0) return false;
            monthAt = i;
        }
        // Spaces join only day, month name and year.
        if (monthAt < 0 && text.Contains(' ')) return false;
        var dayFirst = options.Polish || options.DecimalSeparator == ',';
        int day = 1, year = options.Clock().Year, yearLength = 4;
        if (monthAt >= 0)
        {
            if (fields.Length == 3)
            {
                if (monthAt == 2) return false;
                var first = monthAt == 0 ? 1 : 0;
                (day, year, yearLength) = fields[first].Length == 4 ? (numbers[2], numbers[first], 4) : (numbers[first], numbers[2], fields[2].Length);
            }
            // "5 mar" is a day, "mar 5" and "mar 2024" a year.
            else if (monthAt == 1 && fields[0].Length <= 2) day = numbers[0];
            else (year, yearLength) = (numbers[1 - monthAt], fields[1 - monthAt].Length);
        }
        else if (fields.Length == 3)
        {
            if (fields[0].Length == 4) (year, month, day) = (numbers[0], numbers[1], numbers[2]);
            else
            {
                (day, month) = dayFirst ? (numbers[0], numbers[1]) : (numbers[1], numbers[0]);
                (year, yearLength) = (numbers[2], fields[2].Length);
            }
        }
        else
        {
            var (d, m) = dayFirst ? (numbers[0], numbers[1]) : (numbers[1], numbers[0]);
            if (m is >= 1 and <= 12 && fields[0].Length <= 2 && fields[1].Length <= 2) (day, month) = (d, m);
            // "2-13" and "1.2024" are a month and a year.
            else (month, year, yearLength) = (numbers[0], numbers[1], fields[1].Length < 2 ? 3 : fields[1].Length);
        }
        if (yearLength == 3 || yearLength < 3 && year >= 100) return false;
        if (yearLength <= 2) year += year < 30 ? 2000 : 1900;
        if (month is < 1 or > 12 || year is < 1900 or > 9999 || day < 1) return false;
        if (!(year == 1900 && month == 2 && day == 29) && day > DateTime.DaysInMonth(year, month)) return false;
        serial = Dates.Serial(year, month, day, date1904);
        return serial >= 0;
    }

    /// <summary>
    /// The number format of TEXT, whose letters and separators follow the user's language ("rrrr-mm-dd", "# ##0,00" in Polish), in the
    /// form of files. English codes, which a Polish Excel does not understand, are taken for what they mean.
    /// </summary>
    private static string FormatCodeWithSlashes(char[] c, bool[] plain)
    {
        var sb = new System.Text.StringBuilder(c.Length + 4);
        for (var i = 0; i < c.Length; i++) sb.Append(plain[i] && c[i] == '/' && !(i > 0 && c[i - 1] is 'A' or 'a') && !(i > 1 && c[i - 2] is 'A' or 'a') ? "\\/" : c[i].ToString());
        return sb.ToString();
    }

    /// <summary>"[h]", "[mm]", "[s]" alone: how many of them a day has.</summary>
    public static double? LengthOfTime(string code, CalcOptions options) =>
        code.Length < 3 || code[0] != '[' || code[^1] != ']' || code[1..^1].Trim(char.ToLowerInvariant(code[1])).Length > 0 ? null
            : char.ToLowerInvariant(code[1]) switch { 'g' when options.Polish => 24, 'h' => 24, 'm' => 1440, 's' => 86400, _ => null };

    /// <summary>"0 mm": places for digits next to parts of a date make no format. Behind the seconds they are fractions.</summary>
    public static bool MixesDateAndDigits(string code)
    {
        bool date = false, digits = false, afterPoint = false;
        for (var i = 0; i < code.Length; i++)
            switch (code[i])
            {
                case '"': i = code.IndexOf('"', i + 1) is >= 0 and var end ? end : code.Length; break;
                case '[': i = code.IndexOf(']', i) is >= 0 and var close ? close : code.Length; break;
                case '\\' or '_' or '*': i++; break;
                case ';': (date, digits, afterPoint) = (false, false, false); break;
                case '.' or ',': afterPoint = date; break;
                case '0' or '#' or '?': digits |= !afterPoint; if (date && digits) return true; break;
                case 'y' or 'm' or 'd' or 'h' or 's' or 'Y' or 'M' or 'D' or 'H' or 'S': date = true; afterPoint = false; if (digits) return true; break;
            }
        return false;
    }

    public static string FormatCode(string code, CalcOptions options)
    {
        if (options.Polish && code.Trim().Equals("Standardowy", StringComparison.OrdinalIgnoreCase)) return "General";
        // Nothing but a color: "[Blue]" shows the number as it is.
        if (System.Text.RegularExpressions.Regex.IsMatch(code, @"^\[\p{L}+\]$") && LengthOfTime(code, options) is null) return "General";
        if (!options.Polish && options.DecimalSeparator == '.' || code.Trim().Equals("General", StringComparison.OrdinalIgnoreCase)) return code;
        if (options.Polish && code.Contains('['))
            code = System.Text.RegularExpressions.Regex.Replace(code, @"\[(\p{L}+)\]", m => InBrackets(m.Groups[1].Value) is { } word ? "[" + word + "]" : m.Value);
        var plain = new bool[code.Length];
        for (var i = 0; i < code.Length; i++)
            if (code[i] == '"') i = code.IndexOf('"', i + 1) is >= 0 and var end ? end : code.Length;
            else if (code[i] == '[') i = code.IndexOf(']', i) is >= 0 and var close ? close : code.Length;
            else if (code[i] is '\\' or '_' or '*') i++;
            else plain[i] = true;
        bool Digit(int i) => i >= 0 && i < code.Length && plain[i] && code[i] is '0' or '#' or '?';
        for (var i = 0; i < code.Length; i++)
            if (plain[i] && code[i] == '.' && Digit(i - 1) && Digit(i + 1)) return code;
        var c = code.ToCharArray();
        for (var i = 0; i < c.Length; i++)
        {
            if (!plain[i]) continue;
            c[i] = c[i] switch
            {
                'r' or 'R' when options.Polish => 'y', 'g' or 'G' when options.Polish => 'h',
                ',' when Digit(i - 1) || Digit(i + 1) || i > 0 && c[i - 1] is 's' or 'S' => '.',
                ' ' or '\u00A0' when Digit(i - 1) && Digit(i + 1) && !BeforeSlash(i + 1) => ',',
                ' ' when options.SpaceGroups && (Digit(i - 1) || i > 0 && plain[i - 1] && code[i - 1] == ' ' && c[i - 1] == ',') && (i + 1 == c.Length || code[i + 1] is ';' or ' ' or '\\' or '[') => ',',
                _ => c[i],
            };
        }
        // A slash between the parts of a date is just that; the separator of the region is another sign.
        if (options.Polish)
            for (var i = c.Length - 2; i > 0; i--)
                if (plain[i] && c[i] == '/' && plain[i - 1] && c[i - 1] is 'd' or 'm' or 'y' or 'D' or 'M' or 'Y' && !(i > 1 && c[i - 2] is 'A' or 'a'))
                    return FormatCodeWithSlashes(c, plain);
        return new string(c);

        // "# ?/?": the places in front of a slash are the numerator, the space ahead of them is a space.
        bool BeforeSlash(int i)
        {
            while (Digit(i)) i++;
            return i < code.Length && plain[i] && code[i] == '/';
        }

        static string? InBrackets(string word) => word.ToLowerInvariant() switch
        {
            "czarny" => "Black", "niebieski" => "Blue", "błękitny" => "Cyan", "zielony" => "Green", "fioletowy" => "Magenta", "czerwony" => "Red", "biały" => "White", "żółty" => "Yellow",
            var h when h.Trim('g').Length == 0 => new string('h', h.Length), _ => null,
        };
    }
}

/// <summary>Excel's date serial numbers, including the day 29 February 1900 that never was.</summary>
internal static class Dates
{
    private static readonly DateTime Epoch = new(1899, 12, 30);

    /// <summary>Serial of a date; months and days outside their range carry over.</summary>
    public static double Serial(int year, int month, int day, bool date1904)
    {
        var m = month - 1;
        year += (int)Math.Floor(m / 12.0);
        m = ((m % 12) + 12) % 12;
        if (year is < 1 or > 9999) throw new EvalError(CellError.Num);
        var first = (new DateTime(year, m + 1, 1) - Epoch).Days;
        // Before March 1900 the serials are one lower than the calendar says.
        if (first < 61) first--;
        var serial = first + (double)day - 1;
        return date1904 ? serial - 1462 : serial;
    }

    public static (int Year, int Month, int Day) Parts(double serial, bool date1904)
    {
        if (date1904) serial += 1462;
        if (serial < 0 || serial >= 2958466) throw new EvalError(CellError.Num);
        var n = (int)Math.Floor(serial);
        if (n == 60) return (1900, 2, 29);
        if (n == 0) return (1900, 1, 0);
        var d = Epoch.AddDays(n < 60 ? n + 1 : n);
        return (d.Year, d.Month, d.Day);
    }

    /// <summary>The date of a serial for counting days: differences are right everywhere, before March 1900 the calendar is a day off as Excel's is.</summary>
    public static DateTime ToDate(double serial, bool date1904)
    {
        Parts(serial, date1904);
        return Epoch.AddDays(Math.Floor(serial) + (date1904 ? 1462 : 0));
    }

    public static double FromDate(DateTime d, bool date1904) => Serial(d.Year, d.Month, d.Day, date1904) + d.TimeOfDay.TotalDays;

    /// <summary>0 = Sunday. Follows Excel's numbering, where 1900-01-01 counts as a Sunday.</summary>
    public static int DayOfWeek(double serial, bool date1904) => (int)(((long)Math.Floor(serial) + (date1904 ? 1462 : 0) + 6) % 7);
}
