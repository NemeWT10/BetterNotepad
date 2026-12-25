using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Charts;

/// <summary>
/// Shows numbers of a chart where no spreadsheet engine is at hand (charts in Word files): General, fixed decimals, thousands,
/// percent, exponents, dates and quoted words. The sheet core gives its own, complete formatter instead.
/// </summary>
public static class SimpleNumberFormat
{
    public static string Format(double value, string? code, CultureInfo? culture = null, bool date1904 = false)
    {
        culture ??= CultureInfo.CurrentCulture;
        if (string.IsNullOrEmpty(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase)) return General(value, culture);
        // the built-in month-and-year format looks different in Polish Office
        if (culture.TwoLetterISOLanguageName == "pl" && code is "mmm\\-yy" or "mmm-yy") code = "mmm.yy";
        var sections = Split(code);
        var section = value < 0 && sections.Count > 1 ? sections[1] : value == 0 && sections.Count > 2 ? sections[2] : sections[0];
        if (value < 0 && sections.Count > 1) value = -value;
        if (section.Contains("General", StringComparison.OrdinalIgnoreCase)) return Literal(section[..section.IndexOf("General", StringComparison.OrdinalIgnoreCase)]) + General(value, culture) + Literal(section[(section.IndexOf("General", StringComparison.OrdinalIgnoreCase) + 7)..]);
        return IsDate(section) ? Date(value, section, culture, date1904) : Number(value, section, culture);
    }

    public static string General(double v, CultureInfo culture)
    {
        if (v == 0) return "0";
        var a = Math.Abs(v);
        return a is >= 1e11 or < 1e-9 ? v.ToString("0.#####E+00", culture) : Math.Round(v, Math.Clamp(9 - (int)Math.Floor(Math.Log10(a)), 0, 15)).ToString("0.##########", culture);
    }

    private static List<string> Split(string code)
    {
        var list = new List<string>();
        var quoted = false;
        var from = 0;
        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] == '"') quoted = !quoted;
            else if (code[i] == '\\') i++;
            else if (code[i] == ';' && !quoted) { list.Add(code[from..i]); from = i + 1; }
        }
        list.Add(code[from..]);
        return list;
    }

    /// <summary>Whether a format code shows dates or times.</summary>
    public static bool IsDate(string s)
    {
        for (var i = 0; i < s.Length; i++)
        {
            if (s[i] == '"') { i = s.IndexOf('"', i + 1); if (i < 0) return false; }
            else if (s[i] == '\\') i++;
            else if (s[i] == '[') { i = s.IndexOf(']', i); if (i < 0) return false; }
            else if (s[i] is 'y' or 'm' or 'd' or 'h' or 's' or 'Y' or 'M' or 'D' or 'H' or 'S') return true;
            else if (s[i] is '0' or '#') return false;
        }
        return false;
    }

    /// <summary>Words between the digits: quotes and escapes removed, "_x" is a blank, "*x" and "[…]" nothing (a currency sign in "[$zł-415]" stays).</summary>
    private static string Literal(string s)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < s.Length; i++)
            switch (s[i])
            {
                case '"':
                {
                    var end = s.IndexOf('"', i + 1);
                    if (end < 0) end = s.Length;
                    sb.Append(s, i + 1, end - i - 1);
                    i = end;
                    break;
                }
                case '\\' when i + 1 < s.Length: sb.Append(s[++i]); break;
                case '_' when i + 1 < s.Length: sb.Append(' '); i++; break;
                case '*' when i + 1 < s.Length: i++; break;
                case '[':
                {
                    var end = s.IndexOf(']', i);
                    if (end < 0) return sb.ToString();
                    if (i + 1 < s.Length && s[i + 1] == '$') sb.Append(s[(i + 2)..end].Split('-')[0]);
                    i = end;
                    break;
                }
                default: sb.Append(s[i]); break;
            }
        return sb.ToString();
    }

    private static string Number(double v, string s, CultureInfo culture)
    {
        // the digits are one run of 0 # ? , . and E+00, outside quotes
        int first = -1, last = -1;
        for (var i = 0; i < s.Length; i++)
        {
            if (s[i] == '"') { i = s.IndexOf('"', i + 1); if (i < 0) break; }
            else if (s[i] is '\\' or '_' or '*') i++;
            else if (s[i] == '[') { i = s.IndexOf(']', i); if (i < 0) break; }
            else if (s[i] is '0' or '#' or '?' || (first >= 0 && s[i] is '.' or ',')) { if (first < 0) first = i; last = i; }
            else if (first >= 0 && s[i] is 'E' or 'e' && i + 1 < s.Length && s[i + 1] is '+' or '-') { last = ++i; }
        }
        if (s.Contains('%')) v *= 100;
        if (first < 0) return Literal(s);
        string digits = s[first..(last + 1)], before = Literal(s[..first]), after = Literal(s[(last + 1)..]);
        while (digits.EndsWith(',')) { v /= 1000; digits = digits[..^1]; }
        var text = v.ToString(digits.Replace('?', '#'), culture);
        return v < 0 && text.StartsWith(culture.NumberFormat.NegativeSign, StringComparison.Ordinal) ? culture.NumberFormat.NegativeSign + before + text[culture.NumberFormat.NegativeSign.Length..] + after : before + text + after;
    }

    private static string Date(double v, string s, CultureInfo culture, bool date1904)
    {
        DateTime d;
        try
        {
            d = date1904 ? new DateTime(1904, 1, 1).AddDays(v) : DateTime.FromOADate(v < 61 ? v + 1 : v);
        }
        catch (ArgumentException)
        {
            return General(v, culture);
        }
        var sb = new StringBuilder();
        var afterHour = false;
        var half = s.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) || s.Contains("A/P", StringComparison.OrdinalIgnoreCase);
        for (var i = 0; i < s.Length;)
        {
            var c = char.ToLowerInvariant(s[i]);
            if (c is 'y' or 'm' or 'd' or 'h' or 's')
            {
                var n = 1;
                while (i + n < s.Length && char.ToLowerInvariant(s[i + n]) == c) n++;
                var minutes = c == 'm' && (afterHour || s[(i + n)..].TrimStart(':', '.', ' ').StartsWith("s", StringComparison.OrdinalIgnoreCase));
                sb.Append(c switch
                {
                    'y' => n <= 2 ? d.ToString("yy", culture) : d.ToString("yyyy", culture),
                    'm' when minutes => d.Minute.ToString(n == 1 ? "0" : "00", culture),
                    'm' => n switch { 1 => d.Month.ToString(culture), 2 => d.ToString("MM", culture), 3 => culture.DateTimeFormat.AbbreviatedMonthNames[d.Month - 1], 5 => culture.DateTimeFormat.MonthNames[d.Month - 1][..1], _ => culture.DateTimeFormat.MonthNames[d.Month - 1] },
                    'd' => n switch { 1 => d.Day.ToString(culture), 2 => d.ToString("dd", culture), 3 => d.ToString("ddd", culture), _ => d.ToString("dddd", culture) },
                    'h' => (half ? (d.Hour + 11) % 12 + 1 : d.Hour).ToString(n == 1 ? "0" : "00", culture),
                    _ => d.Second.ToString(n == 1 ? "0" : "00", culture),
                });
                afterHour = c == 'h';
                i += n;
            }
            else if (s.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase)) { sb.Append(d.Hour < 12 ? "AM" : "PM"); i += 5; }
            else
            {
                var n = s[i] switch { '"' => s.IndexOf('"', i + 1) - i + 1, '[' => s.IndexOf(']', i) - i + 1, '\\' or '_' or '*' => 2, _ => 1 };
                if (n <= 0) n = s.Length - i;
                sb.Append(s[i] == '/' ? culture.DateTimeFormat.DateSeparator : Literal(s.Substring(i, Math.Min(n, s.Length - i))));
                i += n;
            }
        }
        return sb.ToString();
    }
}
