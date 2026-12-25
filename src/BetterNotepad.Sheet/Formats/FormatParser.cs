using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Formats;

/// <summary>Turns a format code (the file's English form) into sections of tokens. Never fails: what makes no sense is a literal.</summary>
internal static class FormatParser
{
    public static Section[] Parse(string code)
    {
        var parts = SplitSections(code);
        var result = new Section[Math.Min(parts.Count, 4)];
        for (var i = 0; i < result.Length; i++) result[i] = ParseSection(parts[i], i == 3);
        return result;
    }

    /// <summary>Cuts at ";" outside of quotes, escapes and brackets.</summary>
    public static List<string> SplitSections(string code)
    {
        var parts = new List<string>();
        var from = 0;
        for (var i = 0; i < code.Length; i++)
        {
            switch (code[i])
            {
                case '"':
                    var end = code.IndexOf('"', i + 1);
                    i = end < 0 ? code.Length : end;
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case '[':
                    var close = code.IndexOf(']', i + 1);
                    if (close > 0) i = close;
                    break;
                case ';':
                    parts.Add(code[from..i]);
                    from = i + 1;
                    break;
            }
        }
        parts.Add(code[from..]);
        return parts;
    }

    private static Section ParseSection(string s, bool textSection)
    {
        var r = new Section();
        var lit = new StringBuilder();
        var date = false;
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            switch (c)
            {
                case '"':
                    var end = s.IndexOf('"', i + 1);
                    if (end < 0) end = s.Length;
                    lit.Append(s.AsSpan(i + 1, end - i - 1));
                    if (IsCurrency(s.AsSpan(i + 1, end - i - 1))) r.HasCurrency = true;
                    i = end;
                    continue;
                case '\\':
                    if (++i < s.Length) lit.Append(s[i]);
                    continue;
                case '_' or '*':
                    if (++i < s.Length) Add(new FormatToken(c == '_' ? FormatTokenKind.Gap : FormatTokenKind.Fill, Char: s[i]));
                    continue;
                case '[':
                    var close = s.IndexOf(']', i + 1);
                    if (close < 0)
                    {
                        lit.Append(c);
                        continue;
                    }
                    Bracket(s[(i + 1)..close]);
                    i = close;
                    continue;
                case '@':
                    Add(new FormatToken(FormatTokenKind.TextValue));
                    continue;
                case '0' or '#' or '?':
                    Add(new FormatToken(FormatTokenKind.Digit, Char: c));
                    continue;
                case >= '1' and <= '9':
                    lit.Append(c);
                    continue;
                case '.':
                    var zeros = 0;
                    while (i + 1 + zeros < s.Length && s[i + 1 + zeros] == '0') zeros++;
                    if (date && zeros > 0) // "ss.000" belongs to the seconds
                    {
                        Add(new FormatToken(FormatTokenKind.Fraction, Count: Math.Min(3, zeros)));
                        i += zeros;
                    }
                    else if (date) lit.Append('.');
                    else Add(new FormatToken(FormatTokenKind.Point, "."));
                    continue;
                case ',':
                    Add(new FormatToken(FormatTokenKind.Literal, ",", ','));
                    continue;
                case '%':
                    r.Percents++;
                    Add(new FormatToken(FormatTokenKind.Percent, "%"));
                    continue;
                case 'E' or 'e' when i + 1 < s.Length && s[i + 1] is '+' or '-':
                    r.HasExponent = true;
                    Add(new FormatToken(FormatTokenKind.Exponent, "E", s[++i]));
                    continue;
                case '/':
                    Add(new FormatToken(FormatTokenKind.Slash, "/"));
                    continue;
                case ':':
                    Add(new FormatToken(FormatTokenKind.TimeSeparator, ":"));
                    continue;
            }
            var rest = s.AsSpan(i);
            if (rest.StartsWith("General", StringComparison.OrdinalIgnoreCase))
            {
                Add(new FormatToken(FormatTokenKind.General));
                i += 6;
                continue;
            }
            if (rest.StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase) || rest.StartsWith("A/P", StringComparison.OrdinalIgnoreCase))
            {
                var full = rest.Length > 1 && rest[1] != '/';
                Add(new FormatToken(FormatTokenKind.AmPm, full ? "AM/PM" : string.Concat(rest[..1], rest.Slice(2, 1))));
                date = true;
                i += full ? 4 : 2;
                continue;
            }
            var low = char.ToLowerInvariant(c);
            var run = 1;
            while (i + run < s.Length && char.ToLowerInvariant(s[i + run]) == low) run++;
            var kind = low switch
            {
                'y' or 'e' => FormatTokenKind.Year, 'm' => FormatTokenKind.Month, 'd' => run >= 3 ? FormatTokenKind.Weekday : FormatTokenKind.Day, 'h' => FormatTokenKind.Hour, 's' => FormatTokenKind.Second, 'b' => FormatTokenKind.BuddhistYear,
                'a' when run >= 3 => FormatTokenKind.Weekday, _ => FormatTokenKind.Literal,
            };
            if (kind == FormatTokenKind.Literal)
            {
                lit.Append(c);
                if (IsCurrency([c])) r.HasCurrency = true;
                continue;
            }
            date = true;
            i += run - 1;
            Add(new FormatToken(kind, Count: kind switch { FormatTokenKind.Weekday => Math.Min(4, run), FormatTokenKind.Year when low == 'e' => 4, FormatTokenKind.Hour or FormatTokenKind.Second => Math.Min(2, run), _ => run }));
        }
        Flush();
        Classify(r, date, textSection);
        return r;

        void Flush()
        {
            if (lit.Length == 0) return;
            r.Tokens.Add(new FormatToken(FormatTokenKind.Literal, lit.ToString()));
            lit.Clear();
        }

        void Add(FormatToken t)
        {
            Flush();
            r.Tokens.Add(t);
        }

        void Bracket(string b)
        {
            if (b.Length == 0) return;
            var low = b.ToLowerInvariant();
            if (b[0] is '<' or '>' or '=')
            {
                var two = b.Length > 1 && b[1] is '=' or '>';
                var op = b[0] == '=' ? ConditionOp.Equal : b[0] == '<' ? two ? b[1] == '=' ? ConditionOp.LessOrEqual : ConditionOp.NotEqual : ConditionOp.Less : two ? ConditionOp.GreaterOrEqual : ConditionOp.Greater;
                if (double.TryParse(b.AsSpan(two ? 2 : 1).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var limit)) r.Condition = new FormatCondition(op, limit);
                return;
            }
            if (b[0] == '$')
            {
                var dash = b.IndexOf('-'); // "[$€-x-euro2]", "[$€-407]"
                var symbol = dash < 0 ? b[1..] : b[1..dash];
                if (symbol.Length > 0)
                {
                    lit.Append(symbol);
                    r.HasCurrency = true;
                }
                if (dash < 0) return;
                var tail = b[(dash + 1)..];
                if (tail.StartsWith("x-sysdate", StringComparison.OrdinalIgnoreCase)) r.SystemDate = 1;
                else if (tail.StartsWith("x-systime", StringComparison.OrdinalIgnoreCase)) r.SystemDate = 2;
                else if (int.TryParse(tail.Split(',')[0], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id))
                {
                    r.SystemDate = (id & 0xFFFF) switch { 0xF800 => 1, 0xF400 => 2, _ => 0 };
                    r.Lcid = id & 0xFFFF;
                }
                else if (LcidOf(tail) is { } named) r.Lcid = named;
                return;
            }
            if (low[0] is 'h' or 'm' or 's' && low.Trim(low[0]).Length == 0)
            {
                Add(new FormatToken(low[0] switch { 'h' => FormatTokenKind.ElapsedHours, 'm' => FormatTokenKind.ElapsedMinutes, _ => FormatTokenKind.ElapsedSeconds }, Count: b.Length));
                date = true;
                return;
            }
            int? rgb = low switch
            {
                "black" => 0, "blue" => 0x0000FF, "cyan" => 0x00FFFF, "green" => 0x00FF00, "magenta" => 0xFF00FF, "red" => 0xFF0000, "white" => 0xFFFFFF, "yellow" => 0xFFFF00, _ => null,
            };
            if (rgb is { } v) r.Color = FormatColor.Rgb(v);
            else if (low.StartsWith("color", StringComparison.Ordinal) && int.TryParse(low.AsSpan(5).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var n)) r.Color = FormatColor.Index(n);
        }
    }

    private static int? LcidOf(string name)
    {
        try
        {
            return CultureInfo.GetCultureInfo(name, true).LCID is var id && id is 0x1000 or 0x7F ? null : id;
        }
        catch (CultureNotFoundException)
        {
            return null;
        }
    }

    private static bool IsCurrency(ReadOnlySpan<char> s)
    {
        foreach (var c in s)
            if (char.GetUnicodeCategory(c) == UnicodeCategory.CurrencySymbol) return true;
        return s.Trim() is "zł" or "PLN" or "EUR" or "USD" or "GBP" or "CHF" or "Kč" or "kr";
    }

    /// <summary>Decides what kind of section it is and gives the ambiguous tokens (m, commas, slashes, colons) their meaning.</summary>
    private static void Classify(Section r, bool date, bool textSection)
    {
        var t = r.Tokens;
        if (date || r.SystemDate != 0)
        {
            r.Kind = SectionKind.Date;
            r.Percents = 0;
            Dates(t);
            return;
        }
        for (var i = 0; i < t.Count; i++)
            if (t[i].Kind == FormatTokenKind.TimeSeparator) t[i] = new FormatToken(FormatTokenKind.Literal, ":");
        var digits = t.Exists(x => x.Kind == FormatTokenKind.Digit);
        if (textSection || (!digits && t.Exists(x => x.Kind == FormatTokenKind.TextValue)))
        {
            r.Kind = SectionKind.Text;
            return;
        }
        if (!digits && t.Exists(x => x.Kind == FormatTokenKind.General))
        {
            r.Kind = SectionKind.General;
            return;
        }
        for (var i = 0; i < t.Count; i++)
            if (t[i].Kind == FormatTokenKind.TextValue) t[i] = new FormatToken(FormatTokenKind.Literal, "@");
        Commas(r);
        r.Kind = SectionKind.Number;
        // a fraction: digit places on the left of the slash, places or a number on the right
        var slash = t.FindIndex(x => x.Kind == FormatTokenKind.Slash);
        if (slash < 1 || slash + 1 >= t.Count || t[slash - 1].Kind != FormatTokenKind.Digit) return;
        var right = t[slash + 1];
        if (right.Kind == FormatTokenKind.Digit) r.Kind = SectionKind.Fraction;
        else if (right.Kind == FormatTokenKind.Literal && right.Text.Length > 0 && char.IsAsciiDigit(right.Text[0]))
        {
            // "# ?/16 kg": the number and what follows it are one literal so far
            r.Kind = SectionKind.Fraction;
            var n = 0;
            while (n < right.Text.Length && char.IsAsciiDigit(right.Text[n])) n++;
            if (n == right.Text.Length) return;
            t[slash + 1] = new FormatToken(FormatTokenKind.Literal, right.Text[..n]);
            t.Insert(slash + 2, new FormatToken(FormatTokenKind.Literal, right.Text[n..]));
        }
    }

    /// <summary>Commas between digit places group thousands, those right behind the last place divide by them, others are text.</summary>
    private static void Commas(Section r)
    {
        var t = r.Tokens;
        int first = t.FindIndex(x => x.Kind == FormatTokenKind.Digit), last = t.FindLastIndex(x => x.Kind == FormatTokenKind.Digit);
        if (first < 0) return;
        var point = t.FindIndex(x => x.Kind is FormatTokenKind.Point or FormatTokenKind.Exponent);
        var lastInteger = point < 0 ? last : point == 0 ? -1 : t.FindLastIndex(point - 1, x => x.Kind == FormatTokenKind.Digit);
        for (var i = 0; i < t.Count; i++)
        {
            if (t[i].Char != ',' || t[i].Kind != FormatTokenKind.Literal) continue;
            var text = "";
            if (i > first && i < lastInteger) r.Grouping = true;
            else if ((lastInteger >= 0 && i > lastInteger && (point < 0 || i < point) && Behind(i, lastInteger)) || (i > last && Behind(i, last))) r.Thousands++;
            else if (i < first || i > last) text = ",";
            t[i] = new FormatToken(FormatTokenKind.Literal, text);
        }
        t.RemoveAll(x => x is { Kind: FormatTokenKind.Literal, Text: "" });

        bool Behind(int i, int digit)
        {
            for (var k = digit + 1; k < i; k++)
                if (t[k] is not { Kind: FormatTokenKind.Literal, Text: "" }) return false;
            return true;
        }
    }

    private static void Dates(List<FormatToken> t)
    {
        var last = FormatTokenKind.Literal; // the last date or time part seen
        for (var i = 0; i < t.Count; i++)
        {
            switch (t[i].Kind)
            {
                case FormatTokenKind.Month when t[i].Count <= 2:
                    // after an hour or before seconds it means minutes
                    if (last is FormatTokenKind.Hour or FormatTokenKind.ElapsedHours || Next(i) is FormatTokenKind.Second or FormatTokenKind.ElapsedSeconds) t[i] = t[i] with { Kind = FormatTokenKind.Minute };
                    break;
                case FormatTokenKind.Slash:
                    t[i] = new FormatToken(FormatTokenKind.DateSeparator, "/");
                    break;
                case FormatTokenKind.Percent or FormatTokenKind.Point:
                    t[i] = new FormatToken(FormatTokenKind.Literal, t[i].Text);
                    break;
                case FormatTokenKind.Digit:
                    t[i] = new FormatToken(FormatTokenKind.Literal, t[i].Char.ToString());
                    break;
            }
            if (IsPart(t[i].Kind)) last = t[i].Kind;
        }

        FormatTokenKind Next(int i)
        {
            for (var k = i + 1; k < t.Count; k++)
                if (IsPart(t[k].Kind)) return t[k].Kind;
            return FormatTokenKind.Literal;
        }

        static bool IsPart(FormatTokenKind k) => k is FormatTokenKind.Year or FormatTokenKind.Month or FormatTokenKind.Day or FormatTokenKind.Hour or FormatTokenKind.Minute or FormatTokenKind.Second or FormatTokenKind.ElapsedHours or FormatTokenKind.ElapsedMinutes
            or FormatTokenKind.ElapsedSeconds or FormatTokenKind.BuddhistYear or FormatTokenKind.Weekday;
    }
}
