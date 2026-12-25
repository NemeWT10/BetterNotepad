using System.Text;

namespace BetterNotepad.Sheet.Formats;

/// <summary>Changes the text of format codes: more or fewer decimals, and between the file's form and the one users of Polish Excel know.</summary>
public static class FormatCodes
{
    /// <summary>The code with decimals added or taken away in every section with digits.</summary>
    public static string WithDecimals(string code, int by)
    {
        var sections = FormatParser.SplitSections(code);
        for (var i = 0; i < sections.Count; i++) sections[i] = Section(sections[i], by);
        return string.Join(';', sections);
    }

    private static string Section(string s, int by)
    {
        // the last digit place before an exponent, and the point
        int point = -1, last = -1;
        foreach (var (i, c) in Plain(s))
        {
            if (c == '.' && point < 0) point = i;
            else if (c is '0' or '#' or '?') last = i;
            else if (c is 'E' or 'e' or '/' or 'y' or 'd' or 'h' or 's' or 'm') break;
        }
        if (last < 0) return s;
        if (by > 0) return point < 0 ? s.Insert(last + 1, "." + new string('0', by)) : s.Insert(Math.Max(point, last) + 1, new string('0', by));
        if (point < 0 || last < point) return s;
        var keep = Math.Max(0, last - point + by);
        return keep == 0 ? s.Remove(point, last - point + 1) : s.Remove(point + 1 + keep, last - point - keep);
    }

    /// <summary>The characters outside of quotes, escapes and brackets.</summary>
    private static IEnumerable<(int Index, char Char)> Plain(string s)
    {
        for (var i = 0; i < s.Length; i++)
        {
            switch (s[i])
            {
                case '"': i = s.IndexOf('"', i + 1) is >= 0 and var e ? e : s.Length; break;
                case '\\' or '_' or '*': i++; break;
                case '[': i = s.IndexOf(']', i) is >= 0 and var b ? b : s.Length; break;
                default: yield return (i, s[i]); break;
            }
        }
    }

    private static readonly (string File, string Polish)[] Words =
    [
        ("General", "Standardowy"), ("[Black]", "[Czarny]"), ("[Blue]", "[Niebieski]"), ("[Cyan]", "[Błękitny]"), ("[Green]", "[Zielony]"), ("[Magenta]", "[Amarantowy]"), ("[Red]", "[Czerwony]"), ("[White]", "[Biały]"),
        ("[Yellow]", "[Żółty]"), ("[Color", "[Kolor"),
    ];

    /// <summary>As the user types codes: "rrrr-mm-dd", "# ##0,00" with Polish terms, the region's separators.</summary>
    public static string ToLocal(string code, SheetCulture c) => Swap(code, c, true);

    public static string ToFile(string code, SheetCulture c) => Swap(code, c, false);

    private static string Swap(string code, SheetCulture c, bool toLocal)
    {
        var sb = new StringBuilder(code.Length + 8);
        string point = toLocal ? "." : c.DecimalSeparator, group = toLocal ? "," : c.GroupSeparator, newPoint = toLocal ? c.DecimalSeparator : ".", newGroup = toLocal ? c.GroupSeparator == "\u00A0" ? " " : c.GroupSeparator : ",";
        if (!toLocal && group == "\u00A0") group = " ";
        for (var i = 0; i < code.Length; i++)
        {
            var ch = code[i];
            if (ch == '"' || ch is '\\' or '_' or '*')
            {
                var end = ch == '"' ? code.IndexOf('"', i + 1) is >= 0 and var e ? e : code.Length - 1 : Math.Min(code.Length - 1, i + 1);
                sb.Append(code, i, end - i + 1);
                i = end;
                continue;
            }
            if (c.PolishTerms && Array.Find(Words, w => string.Compare(code, i, toLocal ? w.File : w.Polish, 0, (toLocal ? w.File : w.Polish).Length, StringComparison.OrdinalIgnoreCase) == 0) is { File: not null } word)
            {
                sb.Append(toLocal ? word.Polish : word.File);
                i += (toLocal ? word.File : word.Polish).Length - 1;
                if (word.File[0] == '[' && word.File[^1] != ']') Rest(ref i);
                continue;
            }
            if (ch == '[' && i + 1 < code.Length && !(code[i + 1] is 'h' or 'H' or 'g' or 'G' or 'm' or 'M' or 's' or 'S'))
            {
                sb.Append('[');
                Rest(ref i);
                continue;
            }
            if (point.Length > 0 && string.CompareOrdinal(code, i, point, 0, point.Length) == 0)
            {
                sb.Append(newPoint);
                i += point.Length - 1;
            }
            // a space only separates thousands between digit places
            else if (group.Length > 0 && string.CompareOrdinal(code, i, group, 0, group.Length) == 0 && (toLocal || group != " " || (i > 0 && code[i - 1] is '#' or '0' or '?' && (i + 1 == code.Length || code[i + 1] is '#' or '0' or '?' or ';'))))
            {
                sb.Append(newGroup);
                i += group.Length - 1;
            }
            else if (c.PolishTerms)
                sb.Append(toLocal ? ch switch { 'y' => 'r', 'Y' => 'R', 'h' => 'g', 'H' => 'G', _ => ch } : ch switch { 'r' => 'y', 'R' => 'Y', 'g' => 'h', 'G' => 'H', _ => ch });
            else sb.Append(ch);
        }
        return sb.ToString();

        void Rest(ref int i)
        {
            var end = code.IndexOf(']', i);
            if (end < 0) end = code.Length - 1;
            sb.Append(code, i + 1, end - i);
            i = end;
        }
    }
}
