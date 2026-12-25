using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Number, currency, percentage, date, time and text styles ↔ the format codes of Excel and Word ("#,##0.00 [$zł-415];[Red]-#,##0.00").</summary>
public static class OdfNumbers
{
    // ───────────── reading ─────────────

    /// <summary>The format code of a data style with the parts it is made of (style:map); "General" for a style that says nothing.</summary>
    public static string ToCode(XElem style, Func<string, XElem?> find)
    {
        var maps = style.ChildrenNamed("style:map").Select(m => (When: Condition(m["style:condition"]), Style: find(m["style:apply-style-name"] ?? ""))).Where(m => m.When.Length > 0 && m.Style is not null).Take(3).ToList();
        var own = Section(style);
        if (maps.Count == 0) return own.Length == 0 ? "General" : own;
        var parts = maps.Select(m => (m.When, Code: Section(m.Style!))).ToList();
        var whens = string.Join(' ', parts.Select(p => p.When));
        // the orders Excel means when no condition is written
        if (whens is ">=0" or ">0 <0" or ">0 <0 =0") return string.Join(';', parts.Select(p => p.Code).Append(own));
        return string.Join(';', parts.Take(2).Select(p => $"[{p.When}]{p.Code}").Append(own));
    }

    /// <summary>"value()&gt;=0" → "&gt;=0".</summary>
    private static string Condition(string? s)
    {
        if (s is null || !s.StartsWith("value()", StringComparison.Ordinal)) return "";
        var rest = s[7..].Replace("!=", "<>").Replace(" ", "");
        var n = rest.TrimStart('<', '>', '=');
        return n.Length < rest.Length && OdfUnits.Number(n) is not null ? rest : "";
    }

    private static readonly (string Hex, string Name)[] Colors =
        [("000000", "Black"), ("0000FF", "Blue"), ("00FFFF", "Cyan"), ("00FF00", "Green"), ("FF00FF", "Magenta"), ("FF0000", "Red"), ("FFFFFF", "White"), ("FFFF00", "Yellow")];

    private static string Section(XElem style)
    {
        var sb = new StringBuilder();
        if (OdfUnits.Hex(style.Child("style:text-properties")?["fo:color"]) is { } hex && Array.Find(Colors, c => c.Hex == hex).Name is { } color) sb.Append('[').Append(color).Append(']');
        var date = style.Name is "number:date-style" or "number:time-style";
        // hours that go on after 24
        var open = style.Name == "number:time-style" && style.Bool("number:truncate-on-overflow") == false;
        // names of months and days in a language of their own
        if (date && style["number:language"] is { Length: > 0 } language && style.Children.Any(c => c.Name == "number:day-of-week" || c.Bool("number:textual") == true) && Language(language, style["number:country"]) is > 0 and var id) sb.Append($"[$-{id:X}]");
        var start = sb.Length;
        foreach (var c in style.Children)
        {
            var isLong = c["number:style"] == "long";
            switch (c.Name)
            {
                case "number:text": sb.Append(Literal(c.Text, date)); break;
                case "number:number": sb.Append(Digits(c)); break;
                case "number:scientific-number":
                    sb.Append(Digits(c)).Append(c.Bool("number:forced-exponent-sign") == false ? "E-" : "E+").Append('0', Math.Clamp(c.Int("number:min-exponent-digits") ?? 2, 1, 10));
                    break;
                case "number:fraction":
                {
                    var whole = c.Int("number:min-integer-digits");
                    if (whole is not null) sb.Append(whole > 0 ? new string('0', Math.Min(whole.Value, 20)) : "#").Append(' ');
                    sb.Append('?', Math.Clamp(c.Int("number:min-numerator-digits") ?? 1, 1, 9)).Append('/');
                    if (c.Int("number:denominator-value") is > 0 and var fixedOne) sb.Append(fixedOne.ToString(CultureInfo.InvariantCulture));
                    else sb.Append('?', Math.Clamp(c.Int("number:min-denominator-digits") ?? 1, 1, 9));
                    break;
                }
                case "number:currency-symbol": sb.Append(Currency(c)); break;
                case "number:text-content": sb.Append('@'); break;
                case "number:fill-character": sb.Append('*').Append(c.Text.Length > 0 ? c.Text[0] : ' '); break;
                case "number:boolean": sb.Append("General"); break;
                case "number:day": sb.Append(isLong ? "dd" : "d"); break;
                case "number:month": sb.Append(c.Bool("number:textual") == true ? isLong ? "mmmm" : "mmm" : isLong ? "mm" : "m"); break;
                case "number:year": sb.Append(isLong ? "yyyy" : "yy"); break;
                case "number:day-of-week": sb.Append(isLong ? "dddd" : "ddd"); break;
                case "number:hours":
                    sb.Append(open ? isLong ? "[hh]" : "[h]" : isLong ? "hh" : "h");
                    open = false;
                    break;
                case "number:minutes":
                    sb.Append(open ? isLong ? "[mm]" : "[m]" : isLong ? "mm" : "m");
                    open = false;
                    break;
                case "number:seconds":
                    sb.Append(open ? isLong ? "[ss]" : "[s]" : isLong ? "ss" : "s");
                    if (c.Int("number:decimal-places") is > 0 and var places) sb.Append('.').Append('0', Math.Min(places, 3));
                    open = false;
                    break;
                case "number:am-pm": sb.Append("AM/PM"); break;
                // quarter, week and era: Excel has no code for them
            }
        }
        // a percentage carries its sign as text; a style of a text that says nothing shows nothing
        return sb.Length == start && style.Name != "number:text-style" ? sb.Append("General").ToString() : sb.ToString();
    }

    private static string Currency(XElem c)
    {
        var symbol = c.Text;
        if (symbol.Length == 0) return "";
        var id = c["number:language"] is { } language ? Language(language, c["number:country"]) : 0;
        return id == 0 && symbol == "$" ? "$" : id == 0 ? $"[${symbol}]" : $"[${symbol}-{id:X}]";
    }

    private static int Language(string language, string? country)
    {
        try
        {
            var id = CultureInfo.GetCultureInfo(country is { Length: > 0 } and not "none" ? $"{language}-{country}" : language).LCID;
            return id is 0x1000 or 0x7F ? 0 : id;
        }
        catch (CultureNotFoundException)
        {
            return 0;
        }
    }

    private static string Digits(XElem c)
    {
        var grouping = c.Bool("number:grouping") ?? false;
        var whole = Math.Clamp(c.Int("number:min-integer-digits") ?? 1, 0, 30);
        var places = c.Int("number:decimal-places");
        var embedded = c.ChildrenNamed("number:embedded-text").Where(t => t.Int("number:position") is >= 0 and < 30).ToDictionary(t => t.Int("number:position")!.Value, t => Literal(t.Text, false));
        // nothing said at all: as many places as the number has
        if (places is null && !grouping && whole <= 1 && embedded.Count == 0 && c.Name == "number:number" && c["number:display-factor"] is null) return whole == 0 ? "#" : "General";
        var sb = new StringBuilder();
        // exponents in steps of three: so many places in front
        var width = Math.Max(Math.Max(whole, c.Int("number:exponent-interval") is > 1 and <= 10 and var step ? step : 1), Math.Max(grouping ? 4 : 1, embedded.Count == 0 ? 0 : embedded.Keys.Max() + 1));
        for (var i = width; i > 0; i--)
        {
            sb.Append(i <= whole ? '0' : '#');
            if (embedded.TryGetValue(i - 1, out var text) && i > 1) sb.Append(text);
            else if (grouping && i > 1 && (i - 1) % 3 == 0) sb.Append(',');
        }
        var some = Math.Clamp(places ?? 0, 0, 30);
        var always = Math.Clamp(c.Int("number:min-decimal-places") ?? c.Int("loext:min-decimal-places") ?? (c["number:decimal-replacement"] == "" ? 0 : some), 0, some);
        if (some > 0) sb.Append('.').Append('0', always).Append('#', some - always);
        for (var f = OdfUnits.Number(c["number:display-factor"]) ?? 1; f >= 999 && f < 1e16; f /= 1000) sb.Append(',');
        // a text right behind the number (Excel puts it inside of it)
        if (some == 0 && embedded.TryGetValue(0, out var behind)) sb.Append(behind);
        return sb.ToString();
    }

    private static string Literal(string text, bool date)
    {
        if (text.Length == 0) return "";
        var plain = date ? " -/:.,()" : " -+()/:%";
        return text.All(c => plain.Contains(c)) ? text : "\"" + text.Replace("\"", "") + "\"";
    }

    // ───────────── writing ─────────────

    /// <summary>
    /// The data style for a format code, and the styles of its further sections (named with "P0", "P1"…) in front of it. A code in the words of
    /// another language must be brought into the English form before.
    /// </summary>
    public static string ToXml(string code, string name)
    {
        var sections = Split(code);
        var sb = new StringBuilder();
        if (sections.Count == 1)
        {
            Style(sb, sections[0], name, "", false);
            return sb.ToString();
        }
        // the last section is the style itself, those before it are chosen by conditions
        string[] usual = sections.Count == 2 ? [">=0"] : sections.Count == 3 ? [">0", "<0"] : [">0", "<0", "=0"];
        var maps = new StringBuilder();
        for (var i = 0; i < sections.Count - 1; i++)
        {
            var when = usual[Math.Min(i, usual.Length - 1)];
            var section = TakeCondition(sections[i], ref when);
            Style(sb, section, $"{name}P{i}", "", true);
            maps.Append($"<style:map style:condition=\"value(){XmlText.Attr(when.Replace("<>", "!="))}\" style:apply-style-name=\"{XmlText.Attr($"{name}P{i}")}\"/>");
        }
        var ignored = "";
        Style(sb, TakeCondition(sections[^1], ref ignored), name, maps.ToString(), false);
        return sb.ToString();
    }

    private static string TakeCondition(string section, ref string when)
    {
        for (var at = section.IndexOf('['); at >= 0; at = section.IndexOf('[', at + 1))
        {
            if (at + 1 >= section.Length || section[at + 1] is not ('<' or '>' or '=')) continue;
            var end = section.IndexOf(']', at);
            if (end < 0) break;
            when = section[(at + 1)..end];
            return section.Remove(at, end + 1 - at);
        }
        return section;
    }

    /// <summary>The sections of a code, at most four; semicolons in quotes and after a backslash do not count.</summary>
    private static List<string> Split(string code)
    {
        var list = new List<string>();
        var from = 0;
        var quoted = false;
        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] == '"') quoted = !quoted;
            else if (code[i] == '\\' && !quoted) i++;
            else if (code[i] == ';' && !quoted && list.Count < 3)
            {
                list.Add(code[from..i]);
                from = i + 1;
            }
        }
        list.Add(code[from..]);
        return list;
    }

    private enum Kind { Number, Percent, Currency, Date, Time, Text }

    private readonly record struct Token(char Type, string Text);

    /// <summary>Types: 'l' literal, 'd' digits with their point and commas, 'k' a date or time code, 'o' an open one ([h]), 'c' currency, 'x' color, 'e' exponent, 'f' fraction bar, '@', 'g' General, 'r' fill.</summary>
    private static List<Token> Scan(string s)
    {
        var list = new List<Token>();
        void Literal(string t)
        {
            if (list.Count > 0 && list[^1].Type == 'l') list[^1] = new Token('l', list[^1].Text + t);
            else list.Add(new Token('l', t));
        }
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            switch (c)
            {
                case '"':
                {
                    var end = s.IndexOf('"', i + 1);
                    if (end < 0) end = s.Length;
                    Literal(s[(i + 1)..end]);
                    i = end;
                    break;
                }
                case '\\' when i + 1 < s.Length: Literal(s[++i].ToString()); break;
                // a blank as wide as the letter that follows
                case '_' when i + 1 < s.Length:
                    Literal(" ");
                    i++;
                    break;
                case '*' when i + 1 < s.Length: list.Add(new Token('r', s[++i].ToString())); break;
                case '[':
                {
                    var end = s.IndexOf(']', i);
                    if (end < 0) end = s.Length;
                    var inside = s[(i + 1)..end];
                    if (inside.StartsWith('$')) list.Add(new Token('c', inside[1..]));
                    else if (inside.Length > 0 && inside.ToLowerInvariant() is var open && (open.Trim('h').Length == 0 || open.Trim('m').Length == 0 || open.Trim('s').Length == 0)) list.Add(new Token('o', open));
                    else if (Array.Find(Colors, x => x.Name.Equals(inside, StringComparison.OrdinalIgnoreCase)).Hex is { } hex) list.Add(new Token('x', hex));
                    i = end;
                    break;
                }
                case '@': list.Add(new Token('@', "")); break;
                case '0' or '#' or '?':
                {
                    var from = i;
                    while (i + 1 < s.Length && s[i + 1] is '0' or '#' or '?' or ',' or '.') i++;
                    list.Add(new Token('d', s[from..(i + 1)]));
                    break;
                }
                case '.' when i + 1 < s.Length && s[i + 1] is '0' or '#' or '?':
                {
                    var from = i++;
                    while (i + 1 < s.Length && s[i + 1] is '0' or '#' or '?' or ',') i++;
                    list.Add(new Token(list.Count > 0 && list[^1] is { Type: 'k' or 'o' } last && last.Text[0] == 's' ? 'p' : 'd', s[from..(i + 1)]));
                    break;
                }
                case 'E' or 'e' when i + 1 < s.Length && s[i + 1] is '+' or '-':
                {
                    var from = i++;
                    while (i + 1 < s.Length && s[i + 1] is '0' or '#' or '?') i++;
                    list.Add(new Token('e', s[from..(i + 1)]));
                    break;
                }
                case 'G' or 'g' when s.AsSpan(i).StartsWith("General", StringComparison.OrdinalIgnoreCase):
                    list.Add(new Token('g', ""));
                    i += 6;
                    break;
                case 'A' or 'a' when s.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase) || s.AsSpan(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase):
                    list.Add(new Token('k', "a"));
                    i += s.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase) ? 4 : 2;
                    break;
                case 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S':
                {
                    var from = i;
                    while (i + 1 < s.Length && char.ToLowerInvariant(s[i + 1]) == char.ToLowerInvariant(c)) i++;
                    list.Add(new Token('k', s[from..(i + 1)].ToLowerInvariant()));
                    break;
                }
                case '/' when list.Count > 0 && list[^1].Type == 'd' && i + 1 < s.Length && s[i + 1] is '?' or '#' or (>= '0' and <= '9'):
                {
                    var from = ++i;
                    while (i + 1 < s.Length && s[i + 1] is '?' or '#' or (>= '0' and <= '9')) i++;
                    list.Add(new Token('f', s[from..(i + 1)]));
                    break;
                }
                default: Literal(c.ToString()); break;
            }
        }
        return list;
    }

    private static void Style(StringBuilder sb, string section, string name, string maps, bool isVolatile)
    {
        var tokens = Scan(section);
        // m next to hours or seconds means minutes
        for (var i = 0; i < tokens.Count; i++)
        {
            if (tokens[i] is not { Type: 'k', Text: "m" or "mm" }) continue;
            var before = tokens.Take(i).LastOrDefault(t => t.Type is 'k' or 'o');
            var after = tokens.Skip(i + 1).FirstOrDefault(t => t.Type is 'k' or 'o');
            if (before.Text is { } b && b[0] == 'h' || after.Text is { } a && a[0] == 's') tokens[i] = new Token('k', tokens[i].Text.Replace('m', 'n'));
        }
        var kind = tokens.Exists(t => t.Type == 'k' && t.Text[0] is 'y' or 'm' or 'd') ? Kind.Date : tokens.Exists(t => t.Type is 'k' or 'o') ? Kind.Time
            : tokens.Count == 0 && (isVolatile || maps.Length > 0) || tokens.Exists(t => t.Type == '@') ? Kind.Text : tokens.Exists(t => t.Type == 'l' && t.Text.Contains('%')) ? Kind.Percent
            : tokens.Exists(t => t.Type == 'c' && !t.Text.StartsWith('-')) || tokens.Exists(t => t.Type == 'l' && t.Text.IndexOfAny(['$', '€', '£', '¥']) >= 0) ? Kind.Currency : Kind.Number;
        var element = kind switch { Kind.Percent => "percentage", Kind.Currency => "currency", Kind.Date => "date", Kind.Time => "time", Kind.Text => "text", _ => "number" };
        sb.Append($"<number:{element}-style style:name=\"{XmlText.Attr(name)}\"");
        if (isVolatile) sb.Append(" style:volatile=\"true\"");
        if (tokens.Exists(t => t.Type == 'o')) sb.Append(" number:truncate-on-overflow=\"false\"");
        // "[$-409]": the language of the names of months and days
        if (kind is Kind.Date or Kind.Time && tokens.Find(t => t.Type == 'c' && t.Text.StartsWith('-')).Text is { } language) sb.Append(Country(language[1..]));
        sb.Append('>');
        if (tokens.Find(t => t.Type == 'x').Text is { } color) sb.Append($"<style:text-properties fo:color=\"#{color.ToLowerInvariant()}\"/>");
        var digits = -1;
        for (var i = 0; i < tokens.Count; i++)
        {
            var (type, text) = tokens[i];
            var size = text.Length > 1 ? " number:style=\"long\"" : "";
            switch (type)
            {
                case 'l' when kind == Kind.Currency && text.IndexOfAny(['$', '€', '£', '¥']) is >= 0 and var at:
                    Text(text[..at]);
                    sb.Append($"<number:currency-symbol>{text[at]}</number:currency-symbol>");
                    Text(text[(at + 1)..]);
                    break;
                case 'l': Text(text); break;
                case 'r': sb.Append($"<number:fill-character>{XmlText.Content(text)}</number:fill-character>"); break;
                case 'c':
                {
                    var dash = text.LastIndexOf('-');
                    var symbol = dash >= 0 ? text[..dash] : text;
                    // without a symbol only the language of the month names is meant
                    if (symbol.Length > 0) sb.Append($"<number:currency-symbol{Country(dash >= 0 ? text[(dash + 1)..] : "")}>{XmlText.Content(symbol)}</number:currency-symbol>");
                    break;
                }
                case 'g': sb.Append("<number:number number:min-integer-digits=\"1\"/>"); break;
                case '@': sb.Append("<number:text-content/>"); break;
                case 'd':
                {
                    if (i + 1 < tokens.Count && tokens[i + 1].Type == 'f' || i + 3 < tokens.Count && tokens[i + 1] is { Type: 'l', Text: " " } && tokens[i + 2].Type == 'd' && tokens[i + 3].Type == 'f')
                    {
                        var hasWhole = tokens[i + 1].Type == 'l';
                        var top = hasWhole ? tokens[i + 2].Text : text;
                        var bottom = tokens[hasWhole ? i + 3 : i + 1].Text;
                        sb.Append("<number:fraction").Append(hasWhole ? $" number:min-integer-digits=\"{text.Count(c => c == '0')}\"" : "").Append($" number:min-numerator-digits=\"{top.Length}\"")
                            .Append(int.TryParse(bottom, NumberStyles.None, CultureInfo.InvariantCulture, out var known) && known > 0 ? $" number:denominator-value=\"{known}\"" : $" number:min-denominator-digits=\"{bottom.Length}\"").Append("/>");
                        i += hasWhole ? 3 : 1;
                        break;
                    }
                    if (digits >= 0) break; // more digits after a literal were taken with the first ones
                    digits = i;
                    Number(sb, tokens, ref i);
                    break;
                }
                case 'k' or 'o':
                    switch (text[0])
                    {
                        case 'y': sb.Append(text.Length > 2 ? "<number:year number:style=\"long\"/>" : "<number:year/>"); break;
                        case 'm' when type == 'k': sb.Append(text.Length > 2 ? $"<number:month number:textual=\"true\"{(text.Length > 3 ? " number:style=\"long\"" : "")}/>" : $"<number:month{size}/>"); break;
                        case 'd': sb.Append(text.Length > 2 ? $"<number:day-of-week{(text.Length > 3 ? " number:style=\"long\"" : "")}/>" : $"<number:day{size}/>"); break;
                        case 'h': sb.Append($"<number:hours{size}/>"); break;
                        case 'n' or 'm': sb.Append($"<number:minutes{size}/>"); break;
                        case 's':
                            sb.Append($"<number:seconds{size}{(i + 1 < tokens.Count && tokens[i + 1].Type == 'p' ? $" number:decimal-places=\"{tokens[i + 1].Text.Length - 1}\"" : "")}/>");
                            break;
                        case 'a': sb.Append("<number:am-pm/>"); break;
                    }
                    break;
            }
        }
        sb.Append(maps).Append($"</number:{element}-style>");

        void Text(string t)
        {
            if (t.Length > 0) sb.Append("<number:text>").Append(XmlText.Content(t)).Append("</number:text>");
        }
    }

    /// <summary>One number from its digits; literals between digits ("000-000") become embedded texts.</summary>
    private static void Number(StringBuilder sb, List<Token> tokens, ref int i)
    {
        var last = i;
        for (var k = i + 1; k < tokens.Count && tokens[k].Type is 'd' or 'l'; k++)
            if (tokens[k].Type == 'd') last = k;
        string whole = "", places = "";
        var embedded = new List<(int After, string Text)>();
        var point = false;
        for (var k = i; k <= last; k++)
        {
            var (type, text) = tokens[k];
            if (type == 'l')
            {
                if (!point) embedded.Add((whole.Count(c => c != ','), text));
                continue;
            }
            foreach (var c in text)
            {
                if (c == '.') point = true;
                else if (point) places += c;
                else whole += c;
            }
        }
        i = last;
        // commas at the end divide by a thousand each
        int factor = 0;
        ref var tail = ref (places.Length > 0 ? ref places : ref whole);
        while (tail.EndsWith(',')) { tail = tail[..^1]; factor++; }
        places = places.Replace(",", "");
        var grouping = whole.Contains(',');
        whole = whole.Replace(",", "");
        var science = i + 1 < tokens.Count && tokens[i + 1].Type == 'e' ? tokens[++i].Text : null;
        var always = places.TrimEnd('#', '?').Length;
        sb.Append(science is null ? "<number:number" : "<number:scientific-number").Append($" number:decimal-places=\"{places.Length}\"");
        if (always < places.Length) sb.Append($" number:min-decimal-places=\"{always}\"");
        sb.Append($" number:min-integer-digits=\"{whole.Count(c => c == '0')}\"");
        if (grouping) sb.Append(" number:grouping=\"true\"");
        if (factor > 0) sb.Append(" number:display-factor=\"1").Append('0', factor * 3).Append('"');
        if (science is not null && whole.Length > 1 && whole.Contains('#')) sb.Append($" number:exponent-interval=\"{whole.Length}\"");
        if (science is not null) sb.Append($" number:min-exponent-digits=\"{Math.Max(1, science.Length - 2)}\"").Append(science[1] == '-' ? " number:forced-exponent-sign=\"false\"" : "");
        if (embedded.Count == 0)
        {
            sb.Append("/>");
            return;
        }
        sb.Append('>');
        foreach (var (after, text) in embedded) sb.Append($"<number:embedded-text number:position=\"{whole.Length - after}\">{XmlText.Content(text)}</number:embedded-text>");
        sb.Append(science is null ? "</number:number>" : "</number:scientific-number>");
    }

    private static string Country(string id)
    {
        if (!int.TryParse(id, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var n) || (n & 0xFFFF) is 0 or 0x400 or 0x1000) return "";
        try
        {
            var parts = CultureInfo.GetCultureInfo(n & 0xFFFF).Name.Split('-');
            return parts.Length < 2 ? "" : $" number:language=\"{parts[0]}\" number:country=\"{parts[^1]}\"";
        }
        catch (Exception e) when (e is CultureNotFoundException or ArgumentException)
        {
            return "";
        }
    }
}
