using System.Globalization;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>The little CSS that clipboard HTML needs: declarations, class and tag rules, lengths and colors.</summary>
internal static class CssText
{
    /// <summary>"a: b; c: d" → pairs; names in small letters. Quotes and brackets may hold semicolons.</summary>
    public static IEnumerable<(string Name, string Value)> Declarations(string css)
    {
        int start = 0, depth = 0;
        var quote = '\0';
        for (var i = 0; i <= css.Length; i++)
        {
            var c = i < css.Length ? css[i] : ';';
            if (i < css.Length)
            {
                if (quote != 0)
                {
                    if (c == quote) quote = '\0';
                    continue;
                }
                if (c is '"' or '\'') quote = c;
                else if (c == '(') depth++;
                else if (c == ')') depth--;
                if (c != ';' || depth > 0) continue;
            }
            var part = css.AsSpan(start, i - start);
            start = i + 1;
            var colon = part.IndexOf(':');
            if (colon <= 0) continue;
            var value = part[(colon + 1)..].Trim();
            if (value.EndsWith("!important", StringComparison.OrdinalIgnoreCase)) value = value[..^10].TrimEnd();
            yield return (part[..colon].Trim().ToString().ToLowerInvariant(), value.ToString());
        }
    }

    /// <summary>
    /// Rules of a style sheet for a tag, a class or both ("p", ".xl65", "td.xl65"); more complicated selectors are left out.
    /// </summary>
    public static void ReadRules(string css, Dictionary<string, string> rules)
    {
        css = css.Replace("<!--", "", StringComparison.Ordinal).Replace("-->", "", StringComparison.Ordinal);
        for (int c; (c = css.IndexOf("/*", StringComparison.Ordinal)) >= 0;)
        {
            var e = css.IndexOf("*/", c + 2, StringComparison.Ordinal);
            css = css[..c] + (e < 0 ? "" : css[(e + 2)..]);
        }
        var at = 0;
        while (css.IndexOf('{', at) is >= 0 and var open)
        {
            var close = css.IndexOf('}', open);
            if (close < 0) break;
            var selectors = css[at..open];
            // "@media print { p { … } }": skip the inner rules with it
            if (selectors.TrimStart().StartsWith('@') && css.IndexOf('{', open + 1) is var inner && inner > 0 && inner < close)
            {
                var depth = 1;
                var i = open + 1;
                for (; i < css.Length && depth > 0; i++) depth += css[i] == '{' ? 1 : css[i] == '}' ? -1 : 0;
                at = i;
                continue;
            }
            foreach (var s in selectors.Split(','))
            {
                var name = s.Trim();
                if (name.Length == 0 || name.AsSpan().IndexOfAny(" >+~:[@#*") >= 0) continue;
                name = name.ToLowerInvariant();
                var body = css[(open + 1)..close];
                rules[name] = rules.TryGetValue(name, out var had) ? had + ";" + body : body;
            }
            at = close + 1;
        }
    }

    /// <summary>A length in points; <paramref name="font"/> = the size "em" and "%" refer to. Null for words such as "auto".</summary>
    public static double? Length(string? s, double font = 12)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        var t = s.AsSpan().Trim();
        var n = 0;
        while (n < t.Length && (char.IsAsciiDigit(t[n]) || t[n] is '.' or '-' or '+' || t[n] is 'e' or 'E' && n + 1 < t.Length && (char.IsAsciiDigit(t[n + 1]) || t[n + 1] == '-'))) n++;
        if (!double.TryParse(t[..n], NumberStyles.Float, CultureInfo.InvariantCulture, out var v) || !double.IsFinite(v)) return null;
        var unit = t[n..].Trim();
        var end = unit.IndexOf(' ');
        if (end >= 0) unit = unit[..end];
        return unit.ToString().ToLowerInvariant() switch
        {
            "pt" => v, "px" or "" => v * 0.75, "in" => v * 72, "cm" => v * 72 / 2.54, "mm" => v * 72 / 25.4, "pc" => v * 12, "em" => v * font, "rem" => v * 12, "%" => v / 100 * font, _ => null,
        };
    }

    /// <summary>A color; null when there is none or it is transparent.</summary>
    public static Rgba? Color(string? s)
    {
        if (s is null) return null;
        s = s.Trim().ToLowerInvariant();
        if (s.StartsWith('#'))
        {
            var hex = s[1..];
            if (hex.Length is 3 or 4) hex = string.Concat(hex.Take(3).Select(c => $"{c}{c}"));
            return hex.Length >= 6 && uint.TryParse(hex.AsSpan(0, 6), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var v) ? new Rgba(0xFF000000 | v) : null;
        }
        if (s.StartsWith("rgb", StringComparison.Ordinal) && s.IndexOf('(') is > 0 and var open && s.IndexOf(')') is > 0 and var close && close > open)
        {
            var p = s[(open + 1)..close].Split([',', ' ', '/'], StringSplitOptions.RemoveEmptyEntries);
            if (p.Length < 3) return null;
            Span<double> c = stackalloc double[3];
            for (var i = 0; i < 3; i++)
            {
                var percent = p[i].EndsWith('%');
                if (!double.TryParse(p[i].TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out c[i])) return null;
                if (percent) c[i] *= 2.55;
            }
            if (p.Length > 3 && double.TryParse(p[3].TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out var a) && a == 0) return null;
            return Rgba.From(255, B(c[0]), B(c[1]), B(c[2]));
        }
        return s switch
        {
            "transparent" or "inherit" or "initial" or "currentcolor" or "windowtext" or "none" or "auto" => null,
            "window" => Rgba.White,
            _ => PresetColors.Get(s.Split(' ')[0]),
        };

        static byte B(double v) => (byte)Math.Clamp(Math.Round(v), 0, 255);
    }

    /// <summary>The names in a font-family list without quotes.</summary>
    public static IEnumerable<string> Families(string value) => value.Split(',').Select(static f => f.Trim().Trim('"', '\'').Trim()).Where(static f => f.Length > 0);
}
