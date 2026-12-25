using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    private static string Short(string s) => s.Length <= 32767 ? s : throw new EvalError(CellError.Value);

    private static int Count(Evaluator ev, Operand[] a, int i, int fallback)
    {
        var n = ev.Int(a, i, fallback);
        return n >= 0 ? n : throw new EvalError(CellError.Value);
    }

    // Characters beyond the first 65536 (emoji) take two places in a string but count as one.

    private static bool HasPairs(string s) => s.AsSpan().IndexOfAnyInRange('\uD800', '\uDFFF') >= 0;

    internal static int Length(string s)
    {
        if (!HasPairs(s)) return s.Length;
        var n = 0;
        for (var i = 0; i < s.Length; i++, n++)
            if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) i++;
        return n;
    }

    /// <summary>Place in the string of the n-th character (or its end).</summary>
    private static int Place(string s, int n)
    {
        if (!HasPairs(s)) return Math.Min(n, s.Length);
        var i = 0;
        for (; n > 0 && i < s.Length; n--) i += char.IsHighSurrogate(s[i]) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1]) ? 2 : 1;
        return i;
    }

    private static void Text1(string name, Func<string, string> f) => Scalar(name, 1, 1, (ev, a) => f(ev.Str(a, 0)));

    private static string Proper(string s)
    {
        var chars = s.ToCharArray();
        var start = true;
        for (var i = 0; i < chars.Length; i++)
        {
            chars[i] = start ? char.ToUpperInvariant(chars[i]) : char.ToLowerInvariant(chars[i]);
            start = !char.IsLetter(chars[i]);
        }
        return new string(chars);
    }

    private static string TrimSpaces(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (var c in s)
            if (c != ' ' || sb.Length > 0 && sb[^1] != ' ') sb.Append(c);
        if (sb.Length > 0 && sb[^1] == ' ') sb.Length--;
        return sb.ToString();
    }

    /// <summary>The single-byte characters CHAR and CODE mean (Windows-1250 or 1252, see <see cref="CalcOptions.AnsiCodePage"/>).</summary>
    private static readonly Lazy<(string Latin, string Central)> CodePages = new(() =>
    {
        const string latin = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ";
        const string central = "€\u0081‚\u0083„…†‡\u0088‰Š‹ŚŤŽŹ\u0090‘’“”•–—\u0098™š›śťžź\u00A0ˇ˘Ł¤Ą¦§¨©Ş«¬\u00AD®Ż°±˛ł´µ¶·¸ąş»Ľ˝ľż"
            + "ŔÁÂĂÄĹĆÇČÉĘËĚÍÎĎĐŃŇÓÔŐÖ×ŘŮÚŰÜÝŢßŕáâăäĺćçčéęëěíîďđńňóôőö÷řůúűüýţ˙";
        return (latin, central);
    });

    private static char FromCode(Evaluator ev, int code)
    {
        Args.Require(code is >= 1 and <= 255, CellError.Value);
        if (code < 128) return (char)code;
        if (ev.Options.AnsiCodePage == 1250) return CodePages.Value.Central[code - 128];
        return code < 160 ? CodePages.Value.Latin[code - 128] : (char)code;
    }

    private static int ToCode(Evaluator ev, char c)
    {
        if (c < 128) return c;
        var central = ev.Options.AnsiCodePage == 1250;
        var i = (central ? CodePages.Value.Central : CodePages.Value.Latin).IndexOf(c);
        if (i >= 0) return 128 + i;
        return !central && c <= 255 ? c : '?';
    }

    /// <summary>A place or length in a text; what is beyond any text is no number to work with.</summary>
    private static int Position(Evaluator ev, Operand[] a, int i, int fallback = 0)
    {
        Args.Require(!(ev.Num(a, i) >= 2147483648), CellError.Value);
        return ev.Int(a, i, fallback);
    }

    /// <summary>The delimiters of TEXTSPLIT and friends: one text or an array of them.</summary>
    private static string[] Delimiters(Evaluator ev, in Operand o)
    {
        if (o.IsMissing) return [""];
        var list = new List<string>();
        foreach (var v in ev.Table(o)) list.Add(ev.Text(v));
        return [.. list];
    }

    private static (int At, int Length) NextOf(string text, string[] delimiters, int from, StringComparison comparison)
    {
        var best = -1;
        var length = 0;
        foreach (var d in delimiters)
        {
            if (d.Length == 0) continue;
            var i = text.IndexOf(d, from, comparison);
            if (i >= 0 && (best < 0 || i < best || i == best && d.Length > length)) (best, length) = (i, d.Length);
        }
        return (best, length);
    }

    private static Operand BeforeAfter(Evaluator ev, Operand[] a, bool after)
    {
        var text = ev.Str(a, 0);
        var delimiters = Delimiters(ev, a[1]);
        var instance = ev.Int(a, 2, 1);
        int anyCase = ev.Int(a, 3), end = ev.Int(a, 4);
        var comparison = anyCase != 0 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var atEnd = end != 0;
        Args.Require(anyCase is 0 or 1 && end is 0 or 1, CellError.Value);
        if (text.Length == 0 && a.Length == 2) return CellError.NA;
        Args.Require(text.Length > 0, CellError.Value);
        if (a.Length > 2) Args.Require(delimiters.All(d => d.Length <= text.Length), CellError.Value);
        Args.Require(instance != 0 && Math.Abs((long)instance) <= Math.Max(1, text.Length), CellError.Value);
        if (delimiters.Any(d => d.Length == 0)) return (instance > 0) == after ? text : "";
        var found = new List<(int At, int Length)>();
        for (var p = 0; p <= text.Length;)
        {
            var (at, length) = NextOf(text, delimiters, p, comparison);
            if (at < 0) break;
            found.Add((at, length));
            p = at + length;
        }
        if (atEnd) found.Insert(instance > 0 ? found.Count : 0, instance > 0 ? (text.Length, 0) : (0, 0));
        var index = instance > 0 ? instance - 1 : found.Count + instance;
        if (index < 0 || index >= found.Count) return Missing();
        return after ? text[(found[index].At + found[index].Length)..] : text[..found[index].At];

        // What is given for "not found" becomes text as well.
        Operand Missing() => a.Has(5) ? ev.Map(ev.Value(a[5]), x => x.IsError ? x : CellValue.Of(ev.Text(x))) : CellError.NA;
    }

    private static Regex Pattern(Evaluator ev, Operand[] a, int caseAt)
    {
        var anyCase = ev.Int(a, caseAt);
        Args.Require(anyCase is 0 or 1, CellError.Value);
        var options = RegexOptions.CultureInvariant | (anyCase != 0 ? RegexOptions.IgnoreCase : RegexOptions.None);
        // Classes like [[:alpha:]] have other names here.
        var pattern = ev.Str(a, 1);
        if (pattern.Contains("[:"))
            pattern = Regex.Replace(pattern, @"\[:(\w+):\]", m => m.Groups[1].Value switch
            {
                "alpha" => @"\p{L}", "digit" => @"\d", "alnum" => @"\p{L}\d", "upper" => @"\p{Lu}", "lower" => @"\p{Ll}", "space" => @"\s", "blank" => @" \t", "punct" => @"\p{P}\p{S}", "xdigit" => "0-9A-Fa-f", "word" => @"\w", _ => m.Value,
            });
        return new Regex(pattern, options, TimeSpan.FromSeconds(1));
    }

    static partial void RegisterText()
    {
        Scalar("LEN", 1, 1, (ev, a) => Length(ev.Str(a, 0)));
        Scalar("LEFT", 1, 2, (ev, a) =>
        {
            var s = ev.Str(a, 0);
            return s[..Place(s, Count(ev, a, 1, 1))];
        });
        Scalar("RIGHT", 1, 2, (ev, a) =>
        {
            var s = ev.Str(a, 0);
            return s[Place(s, Math.Max(0, Length(s) - Count(ev, a, 1, 1)))..];
        });
        Scalar("MID", 3, 3, (ev, a) =>
        {
            var s = ev.Str(a, 0);
            int start = Position(ev, a, 1), length = Position(ev, a, 2);
            Args.Require(start >= 1 && length >= 0, CellError.Value);
            var from = Place(s, start - 1);
            return s.Substring(from, Place(s[from..], length));
        });
        Text1("UPPER", s => s.ToUpperInvariant());
        Text1("LOWER", s => s.ToLowerInvariant());
        Text1("PROPER", Proper);
        Text1("TRIM", TrimSpaces);
        Text1("CLEAN", s => string.Concat(s.Where(c => c >= 32 && c is not (>= (char)0x80 and <= (char)0x9F))));
        Scalar("CHAR", 1, 1, (ev, a) => FromCode(ev, ev.Int(a, 0)).ToString());
        Scalar("CODE", 1, 1, (ev, a) => ev.Str(a, 0) is { Length: > 0 } s ? ToCode(ev, s[0]) : CellError.Value);
        Scalar("UNICHAR", 1, 1, (ev, a) =>
        {
            var n = ev.Int(a, 0);
            Args.Require(n is > 0 and <= 0x10FFFF, CellError.Value);
            Args.Require(n is not (>= 0xD800 and <= 0xDFFF or 0xFFFE or 0xFFFF), CellError.NA);
            return char.ConvertFromUtf32(n);
        });
        Scalar("UNICODE", 1, 1, (ev, a) => ev.Str(a, 0) is { Length: > 0 } s ? char.ConvertToUtf32(s, 0) : CellError.Value);
        Scalar("EXACT", 2, 2, (ev, a) => string.Equals(ev.Str(a, 0), ev.Str(a, 1), StringComparison.Ordinal));
        Scalar("REPT", 2, 2, (ev, a) =>
        {
            var s = ev.Str(a, 0);
            var n = Count(ev, a, 1, 0);
            Args.Require((long)n * s.Length <= 32767, CellError.Value);
            return new StringBuilder().Insert(0, s, s.Length == 0 ? 0 : n).ToString();
        });
        Scalar("FIND", 2, 3, (ev, a) =>
        {
            string find = ev.Str(a, 0), within = ev.Str(a, 1);
            var start = ev.Int(a, 2, 1);
            Args.Require(start >= 1 && start <= Length(within) + 1, CellError.Value);
            var i = within.IndexOf(find, Place(within, start - 1), StringComparison.Ordinal);
            return i < 0 ? CellError.Value : Length(within[..i]) + 1;
        });
        Scalar("SEARCH", 2, 3, (ev, a) =>
        {
            string find = ev.Str(a, 0), within = ev.Str(a, 1);
            var start = ev.Int(a, 2, 1);
            Args.Require(start >= 1 && start <= Length(within), CellError.Value);
            var from = Place(within, start - 1);
            var i = Wildcard.Has(find) ? Wildcard.Find(find, within, from, false) : within.IndexOf(find, from, StringComparison.OrdinalIgnoreCase);
            return i < 0 ? CellError.Value : Length(within[..i]) + 1;
        });
        Scalar("REPLACE", 4, 4, (ev, a) =>
        {
            var s = ev.Str(a, 0);
            int start = Position(ev, a, 1), length = Position(ev, a, 2);
            var with = ev.Str(a, 3);
            Args.Require(start >= 1 && length >= 0, CellError.Value);
            var from = Place(s, start - 1);
            var to = from + Place(s[from..], length);
            return Short(s[..from] + with + s[to..]);
        });
        Scalar("SUBSTITUTE", 3, 4, (ev, a) =>
        {
            string s = ev.Str(a, 0), old = ev.Str(a, 1), with = ev.Str(a, 2);
            if (!a.Has(3)) return old.Length == 0 ? s : Short(s.Replace(old, with, StringComparison.Ordinal));
            var instance = Position(ev, a, 3);
            Args.Require(instance >= 1 && a[3].Value.Kind != ValueKind.Bool, CellError.Value);
            if (old.Length == 0) return s;
            var i = -old.Length;
            for (var n = 0; n < instance; n++)
            {
                i = s.IndexOf(old, i + old.Length, StringComparison.Ordinal);
                if (i < 0) return s;
            }
            return Short(s[..i] + with + s[(i + old.Length)..]);
        });
        Fn("CONCATENATE", 1, Many, "S", (ev, a) =>
        {
            var sb = new StringBuilder();
            for (var i = 0; i < a.Length; i++) sb.Append(ev.Str(a, i));
            return Evaluator.Cut(sb.ToString());
        });
        Fn("CONCAT", 1, Many, "R", (ev, a) =>
        {
            var sb = new StringBuilder();
            ev.FirstError(a);
            foreach (var o in a)
                ev.Each(o, v =>
                {
                    sb.Append(ev.Text(v));
                    Args.Require(sb.Length <= 32767, CellError.Calc);
                });
            return sb.ToString();
        });
        Fn("TEXTJOIN", 3, Many, "R", (ev, a) =>
        {
            var delimiters = Delimiters(ev, a[0]);
            var skipEmpty = ev.Flag(a, 1, true);
            var sb = new StringBuilder();
            var n = 0;

            void Put(CellValue v)
            {
                var s = ev.Text(v);
                if (skipEmpty && s.Length == 0) return;
                if (n > 0) sb.Append(delimiters[(n - 1) % delimiters.Length]);
                n++;
                sb.Append(s);
                Args.Require(sb.Length <= 32767, CellError.Value);
            }

            for (var i = 2; i < a.Length; i++)
                if (!skipEmpty && a[i].Ref is { Areas.Length: 1 } r)
                    foreach (var v in ev.Read(r.Areas[0])) Put(v);
                else ev.Each(a[i], Put);
            return sb.ToString();
        });
        Fn("TEXTSPLIT", 2, 6, "SRRSSS", (ev, a) =>
        {
            var text = ev.Str(a, 0);
            var columns = a.Has(1) ? Delimiters(ev, a[1]) : [];
            var rows = a.Has(2) ? Delimiters(ev, a[2]) : [];
            var skipEmpty = ev.Flag(a, 3);
            var comparison = ev.Num(a, 4) != 0 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            Args.Require(text.Length > 0, CellError.Value);
            Args.Require(columns.Length + rows.Length > 0 && columns.All(d => d.Length > 0) && rows.All(d => d.Length > 0), CellError.Value);

            List<string> Split(string s, string[] delimiters)
            {
                var parts = new List<string>();
                var p = 0;
                while (true)
                {
                    var (at, length) = NextOf(s, delimiters, p, comparison);
                    if (at < 0) break;
                    parts.Add(s[p..at]);
                    p = at + length;
                }
                parts.Add(s[p..]);
                if (skipEmpty) parts.RemoveAll(x => x.Length == 0);
                return parts;
            }

            var lines = Split(text, rows).Select(line => Split(line, columns)).ToList();
            Args.Require(lines.Count > 0, CellError.Calc);
            var width = Math.Max(1, lines.Max(l => l.Count));
            var r = ev.NewArray(lines.Count, width);
            var pad = a.Has(5) ? ev.Single(a[5]) : CellValue.Of(CellError.NA);
            for (var i = 0; i < lines.Count; i++)
                for (var j = 0; j < width; j++) r[i, j] = j < lines[i].Count ? CellValue.Of(lines[i][j]) : pad;
            return r;
        });
        Fn("TEXTBEFORE", 2, 6, "SRSSSR", (ev, a) => BeforeAfter(ev, a, false));
        Fn("TEXTAFTER", 2, 6, "SRSSSR", (ev, a) => BeforeAfter(ev, a, true));

        // Of a range the first cell counts.
        Fn("T", 1, 1, "R", (ev, a) =>
        {
            var v = a[0].Ref is { } r ? ev.Cell(r.Areas[0].Sheet, r.Areas[0].Range.Top, r.Areas[0].Range.Left) : a[0].Value;
            return ev.Map(v, x => x.Kind is ValueKind.Text or ValueKind.Error ? x : CellValue.Of(""));
        });
        Scalar("VALUE", 1, 1, (ev, a) =>
        {
            var v = a[0].Value;
            if (v.Kind == ValueKind.Number) return v;
            if (v.Kind == ValueKind.Empty) return 0.0;
            return v.Kind == ValueKind.Text && ev.TryNumber(v.Text, out var d) ? d : CellError.Value;
        });
        Scalar("NUMBERVALUE", 1, 3, (ev, a) =>
        {
            var s = string.Concat(ev.Str(a, 0).Where(c => !char.IsWhiteSpace(c)));
            var point = ev.Options.DecimalSeparator;
            string dp = ev.Str(a, 1, point.ToString()), gs = ev.Str(a, 2, point == ',' ? "\u00A0" : ",");
            Args.Require(dp.Length > 0 && gs.Length > 0 && dp[0] != gs[0], CellError.Value);
            var percent = 0;
            while (s.EndsWith('%')) { percent++; s = s[..^1]; }
            var at = s.IndexOf(dp[0]);
            Args.Require(at < 0 || s.IndexOf(dp[0], at + 1) < 0 && s.IndexOf(gs[0], at) < 0, CellError.Value);
            // The separators become the user's own; then the text is read like any other, so that dates and amounts of money count too.
            s = s.Replace(gs[0].ToString(), "").Replace(dp[0], point);
            if (s.Length == 0) return 0.0;
            Args.Require(ev.TryNumber(s, out var d), CellError.Value);
            return d / Math.Pow(100, percent);
        });
        Scalar("TEXT", 2, 2, (ev, a) =>
        {
            var v = a[0].Value;
            if (v.IsError) return v;
            var format = ev.Str(a, 1);
            if (format.Length == 0) return "";
            if (v.Kind == ValueKind.Bool) return ev.Text(v);
            if (v.Kind == ValueKind.Text && !ev.TryNumber(v.Text, out _)) return NumberFormats.Get(Values.FormatCode(format, ev.Options)).Format(v, SheetCulture.English).Text;
            var x = ev.Number(v);
            // A number is shown once and as in a cell, however many @ there are.
            if (format.Trim('@').Length == 0) return ev.FormatNumber(x, "General")!;
            // Lengths of time may be negative when they are the whole format.
            if (x < 0 && Values.LengthOfTime(format, ev.Options) is { } perDay) return ev.Text(CellValue.Of(Math.Truncate(x * perDay)));
            return Values.FormatCode(format, ev.Options) is var code && !Values.MixesDateAndDigits(code) && ev.FormatNumber(x, code) is { Length: <= 255 } shown ? shown : CellError.Value;
        });
        Scalar("FIXED", 1, 3, (ev, a) =>
        {
            var decimals = ev.Int(a, 1, 2);
            Args.Require(decimals <= 127, CellError.Value);
            var x = RoundTo(ev.Num(a, 0), decimals) + 0.0;
            var format = ev.Flag(a, 2) ? "0" : "#,##0";
            if (decimals > 0) format += "." + new string('0', decimals);
            return ev.FormatNumber(x, format)!;
        });
        Scalar("DOLLAR", 1, 2, (ev, a) =>
        {
            var decimals = ev.Int(a, 1, 2);
            Args.Require(decimals <= 127, CellError.Value);
            var x = RoundTo(ev.Num(a, 0), decimals);
            var digits = "#,##0" + (decimals > 0 ? "." + new string('0', decimals) : "");
            return ev.FormatNumber(x, ev.Options.Polish ? $"{digits} \"zł\";-{digits} \"zł\"" : $"\"$\"{digits};(\"$\"{digits})")!;
        });
        Alias("USDOLLAR", "DOLLAR");
        Scalar("VALUETOTEXT", 1, 2, (ev, a) =>
        {
            var v = a[0].Value;
            var strict = ev.Int(a, 1);
            Args.Require(strict is 0 or 1, CellError.Value);
            return AsText(ev, v, strict == 1);
        }, errors: true);
        Fn("ARRAYTOTEXT", 1, 2, "RS", (ev, a) =>
        {
            var t = ev.Cells(a[0]);
            var strict = ev.Int(a, 1);
            Args.Require(strict is 0 or 1, CellError.Value);
            var sb = new StringBuilder(strict == 1 ? "{" : "");
            for (var r = 0; r < t.GetLength(0); r++)
                for (var c = 0; c < t.GetLength(1); c++)
                {
                    if (r > 0 || c > 0) sb.Append(strict == 0 ? ev.Options.DecimalSeparator == ',' ? "; " : ", " : c == 0 ? ";" : ev.Options.DecimalSeparator == ',' ? "\\" : ",");
                    sb.Append(AsText(ev, t[r, c], strict == 1));
                }
            if (strict == 1) sb.Append('}');
            return Short(sb.ToString());
        });
        // Without a double-byte language a byte is a character.
        foreach (var name in (string[])["LEN", "LEFT", "RIGHT", "MID", "FIND", "SEARCH", "REPLACE"]) Alias(name + "B", name);
        Text1("ASC", s => s);
        Text1("DBCS", s => s);
        Fn("PHONETIC", 1, 1, "R", (_, a) => a[0].Ref is null ? CellError.Value : CellError.NA);
        Text1("ENCODEURL", s => Short(Uri.EscapeDataString(s).Replace("~", "%7E")));

        Scalar("REGEXTEST", 2, 3, (ev, a) => Pattern(ev, a, 2).IsMatch(ev.Str(a, 0)));
        Scalar("REGEXREPLACE", 3, 5, (ev, a) =>
        {
            var regex = Pattern(ev, a, 4);
            string text = ev.Str(a, 0), with = ev.Str(a, 2);
            var occurrence = ev.Int(a, 3);
            if (occurrence == 0) return Short(regex.Replace(text, with));
            var matches = regex.Matches(text);
            var i = occurrence > 0 ? occurrence - 1 : matches.Count + occurrence;
            return i < 0 || i >= matches.Count ? text : Short(text[..matches[i].Index] + matches[i].Result(with) + text[(matches[i].Index + matches[i].Length)..]);
        });
        Fn("REGEXEXTRACT", 2, 4, "S", (ev, a) =>
        {
            var regex = Pattern(ev, a, 3);
            var text = ev.Str(a, 0);
            var mode = ev.Int(a, 2);
            Args.Require(mode is >= 0 and <= 2, CellError.Value);
            var matches = regex.Matches(text);
            if (matches.Count == 0) return CellError.NA;
            if (mode == 0) return matches[0].Value;
            var values = mode == 1 ? matches.Select(m => m.Value).ToList() : matches[0].Groups.Values.Skip(1).Select(g => g.Value).ToList();
            Args.Require(values.Count > 0, CellError.Value);
            var r = ev.NewArray(1, values.Count);
            for (var i = 0; i < values.Count; i++) r[0, i] = CellValue.Of(values[i]);
            return r;
        });
    }

    private static string AsText(Evaluator ev, in CellValue v, bool strict) => v.Kind switch
    {
        ValueKind.Error => ev.ErrorText(v.Error),
        ValueKind.Text => strict ? "\"" + v.Text.Replace("\"", "\"\"") + "\"" : v.Text,
        _ => ev.Text(v),
    };
}
