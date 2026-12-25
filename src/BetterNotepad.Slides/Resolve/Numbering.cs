using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>Automatic numbers of paragraphs: which number each has and how a scheme writes it.</summary>
public static class Numbering
{
    /// <summary>
    /// The number of every paragraph, null for those without. A count goes on over paragraphs of deeper levels and starts anew after a
    /// paragraph of its own level without a number or with another scheme, and after one of a higher level. Empty paragraphs show no
    /// number and are not counted.
    /// </summary>
    public static ImmutableArray<int?> NumbersOf(TextBody body, TextStyles styles)
    {
        var numbers = ImmutableArray.CreateBuilder<int?>(body.Paragraphs.Length);
        var counts = new (NumberBullet? Scheme, int Next)[9];
        foreach (var p in body.Paragraphs)
        {
            var look = styles.Of(p);
            if (p.Length == 0)
            {
                numbers.Add(null);
                continue;
            }
            for (var deeper = look.Level + 1; deeper < 9; deeper++) counts[deeper] = default;
            if (look.Bullet is not NumberBullet n)
            {
                counts[look.Level] = default;
                numbers.Add(null);
                continue;
            }
            ref var count = ref counts[look.Level];
            if (count.Scheme != n) count = (n, n.StartAt);
            numbers.Add(count.Next++);
        }
        return numbers.MoveToImmutable();
    }

    /// <summary>A number as a scheme writes it: "3.", "c)", "(iii)"….</summary>
    public static string Write(string scheme, int number)
    {
        var (core, style) = Split(scheme);
        return style switch { "ParenBoth" => "(" + Of(core) + ")", "ParenR" => Of(core) + ")", "Period" => Of(core) + ".", "Minus" => "- " + Of(core) + " -", _ => Of(core) };

        string Of(string kind) => kind switch
        {
            "alphaLc" => Letters(number).ToLowerInvariant(),
            "alphaUc" => Letters(number),
            "romanLc" => Roman(number).ToLowerInvariant(),
            "romanUc" => Roman(number),
            "arabicDb" => string.Concat(number.ToString(CultureInfo.InvariantCulture).Select(static c => (char)(c + 0xFEE0))),
            "circleNumDb" or "circleNumWdWhite" when number is >= 1 and <= 20 => ((char)(0x2460 + number - 1)).ToString(),
            "circleNumWdBlack" when number is >= 1 and <= 10 => ((char)(0x2776 + number - 1)).ToString(),
            "ea1Chs" or "ea1Cht" or "ea1JpnKor" or "ea1JpnChsDb" => Chinese(number),
            "hindiNum" or "hindiAlpha" or "hindiAlpha1" => string.Concat(number.ToString(CultureInfo.InvariantCulture).Select(static c => (char)(c - '0' + 0x966))),
            "thaiNum" or "thaiAlpha" => string.Concat(number.ToString(CultureInfo.InvariantCulture).Select(static c => (char)(c - '0' + 0xE50))),
            _ => number.ToString(CultureInfo.InvariantCulture),
        };
    }

    private static (string Core, string Style) Split(string scheme)
    {
        foreach (var style in new[] { "ParenBoth", "ParenR", "Period", "Plain", "Minus" })
            if (scheme.EndsWith(style, StringComparison.Ordinal)) return (scheme[..^style.Length], style);
        return (scheme, "");
    }

    /// <summary>A … Z, AA, BB … as PowerPoint counts on.</summary>
    private static string Letters(int n) => n < 1 ? "" : new string((char)('A' + (n - 1) % 26), Math.Min((n - 1) / 26 + 1, 30));

    private static string Roman(int n)
    {
        if (n is < 1 or > 3999) return n.ToString(CultureInfo.InvariantCulture);
        var sb = new StringBuilder();
        foreach (var (value, text) in new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
            for (; n >= value; n -= value) sb.Append(text);
        return sb.ToString();
    }

    private static string Chinese(int n)
    {
        const string digits = "〇一二三四五六七八九";
        return n switch { < 1 or > 99 => string.Concat(n.ToString(CultureInfo.InvariantCulture).Select(c => digits[c - '0'])), 10 => "十", < 20 => "十" + digits[n - 10], _ => digits[n / 10] + "十" + (n % 10 == 0 ? "" : digits[n % 10].ToString()) };
    }
}

/// <summary>What fields show.</summary>
public static class FieldText
{
    /// <summary>The text of a field on a slide.</summary>
    /// <param name="number">The slide's number (<see cref="Presentation.NumberOf"/>); null on layouts and masters, where "‹#›" stands.</param>
    /// <param name="language">The language of its text: dates follow it.</param>
    public static string Of(FieldObject field, int? number, DateTime now, string? language)
    {
        if (field.IsSlideNumber) return number is { } n ? n.ToString(CultureInfo.InvariantCulture) : "‹#›";
        return field.IsDate && DateFormat(field.Type, CultureOf(language)) is { } format ? now.ToString(format, CultureOf(language)) : field.Shown;
    }

    private static CultureInfo CultureOf(string? language)
    {
        try
        {
            return language is { Length: > 0 } ? CultureInfo.GetCultureInfo(language) : CultureInfo.InvariantCulture;
        }
        catch (CultureNotFoundException)
        {
            return CultureInfo.InvariantCulture;
        }
    }

    /// <summary>The kinds a user can choose from, "datetime1" … "datetime13".</summary>
    public static IEnumerable<string> DateTypes => Enumerable.Range(1, 13).Select(static i => "datetime" + i.ToString(CultureInfo.InvariantCulture));

    private static string? DateFormat(string type, CultureInfo culture)
    {
        var f = culture.DateTimeFormat;
        var english = culture.Name.Length == 0 || culture.TwoLetterISOLanguageName == "en";
        return type switch
        {
            "datetime1" or "datetimeFigureOut" or "datetime" => f.ShortDatePattern,
            "datetime2" => f.LongDatePattern.Contains("dddd", StringComparison.Ordinal) ? f.LongDatePattern : "dddd, " + f.LongDatePattern,
            "datetime3" => "d MMMM yyyy",
            "datetime4" => english ? "MMMM d, yyyy" : "yyyy-MM-dd",
            "datetime5" => "d-MMM-yy",
            "datetime6" => "MMMM yy",
            "datetime7" => "MMM-yy",
            "datetime8" => f.ShortDatePattern + " " + f.ShortTimePattern,
            "datetime9" => f.ShortDatePattern + " " + f.LongTimePattern,
            "datetime10" => "HH:mm",
            "datetime11" => "HH:mm:ss",
            "datetime12" => "h:mm tt",
            "datetime13" => "h:mm:ss tt",
            _ => null,
        };
    }
}
