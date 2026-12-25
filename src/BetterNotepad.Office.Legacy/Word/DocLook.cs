using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Colors, borders, shading and names shared by characters, paragraphs, tables and pages.</summary>
internal static class DocLook
{
    private static readonly string[] Colors =
        ["auto", "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0"];

    private static readonly string[] Highlights =
        ["none", "black", "blue", "cyan", "green", "magenta", "red", "yellow", "white", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray"];

    private static readonly string[] Lines =
    [
        "none", "single", "thick", "double", "single", "single", "dotted", "dashed", "dotDash", "dotDotDash", "triple", "thinThickSmallGap", "thickThinSmallGap", "thinThickThinSmallGap", "thinThickMediumGap",
        "thickThinMediumGap", "thinThickThinMediumGap", "thinThickLargeGap", "thickThinLargeGap", "thinThickThinLargeGap", "wave", "doubleWave", "dashSmallGap", "dashDotStroked", "threeDEmboss", "threeDEngrave",
        "outset", "inset",
    ];

    private static readonly string[] Patterns =
    [
        "clear", "solid", "pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90", "horzStripe", "vertStripe", "reverseDiagStripe", "diagStripe", "horzCross",
        "diagCross", "thinHorzStripe", "thinVertStripe", "thinReverseDiagStripe", "thinDiagStripe", "thinHorzCross", "thinDiagCross",
    ];

    public static string Color(int index) => Colors.ElementAtOrDefault(index) ?? "auto";

    public static string Highlight(int index) => Highlights.ElementAtOrDefault(index) ?? "none";

    /// <summary>A full color: red, green, blue; the last byte says "automatic".</summary>
    public static string Color(ReadOnlySpan<byte> b) => b.Length < 4 || b[3] != 0 ? "auto" : $"{b[0]:X2}{b[1]:X2}{b[2]:X2}";

    /// <summary>A border of the newer (8 bytes) or older kind (4 bytes) as an element; "nil" when it says there is none.</summary>
    public static string Border(string element, ReadOnlySpan<byte> b)
    {
        int width, type, space;
        string color;
        if (b.Length >= 8) (color, width, type, space) = (Color(b), b[4], b[5], b[6]);
        else if (b.Length >= 4) (width, type, color, space) = (b[0], b[1], Color(b[2]), b[3]);
        else return "";
        if (type == 0xFF) return $"<w:{element} w:val=\"nil\"/>";
        if (type == 0) return $"<w:{element} w:val=\"none\" w:sz=\"0\" w:space=\"0\" w:color=\"auto\"/>";
        var name = Lines.ElementAtOrDefault(type) ?? "single";
        return $"<w:{element} w:val=\"{name}\" w:sz=\"{width}\" w:space=\"{space & 0x1F}\"{((space & 0x20) != 0 ? " w:shadow=\"1\"" : "")}{((space & 0x40) != 0 ? " w:frame=\"1\"" : "")} w:color=\"{color}\"/>";
    }

    /// <summary>Shading of the newer (10 bytes) or older kind (2 bytes); null when there is nothing to paint.</summary>
    public static (string Pattern, string Color, string Fill)? Shading(ReadOnlySpan<byte> b)
    {
        if (b.Length >= 10)
        {
            var pattern = DocFile.U16(b, 8);
            return pattern == 0xFFFF ? null : (Pattern(pattern), Color(b), Color(b[4..]));
        }
        if (b.Length < 2) return null;
        var old = DocFile.U16(b, 0);
        return old == 0xFFFF ? null : (Pattern(old >> 10), Color(old & 31), Color(old >> 5 & 31));
    }

    public static string ShadingXml((string Pattern, string Color, string Fill) s) => $"<w:shd w:val=\"{s.Pattern}\" w:color=\"{s.Color}\" w:fill=\"{s.Fill}\"/>";

    private static string Pattern(int number) => number switch
    {
        >= 0 and < 26 => Patterns[number], 0x25 => "pct12", 0x26 => "pct15", 0x2B => "pct35", 0x2C => "pct37", 0x2E => "pct45", 0x32 => "pct55", 0x34 => "pct62", 0x35 => "pct65", 0x39 => "pct85", 0x3A => "pct87",
        0x3C => "pct95", _ => "clear",
    };

    /// <summary>The kinds of numbers; many are of East Asian scripts.</summary>
    public static string NumberFormat(int nfc) => nfc switch
    {
        0 => "decimal", 1 => "upperRoman", 2 => "lowerRoman", 3 => "upperLetter", 4 => "lowerLetter", 5 => "ordinal", 6 => "cardinalText", 7 => "ordinalText", 8 => "hex", 9 => "chicago", 10 => "ideographDigital",
        11 => "japaneseCounting", 12 => "aiueo", 13 => "iroha", 14 => "decimalFullWidth", 15 => "decimalHalfWidth", 16 => "japaneseLegal", 17 => "japaneseDigitalTenThousand", 18 => "decimalEnclosedCircle",
        19 => "decimalFullWidth2", 20 => "aiueoFullWidth", 21 => "irohaFullWidth", 22 => "decimalZero", 23 => "bullet", 24 => "ganada", 25 => "chosung", 26 => "decimalEnclosedFullstop",
        27 => "decimalEnclosedParen", 28 => "decimalEnclosedCircleChinese", 29 => "ideographEnclosedCircle", 30 => "ideographTraditional", 31 => "ideographZodiac", 32 => "ideographZodiacTraditional",
        33 => "taiwaneseCounting", 34 => "ideographLegalTraditional", 35 => "taiwaneseCountingThousand", 36 => "taiwaneseDigital", 37 => "chineseCounting", 38 => "chineseLegalSimplified",
        39 => "chineseCountingThousand", 41 => "koreanDigital", 42 => "koreanCounting", 43 => "koreanLegal", 44 => "koreanDigital2", 45 => "hebrew1", 46 => "arabicAlpha", 47 => "hebrew2", 48 => "arabicAbjad",
        49 => "hindiVowels", 50 => "hindiConsonants", 51 => "hindiNumbers", 52 => "hindiCounting", 53 => "thaiLetters", 54 => "thaiNumbers", 55 => "thaiCounting", 56 => "vietnameseCounting", 57 => "numberInDash",
        58 => "russianLower", 59 => "russianUpper", 255 => "none", _ => "decimal",
    };

    /// <summary>A language number as its name ("pl-PL"); null when it is none.</summary>
    public static string? Language(int id)
    {
        if (id is 0 or 0x400 or 0x0800 or 0x1000 or 0x7F) return null;
        try
        {
            return CultureInfo.GetCultureInfo(id).Name is { Length: > 0 } name ? name : null;
        }
        catch (Exception e) when (e is CultureNotFoundException or ArgumentException)
        {
            return null;
        }
    }

    public static string Attr(string s) => XmlText.Attr(s);
}
