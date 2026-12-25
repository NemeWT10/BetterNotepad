using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>
/// Letters of the math alphabets. Documents hold plain letters plus a style ("x", italic); the font has the drawn forms at code
/// points of their own (U+1D465). This maps between the two.
/// </summary>
public static class MathLetters
{
    // capital A of every alphabet, by face: plain, italic, bold, bold italic (small a is 26 further)
    private const int Bold = 0x1D400, Italic = 0x1D434, BoldItalic = 0x1D468, Script = 0x1D49C, BoldScript = 0x1D4D0, Fraktur = 0x1D504, Double = 0x1D538, BoldFraktur = 0x1D56C, Sans = 0x1D5A0,
        SansBold = 0x1D5D4, SansItalic = 0x1D608, SansBoldItalic = 0x1D63C, Mono = 0x1D670;

    /// <summary>Letters that were in Unicode before the alphabets: their places in the blocks are holes.</summary>
    private static readonly Dictionary<int, int> Holes = new()
    {
        [Italic + 26 + 'h' - 'a'] = 0x210E,
        [Script + 1] = 0x212C, [Script + 4] = 0x2130, [Script + 5] = 0x2131, [Script + 7] = 0x210B, [Script + 8] = 0x2110, [Script + 11] = 0x2112, [Script + 12] = 0x2133, [Script + 17] = 0x211B,
        [Script + 26 + 4] = 0x212F, [Script + 26 + 6] = 0x210A, [Script + 26 + 14] = 0x2134,
        [Fraktur + 2] = 0x212D, [Fraktur + 7] = 0x210C, [Fraktur + 8] = 0x2111, [Fraktur + 17] = 0x211C, [Fraktur + 25] = 0x2128,
        [Double + 2] = 0x2102, [Double + 7] = 0x210D, [Double + 13] = 0x2115, [Double + 15] = 0x2119, [Double + 16] = 0x211A, [Double + 17] = 0x211D, [Double + 25] = 0x2124,
    };

    private static readonly Dictionary<int, int> Unholes = Holes.ToDictionary(h => h.Value, h => h.Key);

    /// <summary>The Greek blocks: capital alpha of bold, italic, bold italic, sans bold, sans bold italic; 58 places each.</summary>
    private static readonly int[] GreekBlocks = [0x1D6A8, 0x1D6E2, 0x1D71C, 0x1D756, 0x1D790];

    /// <summary>What stands after omega in every Greek block: ∂ ϵ ϑ ϰ ϕ ϱ ϖ; the nabla is place 25, ϴ place 17.</summary>
    private static readonly int[] GreekTail = [0x2202, 0x03F5, 0x03D1, 0x03F0, 0x03D5, 0x03F1, 0x03D6];

    /// <summary>The code point to draw for a character of a document.</summary>
    public static int Map(int c, MathRunStyle style)
    {
        if (style.Normal) return c;
        bool bold = style.Face is MathFace.Bold or MathFace.BoldItalic, italic = style.Face is MathFace.Italic or MathFace.BoldItalic;
        if (c is >= 'A' and <= 'Z' or >= 'a' and <= 'z')
        {
            var index = c <= 'Z' ? c - 'A' : c - 'a' + 26;
            var block = style.Alphabet switch
            {
                MathAlphabet.Script => bold ? BoldScript : Script,
                MathAlphabet.Fraktur => bold ? BoldFraktur : Fraktur,
                MathAlphabet.DoubleStruck => Double,
                MathAlphabet.SansSerif => bold ? italic ? SansBoldItalic : SansBold : italic ? SansItalic : Sans,
                MathAlphabet.Monospace => Mono,
                _ => bold ? italic ? BoldItalic : Bold : italic ? Italic : 0,
            };
            if (block == 0) return c;
            var mapped = block + index;
            return Holes.GetValueOrDefault(mapped, mapped);
        }
        if (c is >= '0' and <= '9')
        {
            return style.Alphabet switch
            {
                MathAlphabet.DoubleStruck => 0x1D7D8 + c - '0',
                MathAlphabet.SansSerif => (bold ? 0x1D7EC : 0x1D7E2) + c - '0',
                MathAlphabet.Monospace => 0x1D7F6 + c - '0',
                _ => bold ? 0x1D7CE + c - '0' : c,
            };
        }
        if (c < 0x100) return c;
        if (GreekIndex(c) is >= 0 and var g)
        {
            if (style.Alphabet == MathAlphabet.SansSerif && bold) return (italic ? 0x1D790 : 0x1D756) + g;
            if (style.Alphabet is not (MathAlphabet.Roman or MathAlphabet.SansSerif)) return c;
            return bold ? (italic ? 0x1D71C : 0x1D6A8) + g : italic ? 0x1D6E2 + g : c;
        }
        if (italic && !bold && style.Alphabet == MathAlphabet.Roman)
        {
            if (c == 0x131) return 0x1D6A4;
            if (c == 0x237) return 0x1D6A5;
        }
        return c;
    }

    private static int GreekIndex(int c)
    {
        if (c is >= 0x391 and <= 0x3A9 && c != 0x3A2) return c - 0x391;
        if (c == 0x3F4) return 17;
        if (c == 0x2207) return 25;
        if (c is >= 0x3B1 and <= 0x3C9) return c - 0x3B1 + 26;
        var t = Array.IndexOf(GreekTail, c);
        return t < 0 ? -1 : 51 + t;
    }

    private static int GreekOf(int index) => index switch { < 17 => 0x391 + index, 17 => 0x3F4, < 25 => 0x391 + index, 25 => 0x2207, < 51 => 0x3B1 + index - 26, _ => GreekTail[index - 51] };

    /// <summary>
    /// The plain character and the style of a letter that comes as a drawn form (pasted "𝑥", files of other programs); false for
    /// every other character.
    /// </summary>
    public static bool TryUnmap(int c, out int plain, out MathRunStyle style)
    {
        style = MathRunStyle.Default;
        plain = c;
        if (c == 0x210E)
        {
            plain = 'h';
            return true;
        }
        if (c < 0x1D400)
        {
            if (!Unholes.TryGetValue(c, out var hole)) return false;
            c = hole;
        }
        if (c is 0x1D6A4 or 0x1D6A5)
        {
            plain = c == 0x1D6A4 ? 0x131 : 0x237;
            return true;
        }
        if (c is >= 0x1D7CE and <= 0x1D7FF)
        {
            var n = c - 0x1D7CE;
            plain = '0' + n % 10;
            style = (n / 10) switch
            {
                0 => new MathRunStyle { Face = MathFace.Bold },
                1 => new MathRunStyle { Alphabet = MathAlphabet.DoubleStruck, Face = MathFace.Plain },
                2 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Plain },
                3 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Bold },
                _ => new MathRunStyle { Alphabet = MathAlphabet.Monospace, Face = MathFace.Plain },
            };
            return true;
        }
        if (c is >= 0x1D6A8 and <= 0x1D7C9)
        {
            int block = (c - 0x1D6A8) / 58, index = (c - 0x1D6A8) % 58;
            plain = GreekOf(index);
            style = block switch
            {
                0 => new MathRunStyle { Face = MathFace.Bold },
                1 => MathRunStyle.Default,
                2 => new MathRunStyle { Face = MathFace.BoldItalic },
                3 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Bold },
                _ => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.BoldItalic },
            };
            return true;
        }
        if (c is < 0x1D400 or > 0x1D6A3) return false;
        int alphabet = (c - 0x1D400) / 52, letter = (c - 0x1D400) % 52;
        plain = letter < 26 ? 'A' + letter : 'a' + letter - 26;
        style = alphabet switch
        {
            0 => new MathRunStyle { Face = MathFace.Bold },
            1 => MathRunStyle.Default,
            2 => new MathRunStyle { Face = MathFace.BoldItalic },
            3 => new MathRunStyle { Alphabet = MathAlphabet.Script, Face = MathFace.Plain },
            4 => new MathRunStyle { Alphabet = MathAlphabet.Script, Face = MathFace.Bold },
            5 => new MathRunStyle { Alphabet = MathAlphabet.Fraktur, Face = MathFace.Plain },
            6 => new MathRunStyle { Alphabet = MathAlphabet.DoubleStruck, Face = MathFace.Plain },
            7 => new MathRunStyle { Alphabet = MathAlphabet.Fraktur, Face = MathFace.Bold },
            8 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Plain },
            9 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Bold },
            10 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Italic },
            11 => new MathRunStyle { Alphabet = MathAlphabet.SansSerif, Face = MathFace.BoldItalic },
            _ => new MathRunStyle { Alphabet = MathAlphabet.Monospace, Face = MathFace.Plain },
        };
        return true;
    }

    /// <summary>A run of drawn forms and plain characters cut into runs of plain characters with styles.</summary>
    public static IEnumerable<MathRun> Normalize(string text, MathRunStyle style, MathTextProps props)
    {
        var sb = new StringBuilder();
        var current = style;
        foreach (var rune in text.EnumerateRunes())
        {
            var s = style;
            var c = rune.Value;
            if (!style.Normal && TryUnmap(c, out var plain, out var own))
            {
                s = own;
                c = plain;
            }
            if (s != current && sb.Length > 0)
            {
                yield return new MathRun(sb.ToString(), current, props);
                sb.Clear();
            }
            current = s;
            sb.Append(char.ConvertFromUtf32(c));
        }
        if (sb.Length > 0) yield return new MathRun(sb.ToString(), current, props);
    }

    /// <summary>A character that joins the one before it (accents, variation selectors).</summary>
    public static bool IsCombining(int c) => c >= 0x300 && CharUnicodeInfo.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.SpacingCombiningMark;
}
