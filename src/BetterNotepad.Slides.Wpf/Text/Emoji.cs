using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Which characters are shown as colored pictures, and the glyph several of them make together (a person with a skin color, a profession, a family).</summary>
internal static class Emoji
{
    private const string Family = "Segoe UI Emoji";

    /// <summary>The font for them; null when this computer has none.</summary>
    public static FontFace? Font => FontLibrary.Get(Family) is { IsSubstitute: false } f ? f : null;

    /// <summary>Signs of the older blocks that are pictures by default.</summary>
    private static readonly HashSet<int> Pictures =
    [
        0x231A, 0x231B, 0x23E9, 0x23EA, 0x23EB, 0x23EC, 0x23F0, 0x23F3, 0x2614, 0x2615, 0x2648, 0x2649, 0x264A, 0x264B, 0x264C, 0x264D, 0x264E, 0x264F, 0x2650, 0x2651, 0x2652, 0x2653, 0x267F, 0x2693, 0x26A1, 0x26BD, 0x26BE,
        0x26C4, 0x26C5, 0x26CE, 0x26D4, 0x26EA, 0x26F2, 0x26F3, 0x26F5, 0x26FA, 0x26FD, 0x2705, 0x270A, 0x270B, 0x2728, 0x274C, 0x274E, 0x2753, 0x2754, 0x2755, 0x2757, 0x2795, 0x2796, 0x2797, 0x27B0, 0x27BF, 0x2B50, 0x2B55,
    ];

    /// <summary>Whether a picture begins here: by itself, or because the sign for "as a picture" follows.</summary>
    public static bool Begins(string text, int i, int code) => code is >= 0x1F000 and <= 0x1FBFF || code < 0x10000 && (Pictures.Contains(code) || i + 1 < text.Length && text[i + 1] == '\uFE0F' && code > 0x80);

    /// <summary>The one glyph a whole sequence stands for, 0 when there is none.</summary>
    public static ushort Whole(FontFace font, string text, int from, int to)
    {
        Span<ushort> glyphs = stackalloc ushort[24];
        var n = 0;
        for (var i = from; i < to && n < glyphs.Length;)
        {
            int code = char.IsHighSurrogate(text[i]) && i + 1 < to ? char.ConvertToUtf32(text[i], text[i + 1]) : text[i];
            i += code > 0xFFFF ? 2 : 1;
            if (code != 0xFE0F) glyphs[n++] = font.GlyphOf(code);
        }
        return n == 1 ? glyphs[0] : n > 1 && font.Compose(glyphs[..n], out var whole) == n ? whole : (ushort)0;
    }
}
