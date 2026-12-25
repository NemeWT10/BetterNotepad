namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>What the pictures of the Symbol and Wingdings fonts mean in Unicode, so that a bullet or a Greek letter copied out of a PDF is one.</summary>
internal static class SymbolText
{
    /// <summary>Symbol's letters from 0x20 to 0x7E and from 0xA0 to 0xFE; a space where nothing fits.</summary>
    private const string Low = " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼",
        High = "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪ 〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭";

    private static readonly Dictionary<int, char> Wingdings = new()
    {
        [0x22] = '✂', [0x28] = '☎', [0x2A] = '✉', [0x46] = '☞', [0x4A] = '☺', [0x4C] = '☹', [0x6C] = '●', [0x6D] = '❍', [0x6E] = '■', [0x6F] = '□', [0x70] = '❐', [0x71] = '❑', [0x72] = '❒', [0x75] = '◆', [0x76] = '❖',
        [0x77] = '⬥', [0x9E] = '·', [0x9F] = '•', [0xA1] = '○', [0xA7] = '▪', [0xA8] = '◻', [0xAB] = '★', [0xD8] = '➢', [0xDF] = '←', [0xE0] = '→', [0xE1] = '↑', [0xE2] = '↓', [0xE8] = '➔', [0xEF] = '⇦', [0xF0] = '⇨',
        [0xF1] = '⇧', [0xF2] = '⇩', [0xFB] = '✗', [0xFC] = '✓', [0xFD] = '☒', [0xFE] = '☑',
    };

    /// <param name="family">The font's name.</param>
    /// <param name="text">What the document has: a letter, or its twin in the private area (F020…F0FF).</param>
    public static string Readable(string family, string text)
    {
        if (text.Length != 1) return text;
        int c = text[0] is >= '\uF020' and <= '\uF0FF' ? text[0] - 0xF000 : text[0];
        if (c is < 0x20 or > 0xFF) return text;
        char? found = family switch
        {
            "Symbol" => c is >= 0x20 and <= 0x7E ? Low[c - 0x20] : c is >= 0xA0 and <= 0xFE ? High[c - 0xA0] : null,
            "Wingdings" => Wingdings.TryGetValue(c, out var w) ? w : null,
            _ => null,
        };
        return found is { } f && (f != ' ' || c == 0x20) ? f.ToString() : text;
    }
}
