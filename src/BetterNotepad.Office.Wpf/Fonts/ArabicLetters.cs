namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>
/// The joined forms of Arabic letters. Fonts for documents carry them under codes of their own (presentation forms), so letters can
/// be joined without a shaping engine; marks and rarer letters of other languages stay as they are.
/// </summary>
public static class ArabicLetters
{
    /// <summary>From U+0621: the code of the isolated form and how many forms follow (2 = isolated, final; 4 = also initial and medial).</summary>
    private static readonly (char Isolated, byte Forms)[] Letters =
    [
        ('\uFE80', 1), ('\uFE81', 2), ('\uFE83', 2), ('\uFE85', 2), ('\uFE87', 2), ('\uFE89', 4), ('\uFE8D', 2), ('\uFE8F', 4), ('\uFE93', 2), ('\uFE95', 4), ('\uFE99', 4), ('\uFE9D', 4), ('\uFEA1', 4),
        ('\uFEA5', 4), ('\uFEA9', 2), ('\uFEAB', 2), ('\uFEAD', 2), ('\uFEAF', 2), ('\uFEB1', 4), ('\uFEB5', 4), ('\uFEB9', 4), ('\uFEBD', 4), ('\uFEC1', 4), ('\uFEC5', 4), ('\uFEC9', 4), ('\uFECD', 4),
        default, default, default, default, default, ('\u0640', 0), ('\uFED1', 4), ('\uFED5', 4), ('\uFED9', 4), ('\uFEDD', 4), ('\uFEE1', 4), ('\uFEE5', 4), ('\uFEE9', 4), ('\uFEED', 2), ('\uFEEF', 2), ('\uFEF1', 4),
    ];

    private static (char Isolated, byte Forms) Of(char c) => c is >= '\u0621' and <= '\u064A' ? Letters[c - '\u0621'] : default;

    private static bool IsMark(char c) => c is >= '\u064B' and <= '\u065F' or '\u0670';

    /// <summary>The letter stretches or connects to the one after it.</summary>
    private static bool JoinsNext(char c) => c == '\u0640' || Of(c).Forms == 4;

    private static bool JoinsPrevious(char c) => c == '\u0640' || Of(c).Forms >= 2;

    /// <summary>The form a letter takes between its neighbors; <paramref name="taken"/> = the next letter is part of it (lam-alef).</summary>
    public static char Shape(string text, int i, out bool taken)
    {
        taken = false;
        var c = text[i];
        var (isolated, forms) = Of(c);
        if (forms == 0) return c;
        int before = i - 1, after = i + 1;
        while (before >= 0 && IsMark(text[before])) before--;
        while (after < text.Length && IsMark(text[after])) after++;
        bool previous = before >= 0 && forms >= 2 && JoinsNext(text[before]), next = after < text.Length && forms == 4 && JoinsPrevious(text[after]);
        if (c == '\u0644' && after == i + 1 && after < text.Length && text[after] switch { '\u0622' => '\uFEF5', '\u0623' => '\uFEF7', '\u0625' => '\uFEF9', '\u0627' => '\uFEFB', _ => '\0' } is not '\0' and var pair)
        {
            taken = true;
            return (char)(pair + (previous ? 1 : 0));
        }
        return (char)(isolated + (previous, next) switch { (false, false) => 0, (true, false) => 1, (false, true) => 2, _ => 3 });
    }
}
