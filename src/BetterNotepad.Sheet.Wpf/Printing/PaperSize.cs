namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>Sizes of the papers Windows has numbers for.</summary>
internal static class PaperSize
{
    private const double Mm = 1 / 25.4;

    /// <summary>Inches, upright; unknown numbers give A4.</summary>
    public static (double Width, double Height) Of(int number) => number switch
    {
        1 or 2 => (8.5, 11), 3 or 17 => (11, 17), 4 => (17, 11), 5 => (8.5, 14), 6 => (5.5, 8.5), 7 => (7.25, 10.5), 8 => (297 * Mm, 420 * Mm), 11 => (148 * Mm, 210 * Mm), 12 => (257 * Mm, 364 * Mm), 13 => (182 * Mm, 257 * Mm),
        14 => (8.5, 13), 15 => (215 * Mm, 275 * Mm), 16 => (10, 14), 20 => (4.125, 9.5), 27 => (110 * Mm, 220 * Mm), 28 => (162 * Mm, 229 * Mm), 29 => (324 * Mm, 458 * Mm), 30 => (229 * Mm, 324 * Mm), 31 => (114 * Mm, 162 * Mm),
        33 => (250 * Mm, 353 * Mm), 34 => (176 * Mm, 250 * Mm), 35 => (125 * Mm, 176 * Mm), 37 => (3.875, 7.5), 41 => (8.5, 13), 43 => (100 * Mm, 148 * Mm), 66 => (420 * Mm, 594 * Mm), 70 => (105 * Mm, 148 * Mm), 88 => (128 * Mm, 182 * Mm),
        _ => (210 * Mm, 297 * Mm),
    };
}
