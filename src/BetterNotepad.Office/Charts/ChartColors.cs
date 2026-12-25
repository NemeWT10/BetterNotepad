using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Charts;

/// <summary>The colors Office gives to parts of a chart whose file names none: by the chart style number (1…48) and the theme.</summary>
public static class ChartColors
{
    /// <summary>The color of series (or slice) <paramref name="index"/> of <paramref name="count"/>.</summary>
    public static Rgba Series(Theme theme, int style, int index, int count)
    {
        // styles come in rows of eight: gray, all accents, then one accent each in shades
        var column = (Math.Clamp(style, 1, 48) - 1) % 8;
        if (column == 1)
        {
            // every six colors begin a new round of shades; the rounds are counted as if there were one more color
            return Vary(theme.Color("accent" + (index % 6 + 1)) ?? Rgba.Black, index / 6, count / 6 + 1);
        }
        if (column == 0)
        {
            // the gray row uses fixed tints of the text color
            double[] tints = [0.885, 0.55, 0.78, 0.925, 0.70, 0.30];
            var (h, s, l) = ColorMath.ToHsl(theme.Color("tx1") ?? Rgba.Black);
            return ColorMath.FromHsl(h, s, l + (1 - l) * (1 - tints[index % tints.Length]));
        }
        return Vary(theme.Color("accent" + (column - 1)) ?? Rgba.Black, index, Math.Max(count, 1));
    }

    /// <summary>Step <paramref name="i"/> of <paramref name="n"/> from a dark to a light version of a color, the color itself in the middle.</summary>
    private static Rgba Vary(Rgba c, int i, int n)
    {
        var p = (i + 1.0) / (n + 1);
        return Math.Abs(p - 0.5) < 1e-9 ? c : p < 0.5 ? ColorMath.Shade(c, 0.3 + 1.4 * p) : ColorMath.Tint(c, 0.3 + 1.4 * Math.Max(1 - p, 0));
    }

    /// <summary>Axis lines, gridlines and the frame of charts without a look of their own: the text color at 75 % tint.</summary>
    public static Rgba Lines(Theme theme)
    {
        var (h, s, l) = ColorMath.ToHsl(theme.Color("tx1") ?? Rgba.Black);
        return ColorMath.FromHsl(h, s, l + (1 - l) * 0.525);
    }

    private static readonly string[] Symbols = ["diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash"];

    /// <summary>The automatic marker of a series.</summary>
    public static string Symbol(int index) => Symbols[index % Symbols.Length];
}
