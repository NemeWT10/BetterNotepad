namespace BetterNotepad.Markdown;

/// <summary>Divides the width of a table between its columns (no UI types: plain numbers in, plain numbers out).</summary>
internal static class TableWidths
{
    /// <summary>Text scale and side padding of the cells, from the normal look to the tightest one.</summary>
    public static readonly (double Scale, double Side)[] Steps = [(1, 13), (0.94, 10), (0.88, 8), (0.82, 6), (0.76, 5)];

    /// <summary>Tables up to this width keep the width of their text; bigger ones fill the readable column.</summary>
    private const double Compact = 440;

    /// <summary>Columns are not narrower than this while there is room.</summary>
    private const double Airy = 64;

    /// <param name="word">Per column: the widest text that should not be broken, without padding.</param>
    /// <param name="line">Per column: the widest text on one line, without padding.</param>
    /// <param name="room">Width of the readable column.</param>
    /// <param name="wide">Width a table that does not fit may take (the free page margins included).</param>
    /// <returns>Column widths, padding included, and the entry of <see cref="Steps"/> they are meant for.</returns>
    public static (double[] Widths, int Step) Of(double[] word, double[] line, double room, double wide)
    {
        var n = word.Length;
        var low = new double[n];
        var high = new double[n];
        for (var step = 0; ; step++)
        {
            var (scale, side) = Steps[step];
            var pad = 2 * side + 2; // the line between columns and rounding
            // one very long word (a path, an address) is broken rather than paid for by all the other columns
            var limit = Math.Max(110, wide * 0.4);
            for (var i = 0; i < n; i++)
            {
                high[i] = Math.Max(word[i], line[i]) * scale + pad;
                low[i] = Math.Min(word[i] * scale, limit) + pad;
            }

            var least = low.Sum();
            if (least > wide)
            {
                if (step < Steps.Length - 1) continue;
                return (Share(new double[n], low, null, wide), step);
            }

            var all = high.Sum();
            var use = least > room ? Math.Min(wide, Math.Max(room, all)) : room;
            if (all > use) return (Share(low, high, high, use), step);
            if (all > Compact) return (high.Select(h => h * use / all).ToArray(), step);
            var airy = high.Select(h => Math.Max(h, Airy)).ToArray();
            return (airy.Sum() <= room ? airy : high, step);
        }
    }

    /// <summary>
    /// Divides <paramref name="room"/> between the columns, each within its limits. Short columns reach their full width first;
    /// the rest goes to the long ones, more to the longer (by the square root, so that one essay does not starve another).
    /// </summary>
    private static double[] Share(double[] low, double[] high, double[]? weightOf, double room)
    {
        var weight = weightOf?.Select(w => Math.Sqrt(Math.Max(1, w))).ToArray();
        double Width(int i, double level) => Math.Clamp(level * (weight?[i] ?? 1), low[i], Math.Max(low[i], high[i]));
        double from = 0, to = room + high.Max();
        for (var k = 0; k < 60; k++)
        {
            var level = (from + to) / 2;
            double sum = 0;
            for (var i = 0; i < low.Length; i++) sum += Width(i, level);
            if (sum > room) to = level;
            else from = level;
        }

        return low.Select((_, i) => Width(i, from)).ToArray();
    }
}
