namespace BetterNotepad.Office.Charts;

/// <summary>The range and steps of a value axis. For a logarithmic one the numbers are the values themselves, steps are powers.</summary>
public sealed record AxisScale(double Min, double Max, double Major, double Minor, double? LogBase = null)
{
    /// <summary>
    /// Excel's automatic scale: the maximum leaves 5 % of the data's range above the largest value, the minimum is zero unless the
    /// values differ by less than a sixth of the largest one, steps are 1, 2 or 5 times a power of ten — the smallest that gives
    /// no more than <paramref name="maxSteps"/> steps. Fixed parts are kept.
    /// </summary>
    /// <param name="headroom">The part of the range left free: bubbles need more, radar charts have none.</param>
    /// <param name="fromAxis">On an axis that does not start at zero the free part is one of the whole axis, not only of the values (PowerPoint).</param>
    public static AxisScale Automatic(double low, double high, double? min, double? max, double? major, double? minor, int maxSteps, double? logBase = null, double headroom = 0.05, bool fromAxis = false)
    {
        if (!double.IsFinite(low) || !double.IsFinite(high) || low > high) (low, high) = (0, 1);
        if (logBase is > 1 and var b) return Logarithmic(low, high, min, max, major, b);

        if (low == high)
        {
            // one value: from zero to it
            if (high > 0) low = 0;
            else if (low < 0) high = 0;
            else high = 1;
        }
        double from, to;
        var range = high - low;
        if (low >= 0)
        {
            var near = range < high / 6;
            from = near ? low - range / 2 : 0;
            to = high + headroom * (!near ? high : fromAxis ? range * 1.5 : range);
        }
        else if (high <= 0)
        {
            var near = range < -low / 6;
            to = near ? high + range / 2 : 0;
            from = low - headroom * (!near ? -low : fromAxis ? range * 1.5 : range);
        }
        else
        {
            from = low - headroom * range;
            to = high + headroom * range;
        }
        if (min is { } m) from = m;
        if (max is { } x) to = x;
        if (to <= from) to = min is null && max is not null ? to : from + 1;
        if (to <= from) from = to - 1;

        maxSteps = Math.Max(maxSteps, 1);
        var step = major ?? NiceStep(from, to, min is not null, max is not null, maxSteps);
        // a fixed step on a huge range must not make millions of lines
        if ((to - from) / step > 2000) step = NiceStep(from, to, min is not null, max is not null, maxSteps);
        var lower = min ?? Down(from, step);
        var upper = max ?? Up(to, step);
        return new AxisScale(lower, upper, step, minor is > 0 and var mi && mi <= step ? mi : step / (Mantissa(step) == 2 ? 4 : 5));
    }

    private static double NiceStep(double from, double to, bool fixedFrom, bool fixedTo, int maxSteps)
    {
        var power = Math.Pow(10, Math.Floor(Math.Log10((to - from) / maxSteps)) - 1);
        for (var i = 0; i < 12; i++, power *= 10)
            foreach (var m in new[] { 1.0, 2, 5 })
            {
                var step = m * power;
                double lower = fixedFrom ? from : Down(from, step), upper = fixedTo ? to : Up(to, step);
                if ((upper - lower) / step <= maxSteps + 1e-6) return Clean(step);
            }
        return to - from;
    }

    private static AxisScale Logarithmic(double low, double high, double? min, double? max, double? major, double b)
    {
        if (high <= 0) (low, high) = (1, b);
        if (low <= 0) low = Math.Min(1, high);
        var from = min is > 0 and var m ? m : Math.Min(Math.Pow(b, Math.Floor(Math.Log(low, b) + 1e-9)), 1 > high ? double.MaxValue : low >= 1 ? 1 : double.MaxValue);
        var to = max is > 0 and var x ? x : Math.Pow(b, Math.Ceiling(Math.Log(high, b) - 1e-9));
        if (to <= from) to = from * b;
        return new AxisScale(from, to, major is > 1 and var s ? s : b, b, b);
    }

    private static int Mantissa(double step) => (int)Math.Round(step / Math.Pow(10, Math.Floor(Math.Log10(step) + 1e-9)));

    private static double Down(double v, double step) => Clean(Math.Floor(v / step + 1e-9) * step);

    private static double Up(double v, double step) => Clean(Math.Ceiling(v / step - 1e-9) * step);

    /// <summary>Removes the dust of binary fractions (0.30000000000000004).</summary>
    private static double Clean(double v) => v == 0 || !double.IsFinite(v) ? v : double.Parse(v.ToString("G12", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The values of the major steps.</summary>
    public IEnumerable<double> Steps()
    {
        if (LogBase is not null)
        {
            for (var v = Min; v <= Max * (1 + 1e-9); v *= Major) yield return v;
            yield break;
        }
        // steps count from the minimum, as in Excel
        var n = (int)Math.Min(Math.Floor((Max - Min) / Major + 1e-6), 5000);
        for (var i = 0; i <= n; i++) yield return Clean(Min + i * Major);
    }

    public IEnumerable<double> MinorSteps()
    {
        if (LogBase is { } b)
        {
            for (var v = Min; v < Max; v *= b)
                for (var k = 2; k < b; k++)
                    if (v * k <= Max) yield return v * k;
            yield break;
        }
        var n = (int)Math.Min(Math.Floor((Max - Min) / Minor + 1e-6), 5000);
        for (var i = 0; i <= n; i++) yield return Clean(Min + i * Minor);
    }

    /// <summary>Where a value lies, 0 at the minimum, 1 at the maximum.</summary>
    public double Position(double v) => LogBase is null ? (v - Min) / (Max - Min) : (Math.Log(Math.Max(v, double.Epsilon)) - Math.Log(Min)) / (Math.Log(Max) - Math.Log(Min));
}
