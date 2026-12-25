namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// Sine and cosine as Excel gets them: angles are reduced with a π of 64 bits, so SIN(PI()) shows 1.22515E-16 and not the 1.22465E-16 of
/// a correctly rounded library. Angles from 2^27 on are refused.
/// </summary>
internal static class Trigonometry
{
    /// <summary>What a 64-bit π has beyond the 53 bits of a double.</summary>
    private const double Rest = 565 / 4611686018427387904.0;

    private static double Reduce(double x, out int quadrant, out double low)
    {
        if (Math.Abs(x) >= 134217728) throw new EvalError(CellError.Num);
        var k = Math.Round(x / (Math.PI / 2));
        quadrant = (int)((long)k & 3);
        if (k == 0) { low = 0; return x; }
        // x - k·π/2 without losing what the product rounds away.
        var product = k * (Math.PI / 2);
        var error = Math.FusedMultiplyAdd(k, Math.PI / 2, -product);
        var r = x - product;
        low = -error - k * (Rest / 2);
        var sum = r + low;
        low -= sum - r;
        return sum;
    }

    public static double Sin(double x)
    {
        var r = Reduce(x, out var q, out var low);
        return q switch { 0 => Sine(r, low), 1 => Cosine(r, low), 2 => -Sine(r, low), _ => -Cosine(r, low) };
    }

    public static double Cos(double x)
    {
        var r = Reduce(x, out var q, out var low);
        return q switch { 0 => Cosine(r, low), 1 => -Sine(r, low), 2 => -Cosine(r, low), _ => Sine(r, low) };
    }

    public static double Tan(double x)
    {
        var r = Reduce(x, out var q, out var low);
        return (q & 1) == 0 ? Math.Tan(r) + low * (1 + Math.Tan(r) * Math.Tan(r)) : -Cosine(r, low) / Sine(r, low);
    }

    private static double Sine(double r, double low) => Math.Sin(r) + low * Math.Cos(r);

    private static double Cosine(double r, double low) => Math.Cos(r) - low * Math.Sin(r);
}
