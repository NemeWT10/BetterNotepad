namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// Bessel functions with the classic polynomial approximations (Abramowitz and Stegun 9.4 and 9.8) and recurrences. They are right to
/// about eight digits only, and Excel shows exactly these: BESSELJ(0,0) is 1.00000000283141 there.
/// </summary>
internal static class Bessel
{
    private const double TwoOverPi = 0.636619772;

    /// <summary>Coefficients from the constant term up.</summary>
    private static double Poly(double y, ReadOnlySpan<double> c)
    {
        double r = 0;
        for (var i = c.Length - 1; i >= 0; i--) r = r * y + c[i];
        return r;
    }

    private static double J0(double x)
    {
        var ax = Math.Abs(x);
        var y = x * x;
        if (ax < 8)
            return Poly(y, [57568490574.0, -13362590354.0, 651619640.7, -11214424.18, 77392.33017, -184.9052456]) / Poly(y, [57568490411.0, 1029532985.0, 9494680.718, 59272.64853, 267.8532712, 1]);
        var (p, q, z, a) = Far0(ax);
        return Math.Sqrt(TwoOverPi / ax) * (Math.Cos(a) * p - z * Math.Sin(a) * q);
    }

    private static (double P, double Q, double Z, double Angle) Far0(double x)
    {
        double z = 8 / x, y = z * z;
        return (Poly(y, [1, -0.1098628627e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6]), Poly(y, [-0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934935152e-7]), z, x - 0.785398164);
    }

    private static double J1(double x)
    {
        var ax = Math.Abs(x);
        var y = x * x;
        if (ax < 8)
            return x * Poly(y, [72362614232.0, -7895059235.0, 242396853.1, -2972611.439, 15704.48260, -30.16036606]) / Poly(y, [144725228442.0, 2300535178.0, 18583304.74, 99447.43394, 376.9991397, 1]);
        var (p, q, z, a) = Far1(ax);
        return Math.Sign(x) * Math.Sqrt(TwoOverPi / ax) * (Math.Cos(a) * p - z * Math.Sin(a) * q);
    }

    private static (double P, double Q, double Z, double Angle) Far1(double x)
    {
        double z = 8 / x, y = z * z;
        return (Poly(y, [1, 0.183105e-2, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6]), Poly(y, [0.04687499995, -0.2002690873e-3, 0.8449199096e-5, -0.88228987e-6, 0.105787412e-6]), z, x - 2.356194491);
    }

    private static double Y0(double x)
    {
        var y = x * x;
        if (x < 8)
            return Poly(y, [-2957821389.0, 7062834065.0, -512359803.6, 10879881.29, -86327.92757, 228.4622733]) / Poly(y, [40076544269.0, 745249964.8, 7189466.438, 47447.26470, 226.1030244, 1]) + TwoOverPi * J0(x) * Math.Log(x);
        var (p, q, z, a) = Far0(x);
        return Math.Sqrt(TwoOverPi / x) * (Math.Sin(a) * p + z * Math.Cos(a) * q);
    }

    private static double Y1(double x)
    {
        var y = x * x;
        if (x < 8)
            return x * Poly(y, [-0.4900604943e13, 0.1275274390e13, -0.5153438139e11, 0.7349264551e9, -0.4237922726e7, 0.8511937935e4])
                / Poly(y, [0.2499580570e14, 0.4244419664e12, 0.3733650367e10, 0.2245904002e8, 0.1020426050e6, 0.3549632885e3, 1]) + TwoOverPi * (J1(x) * Math.Log(x) - 1 / x);
        var (p, q, z, a) = Far1(x);
        return Math.Sqrt(TwoOverPi / x) * (Math.Sin(a) * p + z * Math.Cos(a) * q);
    }

    private static double I0(double x)
    {
        var ax = Math.Abs(x);
        if (ax < 3.75) return Poly(x / 3.75 * (x / 3.75), [1, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.360768e-1, 0.45813e-2]);
        return Math.Exp(ax) / Math.Sqrt(ax) * Poly(3.75 / ax, [0.39894228, 0.1328592e-1, 0.225319e-2, -0.157565e-2, 0.916281e-2, -0.2057706e-1, 0.2635537e-1, -0.1647633e-1, 0.392377e-2]);
    }

    private static double I1(double x)
    {
        var ax = Math.Abs(x);
        if (ax < 3.75) return x * Poly(x / 3.75 * (x / 3.75), [0.5, 0.87890594, 0.51498869, 0.15084934, 0.2658733e-1, 0.301532e-2, 0.32411e-3]);
        return Math.Sign(x) * Math.Exp(ax) / Math.Sqrt(ax) * Poly(3.75 / ax, [0.39894228, -0.3988024e-1, -0.362018e-2, 0.163801e-2, -0.1031555e-1, 0.2282967e-1, -0.2895312e-1, 0.1787654e-1, -0.420059e-2]);
    }

    private static double K0(double x) => x <= 2
        ? -Math.Log(x / 2) * I0(x) + Poly(x * x / 4, [-0.57721566, 0.42278420, 0.23069756, 0.3488590e-1, 0.262698e-2, 0.10750e-3, 0.74e-5])
        : Math.Exp(-x) / Math.Sqrt(x) * Poly(2 / x, [1.25331414, -0.7832358e-1, 0.2189568e-1, -0.1062446e-1, 0.587872e-2, -0.251540e-2, 0.53208e-3]);

    private static double K1(double x) => x <= 2
        ? Math.Log(x / 2) * I1(x) + 1 / x * Poly(x * x / 4, [1, 0.15443144, -0.67278579, -0.18156897, -0.1919402e-1, -0.110404e-2, -0.4686e-4])
        : Math.Exp(-x) / Math.Sqrt(x) * Poly(2 / x, [1.25331414, 0.23498619, -0.3655620e-1, 0.1504268e-1, -0.780353e-2, 0.325614e-2, -0.68245e-3]);

    public static double J(double x, int n)
    {
        if (n == 0) return J0(x);
        if (n == 1) return J1(x);
        var ax = Math.Abs(x);
        if (ax == 0) return 0;
        double result;
        if (ax > n) result = Up(J0(ax), J1(ax), ax, n, -1);
        else
        {
            // Downwards from a start far enough above, scaled by the sum of the even orders.
            var start = 2 * ((n + (int)Math.Sqrt(40.0 * n)) / 2);
            double next = 0, current = 1, sum = 0;
            result = 0;
            var even = false;
            for (var j = start; j > 0; j--)
            {
                (current, next) = (j * 2 / ax * current - next, current);
                if (Math.Abs(current) > 1e10) { current *= 1e-10; next *= 1e-10; result *= 1e-10; sum *= 1e-10; }
                if (even) sum += current;
                even = !even;
                if (j == n) result = next;
            }
            result /= 2 * sum - current;
        }
        return x < 0 && n % 2 == 1 ? -result : result;
    }

    public static double Y(double x, int n) => n == 0 ? Y0(x) : n == 1 ? Y1(x) : Up(Y0(x), Y1(x), x, n, -1);

    public static double K(double x, int n) => n == 0 ? K0(x) : n == 1 ? K1(x) : Up(K0(x), K1(x), x, n, 1);

    public static double I(double x, int n)
    {
        if (n == 0) return I0(x);
        if (n == 1) return I1(x);
        if (x == 0) return 0;
        var by = 2 / Math.Abs(x);
        double next = 0, current = 1, result = 0;
        for (var j = 2 * (n + (int)Math.Sqrt(40.0 * n)); j > 0; j--)
        {
            (current, next) = (next + j * by * current, current);
            if (Math.Abs(current) > 1e10) { result *= 1e-10; current *= 1e-10; next *= 1e-10; }
            if (j == n) result = next;
        }
        result *= I0(x) / current;
        return x < 0 && n % 2 == 1 ? -result : result;
    }

    private static double Up(double before, double current, double x, int n, int sign)
    {
        for (var j = 1; j < n; j++) (before, current) = (current, j * (2 / x) * current + sign * before);
        return current;
    }
}
