namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// The special functions behind the statistical distributions and the error function. Densities are built from the saddle-point
/// forms of the binomial and the Poisson distribution, which lose no digits for large arguments; tails are computed as tails, not as 1 minus the rest.
/// </summary>
internal static class Special
{
    private const double LogRootTwoPi = 0.91893853320467274178, RootTwoPi = 2.5066282746310005024;

    // ---- small differences ----

    public static double Log1p(double x)
    {
        var u = 1 + x;
        return u == 1 ? x : Math.Log(u) * x / (u - 1);
    }

    public static double Expm1(double x)
    {
        if (Math.Abs(x) < 1e-5) return x * (1 + x / 2 * (1 + x / 3));
        var u = Math.Exp(x);
        if (u == 1) return x;
        return u - 1 == -1 || double.IsInfinity(u) ? u - 1 : (u - 1) * x / Math.Log(u);
    }

    // ---- the gamma function ----

    /// <summary>(-1)^k ζ(k) / k for k = 2, 3…: the series of ln Γ(1 + z).</summary>
    private static readonly double[] AroundOne = [.. Enumerable.Range(2, 60).Select(k =>
    {
        // Summed to 100 and closed with the Euler–Maclaurin formula.
        double sum = 0;
        for (var n = 99; n >= 1; n--) sum += Math.Pow(n, -k);
        var t = Math.Pow(100, -k);
        sum += t / 2 + 100 * t / (k - 1) + k * t / 1200 - (double)k * (k + 1) * (k + 2) * t / 720e6;
        return (k % 2 == 0 ? 1 : -1) * sum / k;
    })];

    public static double LogGamma(double x)
    {
        if (x < 0.5) return Math.Log(Math.PI / Math.Abs(Math.Sin(Math.PI * x))) - LogGamma(1 - x);
        if (x <= 1.5) return NearOne(x - 1);
        if (x <= 2.5) return Log1p(x - 2) + NearOne(x - 2);
        if (x < 15)
        {
            double product = 1;
            while (x > 2.5) product *= --x;
            return Math.Log(product) + LogGamma(x);
        }
        return (x - 0.5) * Math.Log(x) - x + LogRootTwoPi + StirlingRest(x);

        static double NearOne(double z)
        {
            double sum = 0;
            for (var k = AroundOne.Length - 1; k >= 0; k--) sum = (sum + AroundOne[k]) * z;
            return (sum - 0.57721566490153286061) * z;
        }
    }

    private static double StirlingRest(double x)
    {
        var s = 1 / (x * x);
        return (1.0 / 12 - s * (1.0 / 360 - s * (1.0 / 1260 - s * (1.0 / 1680 - s * (1.0 / 1188 - s * 691.0 / 360360))))) / x;
    }

    public static double Gamma(double x)
    {
        if (x == Math.Floor(x))
        {
            if (x <= 0 || x > 171) return double.NaN;
            double r = 1;
            for (var i = 2; i < x; i++) r *= i;
            return r;
        }
        if (x < 0.5) return Math.PI / (Math.Sin(Math.PI * x) * Gamma(1 - x));
        if (x > 171.7) return double.PositiveInfinity;
        double below = 1;
        for (; x < 20; x++) below *= x;
        // In two halves, so that the power does not overflow before the rest brings it back.
        var half = Math.Pow(x, (x - 0.5) / 2);
        return half * Math.Exp(-x) * half * RootTwoPi * Math.Exp(StirlingRest(x)) / below;
    }

    // ---- binomial and Poisson terms for any real arguments ----

    /// <summary>ln n! minus Stirling's formula.</summary>
    private static double StirlingError(double n) => n > 15 ? StirlingRest(n) : LogGamma(n + 1) - (n + 0.5) * Math.Log(n) + n - LogRootTwoPi;

    /// <summary>x ln(x / m) + m - x without losing the digits when both are close.</summary>
    private static double Deviance(double x, double m)
    {
        if (Math.Abs(x - m) < 0.1 * (x + m))
        {
            double v = (x - m) / (x + m), s = (x - m) * v, term = 2 * x * v;
            v *= v;
            for (var j = 1; j < 1000; j++)
            {
                term *= v;
                var next = s + term / (2 * j + 1);
                if (next == s) return s;
                s = next;
            }
        }
        return x * Math.Log(x / m) + m - x;
    }

    /// <summary>e^-m m^x / Γ(x + 1).</summary>
    public static double PoissonTerm(double x, double m)
    {
        if (m == 0) return x == 0 ? 1 : 0;
        if (x == 0) return Math.Exp(-m);
        return x < 1e-290 ? Math.Exp(-m + x * Math.Log(m) - LogGamma(x + 1)) : Math.Exp(-StirlingError(x) - Deviance(x, m)) / (RootTwoPi * Math.Sqrt(x));
    }

    /// <summary>Γ(n + 1) / (Γ(x + 1) Γ(n - x + 1)) p^x q^(n - x), with q = 1 - p given for its digits.</summary>
    public static double BinomialTerm(double x, double n, double p, double q)
    {
        if (p == 0) return x == 0 ? 1 : 0;
        if (q == 0) return x == n ? 1 : 0;
        if (x == 0) return n == 0 ? 1 : Math.Exp(p < 0.1 ? -Deviance(n, n * q) - n * p : n * Math.Log(q));
        if (x == n) return Math.Exp(q < 0.1 ? -Deviance(n, n * p) - n * q : n * Math.Log(p));
        if (x < 0 || x > n) return 0;
        var log = StirlingError(n) - StirlingError(x) - StirlingError(n - x) - Deviance(x, n * p) - Deviance(n - x, n * q);
        return Math.Exp(log) / RootTwoPi * Math.Sqrt(n / (x * (n - x)));
    }

    public static double Binomial(double k, double n, double p) => BinomialTerm(k, n, p, 1 - p);

    // ---- incomplete gamma and beta ----

    /// <summary>Regularized lower incomplete gamma P(a, x).</summary>
    public static double GammaP(double a, double x) => x <= 0 ? 0 : x < a + 1 ? GammaSeries(a, x) : 1 - GammaFraction(a, x);

    /// <summary>The upper one, 1 - P, exact also where it is tiny.</summary>
    public static double GammaQ(double a, double x) => x <= 0 ? 1 : x < a + 1 ? 1 - GammaSeries(a, x) : GammaFraction(a, x);

    private static double GammaSeries(double a, double x)
    {
        double term = 1, sum = 1;
        for (var n = 1; n < 100000 && term > sum * 1e-17; n++)
        {
            term *= x / (a + n);
            sum += term;
        }
        return sum * PoissonTerm(a, x);
    }

    private static double GammaFraction(double a, double x)
    {
        double b = x + 1 - a, c = 1e300, d = 1 / b, h = d;
        for (var i = 1; i < 100000; i++)
        {
            var an = -i * (i - a);
            b += 2;
            d = an * d + b;
            if (Math.Abs(d) < 1e-300) d = 1e-300;
            c = b + an / c;
            if (Math.Abs(c) < 1e-300) c = 1e-300;
            d = 1 / d;
            var delta = d * c;
            h *= delta;
            if (Math.Abs(delta - 1) < 1e-16) break;
        }
        return h * a * PoissonTerm(a, x);
    }

    /// <summary>Regularized incomplete beta I_x(a, b).</summary>
    public static double Beta(double x, double a, double b) => Beta(x, 1 - x, a, b);

    /// <summary>The same with 1 - x given for its digits. The other tail is Beta(y, x, b, a).</summary>
    public static double Beta(double x, double y, double a, double b)
    {
        if (x <= 0) return 0;
        if (y <= 0) return 1;
        var front = BinomialTerm(a, a + b, x, y) * a * b / (a + b);
        return x < (a + 1) / (a + b + 2) ? front * Fraction(x, a, b) / a : 1 - front * Fraction(y, b, a) / b;

        static double Fraction(double x, double a, double b)
        {
            double qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
            if (Math.Abs(d) < 1e-300) d = 1e-300;
            d = 1 / d;
            var h = d;
            for (var m = 1; m < 100000; m++)
            {
                var m2 = 2.0 * m;
                var aa = m * (b - m) * x / ((qam + m2) * (a + m2));
                d = 1 + aa * d;
                if (Math.Abs(d) < 1e-300) d = 1e-300;
                c = 1 + aa / c;
                if (Math.Abs(c) < 1e-300) c = 1e-300;
                d = 1 / d;
                h *= d * c;
                aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
                d = 1 + aa * d;
                if (Math.Abs(d) < 1e-300) d = 1e-300;
                c = 1 + aa / c;
                if (Math.Abs(c) < 1e-300) c = 1e-300;
                d = 1 / d;
                var delta = d * c;
                h *= delta;
                if (Math.Abs(delta - 1) < 1e-16) break;
            }
            return h;
        }
    }

    // ---- error function and normal distribution ----

    public static double Erf(double x)
    {
        var a = Math.Abs(x);
        if (a > 6) return Math.Sign(x);
        if (a > 2) return Math.Sign(x) * (1 - GammaFraction(0.5, x * x));
        double term = x, sum = x;
        for (var n = 1; n < 200 && Math.Abs(term) > Math.Abs(sum) * 1e-17; n++)
        {
            term *= 2 * x * x / (2 * n + 1);
            sum += term;
        }
        return sum * Math.Exp(-x * x) * 2 / Math.Sqrt(Math.PI);
    }

    public static double Erfc(double x) => x < 1.3 ? 1 - Erf(x) : x > 30 ? 0 : GammaFraction(0.5, x * x);

    public static double NormalCdf(double z) => 0.5 * Erfc(-z / Math.Sqrt(2)) is var p && p < 2.2250738585072014E-308 ? 0 : p;

    public static double NormalDensity(double z) => Math.Exp(-z * z / 2) / RootTwoPi;

    public static double NormalInverse(double p)
    {
        if (p > 0.5) return -NormalInverse(1 - p); // the upper tail keeps its digits
        // Acklam's approximation polished with two Halley steps.
        ReadOnlySpan<double> a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239];
        ReadOnlySpan<double> b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572];
        ReadOnlySpan<double> c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
        ReadOnlySpan<double> d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
        double x;
        if (p < 0.02425)
        {
            var q = Math.Sqrt(-2 * Math.Log(p));
            x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
        }
        else
        {
            var q = p - 0.5;
            var r = q * q;
            x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
        }
        for (var i = 0; i < 2; i++)
        {
            var e = NormalCdf(x) - p;
            var u = e * RootTwoPi * Math.Exp(x * x / 2);
            x -= u / (1 + x * u / 2);
        }
        return x;
    }

    // ---- inverses ----

    /// <summary>The x where a rising function reaches p, searched from [low, high] (high grows as needed).</summary>
    public static double Invert(Func<double, double> cdf, double p, double low, double high, bool unbounded) => Halve(x => cdf(x) < p, low, high, unbounded);

    /// <summary>The x where a falling function, an upper tail, reaches p.</summary>
    public static double InvertTail(Func<double, double> tail, double p, double low, double high) => Halve(x => tail(x) > p, low, high, true);

    private static double Halve(Func<double, bool> isBelow, double low, double high, bool unbounded)
    {
        if (unbounded)
            for (var i = 0; i < 1100 && isBelow(high); i++) (low, high) = (high, high * 2);
        for (var i = 0; i < 400; i++)
        {
            // Towards 0 by its square root, so that tiny answers have all their digits.
            var mid = low <= 0 && high < 1e-3 && high > 1e-300 ? high / 1024 : low + (high - low) / 2;
            if (mid <= low || mid >= high) break;
            if (isBelow(mid)) low = mid;
            else high = mid;
        }
        return low + (high - low) / 2;
    }

    // ---- Student ----

    /// <summary>The probability beyond |t| on one side.</summary>
    public static double StudentTail(double t, double df) => df > 1e8 ? NormalCdf(-Math.Abs(t)) : 0.5 * Beta(df / (df + t * t), t * t / (df + t * t), df / 2, 0.5);

    public static double StudentCdf(double t, double df) => t > 0 ? 1 - StudentTail(t, df) : StudentTail(t, df);
}
