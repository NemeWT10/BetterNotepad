namespace BetterNotepad.Sheet.Formulas;

/// <summary>The special functions behind the statistical distributions and the error function.</summary>
internal static class Special
{
    public static double LogGamma(double x)
    {
        if (x < 0.5) return Math.Log(Math.PI / Math.Abs(Math.Sin(Math.PI * x))) - LogGamma(1 - x);
        // Lanczos, g = 7.
        ReadOnlySpan<double> c = [0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059,
            12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
        x -= 1;
        var a = c[0];
        var t = x + 7.5;
        for (var i = 1; i < 9; i++) a += c[i] / (x + i);
        return 0.5 * Math.Log(2 * Math.PI) + (x + 0.5) * Math.Log(t) - t + Math.Log(a);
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
        return Math.Exp(LogGamma(x));
    }

    /// <summary>Regularized lower incomplete gamma P(a, x).</summary>
    public static double GammaP(double a, double x)
    {
        if (x <= 0) return 0;
        var front = Math.Exp(-x + a * Math.Log(x) - LogGamma(a));
        if (x < a + 1)
        {
            double term = 1 / a, sum = term;
            for (var n = 1; n < 2000 && Math.Abs(term) > Math.Abs(sum) * 1e-17; n++)
            {
                term *= x / (a + n);
                sum += term;
            }
            return sum * front;
        }
        double b = x + 1 - a, c = 1e300, d = 1 / b, h = d;
        for (var i = 1; i < 2000; i++)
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
        return 1 - front * h;
    }

    /// <summary>Regularized incomplete beta I_x(a, b).</summary>
    public static double Beta(double x, double a, double b)
    {
        if (x <= 0) return 0;
        if (x >= 1) return 1;
        var front = Math.Exp(LogGamma(a + b) - LogGamma(a) - LogGamma(b) + a * Math.Log(x) + b * Math.Log(1 - x));
        return x < (a + 1) / (a + b + 2) ? front * Fraction(x, a, b) / a : 1 - front * Fraction(1 - x, b, a) / b;

        static double Fraction(double x, double a, double b)
        {
            double qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
            if (Math.Abs(d) < 1e-300) d = 1e-300;
            d = 1 / d;
            var h = d;
            for (var m = 1; m < 1000; m++)
            {
                var m2 = 2 * m;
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

    public static double Erf(double x) => x == 0 ? 0 : Math.Sign(x) * GammaP(0.5, x * x);

    public static double Erfc(double x)
    {
        if (x < 0.5) return 1 - Erf(x);
        // A continued fraction keeps precision in the far tail.
        double f = 0;
        for (var i = x < 2 ? 400 : 100; i > 0; i--) f = i / 2.0 / (x + f);
        return Math.Exp(-x * x) / Math.Sqrt(Math.PI) / (x + f);
    }

    public static double NormalCdf(double z) => 0.5 * Erfc(-z / Math.Sqrt(2));

    public static double NormalDensity(double z) => Math.Exp(-z * z / 2) / Math.Sqrt(2 * Math.PI);

    public static double NormalInverse(double p)
    {
        // Acklam's approximation polished with two Halley steps.
        ReadOnlySpan<double> a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239];
        ReadOnlySpan<double> b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572];
        ReadOnlySpan<double> c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
        ReadOnlySpan<double> d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
        double x;
        if (p < 0.02425 || p > 0.97575)
        {
            var q = Math.Sqrt(-2 * Math.Log(Math.Min(p, 1 - p)));
            x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
            if (p > 0.5) x = -x;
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
            var u = e * Math.Sqrt(2 * Math.PI) * Math.Exp(x * x / 2);
            x -= u / (1 + x * u / 2);
        }
        return x;
    }

    /// <summary>The x where a rising function reaches p, searched from [low, high] (high grows as needed).</summary>
    public static double Invert(Func<double, double> cdf, double p, double low, double high, bool unbounded)
    {
        if (unbounded)
            for (var i = 0; i < 1100 && cdf(high) < p; i++) high *= 2;
        for (var i = 0; i < 200; i++)
        {
            var mid = (low + high) / 2;
            if (mid <= low || mid >= high) break;
            if (cdf(mid) < p) low = mid;
            else high = mid;
        }
        return (low + high) / 2;
    }

    public static double LogChoose(double n, double k) => LogGamma(n + 1) - LogGamma(k + 1) - LogGamma(n - k + 1);

    public static double Binomial(int k, int n, double p)
    {
        if (p <= 0) return k == 0 ? 1 : 0;
        if (p >= 1) return k == n ? 1 : 0;
        return Math.Exp(LogChoose(n, k) + k * Math.Log(p) + (n - k) * Math.Log(1 - p));
    }

    public static double StudentCdf(double t, double df)
    {
        // So close to the normal distribution that the other way only adds rounding.
        if (df > 1e8) return NormalCdf(t);
        var tail = 0.5 * Beta(df / (df + t * t), df / 2, 0.5);
        return t > 0 ? 1 - tail : tail;
    }
}

internal static partial class FunctionLibrary
{
    /// <summary>A distribution function of numbers only.</summary>
    private static void Dist(string name, int min, int max, Func<double[], double> f) => Scalar(name, min, max, (ev, a) =>
    {
        var x = new double[max];
        for (var i = 0; i < a.Length; i++) x[i] = ev.Number(a[i].Value);
        return Checked(f(x));
    });

    private static void Need(bool ok) => Args.Require(ok);

    private static double Probability(double p)
    {
        Need(p is > 0 and < 1);
        return p;
    }

    static partial void RegisterDistributions()
    {
        Dist("NORM.DIST", 4, 4, x => { Need(x[2] > 0); var z = (x[0] - x[1]) / x[2]; return x[3] != 0 ? Special.NormalCdf(z) : Special.NormalDensity(z) / x[2]; });
        Alias("NORMDIST", "NORM.DIST");
        Dist("NORM.INV", 3, 3, x => { Need(x[2] > 0); return x[1] + x[2] * Special.NormalInverse(Probability(x[0])); });
        Alias("NORMINV", "NORM.INV");
        Dist("NORM.S.DIST", 2, 2, x => x[1] != 0 ? Special.NormalCdf(x[0]) : Special.NormalDensity(x[0]));
        Dist("NORMSDIST", 1, 1, x => Special.NormalCdf(x[0]));
        Dist("NORM.S.INV", 1, 1, x => Special.NormalInverse(Probability(x[0])));
        Alias("NORMSINV", "NORM.S.INV");
        Dist("PHI", 1, 1, x => Special.NormalDensity(x[0]));
        Dist("GAUSS", 1, 1, x => Special.NormalCdf(x[0]) - 0.5);
        Dist("STANDARDIZE", 3, 3, x => { Need(x[2] > 0); return (x[0] - x[1]) / x[2]; });
        Dist("LOGNORM.DIST", 4, 4, x =>
        {
            Need(x[0] > 0 && x[2] > 0);
            var z = (Math.Log(x[0]) - x[1]) / x[2];
            return x[3] != 0 ? Special.NormalCdf(z) : Special.NormalDensity(z) / (x[0] * x[2]);
        });
        Dist("LOGNORMDIST", 3, 3, x => { Need(x[0] > 0 && x[2] > 0); return Special.NormalCdf((Math.Log(x[0]) - x[1]) / x[2]); });
        Dist("LOGNORM.INV", 3, 3, x => { Need(x[2] > 0); return Math.Exp(x[1] + x[2] * Special.NormalInverse(Probability(x[0]))); });
        Alias("LOGINV", "LOGNORM.INV");
        Dist("CONFIDENCE", 3, 3, x => { Need(x[1] > 0 && x[2] >= 1); return Special.NormalInverse(1 - Probability(x[0]) / 2) * x[1] / Math.Sqrt(Math.Floor(x[2])); });
        Alias("CONFIDENCE.NORM", "CONFIDENCE");
        Scalar("CONFIDENCE.T", 3, 3, (ev, a) =>
        {
            double alpha = Probability(ev.Num(a, 0)), sd = ev.Num(a, 1), n = Math.Floor(ev.Num(a, 2));
            Need(sd > 0 && n >= 1);
            if (n == 1) return CellError.Div0;
            return StudentInverse(1 - alpha / 2, n - 1) * sd / Math.Sqrt(n);
        });

        Dist("EXPON.DIST", 3, 3, x => { Need(x[0] >= 0 && x[1] > 0); return x[2] != 0 ? 1 - Math.Exp(-x[1] * x[0]) : x[1] * Math.Exp(-x[1] * x[0]); });
        Alias("EXPONDIST", "EXPON.DIST");
        Dist("POISSON.DIST", 3, 3, x =>
        {
            var k = Math.Floor(x[0]);
            Need(k >= 0 && x[1] >= 0);
            if (x[1] == 0) return x[2] != 0 || k == 0 ? 1 : 0;
            return x[2] != 0 ? 1 - Special.GammaP(k + 1, x[1]) : Math.Exp(k * Math.Log(x[1]) - x[1] - Special.LogGamma(k + 1));
        });
        Alias("POISSON", "POISSON.DIST");
        Dist("WEIBULL.DIST", 4, 4, x =>
        {
            double v = x[0], a = x[1], b = x[2];
            Need(v >= 0 && a > 0 && b > 0);
            if (v == 0) return 0;
            var e = Math.Exp(-Math.Pow(v / b, a));
            return x[3] != 0 ? 1 - e : a / Math.Pow(b, a) * Math.Pow(v, a - 1) * e;
        });
        Alias("WEIBULL", "WEIBULL.DIST");

        Dist("GAMMA", 1, 1, x => Special.Gamma(x[0]));
        Dist("GAMMALN", 1, 1, x => { Need(x[0] > 0); return Special.LogGamma(x[0]); });
        Alias("GAMMALN.PRECISE", "GAMMALN");
        Dist("GAMMA.DIST", 4, 4, x =>
        {
            double v = x[0], a = x[1], b = x[2];
            Need(v >= 0 && a > 0 && b > 0);
            if (x[3] != 0) return Special.GammaP(a, v / b);
            Need(v > 0 || a > 1);
            return v == 0 ? 0 : Math.Exp((a - 1) * Math.Log(v) - v / b - a * Math.Log(b) - Special.LogGamma(a));
        });
        Alias("GAMMADIST", "GAMMA.DIST");
        Dist("GAMMA.INV", 3, 3, x =>
        {
            double p = x[0], a = x[1], b = x[2];
            Need(p is >= 0 and < 1 && a > 0 && b > 0);
            return p == 0 ? 0 : b * Special.Invert(v => Special.GammaP(a, v), p, 0, a + 1, true);
        });
        Alias("GAMMAINV", "GAMMA.INV");

        Dist("CHISQ.DIST", 3, 3, x =>
        {
            double v = x[0], df = Math.Floor(x[1]);
            Need(v >= 0 && df >= 1 && df <= 1e10);
            if (x[2] != 0) return Special.GammaP(df / 2, v / 2);
            return v == 0 ? df == 2 ? 0.5 : 0 : Math.Exp((df / 2 - 1) * Math.Log(v) - v / 2 - df / 2 * Math.Log(2) - Special.LogGamma(df / 2));
        });
        Dist("CHISQ.DIST.RT", 2, 2, x => { var df = Math.Floor(x[1]); Need(x[0] >= 0 && df >= 1); return 1 - Special.GammaP(df / 2, x[0] / 2); });
        Alias("CHIDIST", "CHISQ.DIST.RT");
        Dist("CHISQ.INV", 2, 2, x =>
        {
            var df = Math.Floor(x[1]);
            Need(x[0] is >= 0 and < 1 && df >= 1);
            return x[0] == 0 ? 0 : Special.Invert(v => Special.GammaP(df / 2, v / 2), x[0], 0, df + 1, true);
        });
        Dist("CHISQ.INV.RT", 2, 2, x =>
        {
            var df = Math.Floor(x[1]);
            Need(x[0] is > 0 and <= 1 && df >= 1);
            return x[0] == 1 ? 0 : Special.Invert(v => Special.GammaP(df / 2, v / 2), 1 - x[0], 0, df + 1, true);
        });
        Alias("CHIINV", "CHISQ.INV.RT");

        Dist("BETA.DIST", 4, 6, x => BetaValue(x[0], x[1], x[2], x[3] != 0, x[4], x[5] == 0 && x[4] == 0 ? 1 : x[5]));
        Scalar("BETADIST", 3, 5, (ev, a) => BetaValue(ev.Num(a, 0), ev.Num(a, 1), ev.Num(a, 2), true, ev.Num(a, 3, 0), ev.Num(a, 4, 1)));
        Scalar("BETA.INV", 3, 5, (ev, a) =>
        {
            double p = ev.Num(a, 0), alpha = ev.Num(a, 1), beta = ev.Num(a, 2), lo = ev.Num(a, 3, 0), hi = ev.Num(a, 4, 1);
            Need(p is > 0 and < 1 && alpha > 0 && beta > 0 && hi > lo);
            return lo + (hi - lo) * Special.Invert(v => Special.Beta(v, alpha, beta), p, 0, 1, false);
        });
        Alias("BETAINV", "BETA.INV");

        Dist("T.DIST", 3, 3, x =>
        {
            double t = x[0], df = Math.Floor(x[1]);
            Need(df >= 1);
            if (x[2] != 0) return Special.StudentCdf(t, df);
            return Math.Exp(Special.LogGamma((df + 1) / 2) - Special.LogGamma(df / 2)) / Math.Sqrt(df * Math.PI) * Math.Pow(1 + t * t / df, -(df + 1) / 2);
        });
        Dist("T.DIST.RT", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1); return 1 - Special.StudentCdf(x[0], df); });
        Dist("T.DIST.2T", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1 && x[0] >= 0); return 2 * (1 - Special.StudentCdf(x[0], df)); });
        Dist("TDIST", 3, 3, x =>
        {
            double df = Math.Floor(x[1]), tails = Math.Floor(x[2]);
            Need(df >= 1 && x[0] >= 0 && tails is 1 or 2);
            return tails * (1 - Special.StudentCdf(x[0], df));
        });
        Dist("T.INV", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1); return StudentInverse(Probability(x[0]), df); });
        Dist("T.INV.2T", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1 && x[0] is > 0 and <= 1); return StudentInverse(1 - x[0] / 2, df); });
        Alias("TINV", "T.INV.2T");

        Dist("F.DIST", 4, 4, x =>
        {
            double v = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(v >= 0 && a >= 1 && b >= 1);
            if (x[3] != 0) return Special.Beta(a * v / (a * v + b), a / 2, b / 2);
            return v == 0 ? a == 2 ? 1 : 0 : Math.Exp(a / 2 * Math.Log(a) + b / 2 * Math.Log(b) + (a / 2 - 1) * Math.Log(v) - (a + b) / 2 * Math.Log(b + a * v)
                + Special.LogGamma((a + b) / 2) - Special.LogGamma(a / 2) - Special.LogGamma(b / 2));
        });
        Dist("F.DIST.RT", 3, 3, x =>
        {
            double v = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(v >= 0 && a >= 1 && b >= 1);
            return Special.Beta(b / (b + a * v), b / 2, a / 2);
        });
        Alias("FDIST", "F.DIST.RT");
        Dist("F.INV", 3, 3, x =>
        {
            double p = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(p is >= 0 and < 1 && a >= 1 && b >= 1);
            return p == 0 ? 0 : Special.Invert(v => Special.Beta(a * v / (a * v + b), a / 2, b / 2), p, 0, 2, true);
        });
        Dist("F.INV.RT", 3, 3, x =>
        {
            double p = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(p is > 0 and <= 1 && a >= 1 && b >= 1);
            return p == 1 ? 0 : Special.Invert(v => Special.Beta(a * v / (a * v + b), a / 2, b / 2), 1 - p, 0, 2, true);
        });
        Alias("FINV", "F.INV.RT");

        Dist("BINOM.DIST", 4, 4, x =>
        {
            double k = Math.Floor(x[0]), n = Math.Floor(x[1]), p = x[2];
            Need(k >= 0 && k <= n && p is >= 0 and <= 1 && n <= 1e9);
            if (x[3] == 0) return Special.Binomial((int)k, (int)n, p);
            return k >= n ? 1 : p <= 0 ? 1 : p >= 1 ? 0 : Special.Beta(1 - p, n - k, k + 1);
        });
        Alias("BINOMDIST", "BINOM.DIST");
        Dist("BINOM.DIST.RANGE", 3, 4, x =>
        {
            double n = Math.Floor(x[0]), p = x[1], from = Math.Floor(x[2]), to = x[3] == 0 ? from : Math.Floor(x[3]);
            Need(n >= 0 && n <= 1e6 && p is >= 0 and <= 1 && from >= 0 && from <= n && to >= from && to <= n);
            double s = 0;
            for (var k = (int)from; k <= (int)to; k++) s += Special.Binomial(k, (int)n, p);
            return s;
        });
        Dist("BINOM.INV", 3, 3, x =>
        {
            double n = Math.Floor(x[0]), p = x[1], alpha = x[2];
            Need(n >= 0 && n <= 1e6 && p is >= 0 and <= 1 && alpha is > 0 and < 1);
            double s = 0;
            for (var k = 0; k <= (int)n; k++)
            {
                s += Special.Binomial(k, (int)n, p);
                if (s >= alpha - 1e-12) return k;
            }
            return n;
        });
        Alias("CRITBINOM", "BINOM.INV");
        Dist("NEGBINOM.DIST", 4, 4, x =>
        {
            double f = Math.Floor(x[0]), s = Math.Floor(x[1]), p = x[2];
            Need(f >= 0 && s >= 1 && p is > 0 and < 1);
            if (x[3] != 0) return Special.Beta(p, s, f + 1);
            return Math.Exp(Special.LogChoose(f + s - 1, f) + s * Math.Log(p) + f * Math.Log(1 - p));
        });
        Dist("NEGBINOMDIST", 3, 3, x =>
        {
            double f = Math.Floor(x[0]), s = Math.Floor(x[1]), p = x[2];
            Need(f >= 0 && s >= 1 && p is > 0 and < 1);
            return Math.Exp(Special.LogChoose(f + s - 1, f) + s * Math.Log(p) + f * Math.Log(1 - p));
        });
        Dist("HYPGEOM.DIST", 5, 5, x => Hypergeometric(x[0], x[1], x[2], x[3], x[4] != 0));
        Dist("HYPGEOMDIST", 4, 4, x => Hypergeometric(x[0], x[1], x[2], x[3], false));
        Scalar("PERMUT", 2, 2, (ev, a) =>
        {
            double n = Math.Floor(ev.Num(a, 0)), k = Math.Floor(ev.Num(a, 1)), r = 1;
            Need(n > 0 && k >= 0 && k <= n);
            for (var i = 0; i < k; i++) r = Checked(r * (n - i));
            return r;
        });
        Dist("PERMUTATIONA", 2, 2, x => { Need(x[0] >= 0 && x[1] >= 0); return Math.Pow(Math.Floor(x[0]), Math.Floor(x[1])); });
        Dist("FISHER", 1, 1, x => { Need(Math.Abs(x[0]) < 1); return 0.5 * Math.Log((1 + x[0]) / (1 - x[0])); });
        Dist("FISHERINV", 1, 1, x => Math.Tanh(x[0]));

        // ---- tests on data ----
        Fn("Z.TEST", 2, 3, "RSS", (ev, a) =>
        {
            var x = ev.NumberList([a[0]]);
            Args.Require(x.Count > 0, CellError.NA);
            double mu = ev.Num(a, 1), sigma = a.Has(2) ? ev.Num(a, 2) : Math.Sqrt(Variance(x, true));
            if (sigma == 0) return CellError.Div0;
            Need(sigma > 0);
            return 1 - Special.NormalCdf((Mean(x) - mu) / (sigma / Math.Sqrt(x.Count)));
        });
        Alias("ZTEST", "Z.TEST");
        Fn("CHISQ.TEST", 2, 2, "R", (ev, a) =>
        {
            var actual = ev.Table(a[0]);
            var expected = ev.Table(a[1]);
            int rows = actual.GetLength(0), columns = actual.GetLength(1);
            Args.Require(rows == expected.GetLength(0) && columns == expected.GetLength(1) && rows * columns > 1, CellError.NA);
            double chi = 0;
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    double o = ev.Number(actual[i, j]), e = ev.Number(expected[i, j]);
                    if (e == 0) return CellError.Div0;
                    chi += (o - e) * (o - e) / e;
                }
            var df = rows == 1 ? columns - 1 : columns == 1 ? rows - 1 : (rows - 1) * (columns - 1);
            return 1 - Special.GammaP(df / 2.0, chi / 2);
        });
        Alias("CHITEST", "CHISQ.TEST");
        Fn("F.TEST", 2, 2, "R", (ev, a) =>
        {
            var x = ev.NumberList([a[0]]);
            var y = ev.NumberList([a[1]]);
            Args.Require(x.Count > 1 && y.Count > 1, CellError.Div0);
            double vx = Variance(x, true), vy = Variance(y, true);
            Args.Require(vx > 0 && vy > 0, CellError.Div0);
            double dx = x.Count - 1, dy = y.Count - 1;
            var upper = Special.Beta(dy / (dy + dx * (vx / vy)), dy / 2, dx / 2);
            return 2 * Math.Min(upper, 1 - upper);
        });
        Alias("FTEST", "F.TEST");
        Fn("T.TEST", 4, 4, "RRSS", (ev, a) =>
        {
            int tails = ev.Int(a, 2), type = ev.Int(a, 3);
            Need(tails is 1 or 2 && type is >= 1 and <= 3);
            double t, df;
            if (type == 1)
            {
                var (x, y) = NumberPairs(ev, a[0], a[1]);
                var d = x.Select((v, i) => v - y[i]).ToList();
                Args.Require(d.Count > 1, CellError.Div0);
                t = Mean(d) / Math.Sqrt(Variance(d, true) / d.Count);
                df = d.Count - 1;
            }
            else
            {
                var x = ev.NumberList([a[0]]);
                var y = ev.NumberList([a[1]]);
                Args.Require(x.Count > 1 && y.Count > 1, CellError.Div0);
                double vx = Variance(x, true), vy = Variance(y, true), nx = x.Count, ny = y.Count;
                if (type == 2)
                {
                    df = nx + ny - 2;
                    t = (Mean(x) - Mean(y)) / Math.Sqrt(((nx - 1) * vx + (ny - 1) * vy) / df * (1 / nx + 1 / ny));
                }
                else
                {
                    double ex = vx / nx, ey = vy / ny;
                    t = (Mean(x) - Mean(y)) / Math.Sqrt(ex + ey);
                    df = (ex + ey) * (ex + ey) / (ex * ex / (nx - 1) + ey * ey / (ny - 1));
                }
            }
            if (!double.IsFinite(t)) return CellError.Div0;
            return tails * (1 - Special.StudentCdf(Math.Abs(t), df));
        });
        Alias("TTEST", "T.TEST");
    }

    private static double StudentInverse(double p, double df)
    {
        if (p == 0.5) return 0;
        var upper = Math.Max(p, 1 - p);
        var t = Special.Invert(v => Special.StudentCdf(v, df), upper, 0, 2, true);
        return p > 0.5 ? t : -t;
    }

    private static double BetaValue(double v, double a, double b, bool cumulative, double lo, double hi)
    {
        Need(a > 0 && b > 0 && hi > lo && v >= lo && v <= hi);
        var z = (v - lo) / (hi - lo);
        if (cumulative) return Special.Beta(z, a, b);
        return Math.Exp((a - 1) * Math.Log(z) + (b - 1) * Math.Log(1 - z) + Special.LogGamma(a + b) - Special.LogGamma(a) - Special.LogGamma(b)) / (hi - lo);
    }

    private static double Hypergeometric(double k, double n, double successes, double total, bool cumulative)
    {
        k = Math.Floor(k); n = Math.Floor(n); successes = Math.Floor(successes); total = Math.Floor(total);
        Need(k >= 0 && n >= 0 && n <= total && successes >= 0 && successes <= total && total <= 1e7);
        double One(double i) => Math.Exp(Special.LogChoose(successes, i) + Special.LogChoose(total - successes, n - i) - Special.LogChoose(total, n));
        if (!cumulative) return k > Math.Min(n, successes) || k < n - total + successes ? 0 : One(k);
        double s = 0;
        for (var i = Math.Max(0, n - total + successes); i <= Math.Min(k, Math.Min(n, successes)); i++) s += One(i);
        return s;
    }
}
