namespace BetterNotepad.Sheet.Formulas;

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
        Dist("GAUSS", 1, 1, x => Special.Erf(x[0] / Math.Sqrt(2)) / 2);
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

        Dist("EXPON.DIST", 3, 3, x => { Need(x[0] >= 0 && x[1] > 0); return x[2] != 0 ? -Special.Expm1(-x[1] * x[0]) : x[1] * Math.Exp(-x[1] * x[0]); });
        Alias("EXPONDIST", "EXPON.DIST");
        Dist("POISSON.DIST", 3, 3, x =>
        {
            var k = Math.Floor(x[0]);
            Need(k >= 0 && x[1] >= 0);
            if (x[1] == 0) return x[2] != 0 || k == 0 ? 1 : 0;
            return x[2] != 0 ? Special.GammaQ(k + 1, x[1]) : Special.PoissonTerm(k, x[1]);
        });
        Alias("POISSON", "POISSON.DIST");
        Dist("WEIBULL.DIST", 4, 4, x =>
        {
            double v = x[0], a = x[1], b = x[2];
            Need(v >= 0 && a > 0 && b > 0);
            if (v == 0) return 0;
            var power = Math.Pow(v / b, a);
            return x[3] != 0 ? -Special.Expm1(-power) : a * power / v * Math.Exp(-power);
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
            return v == 0 ? 0 : Special.PoissonTerm(a, v / b) * a / v;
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
            return v == 0 ? df == 2 ? 0.5 : 0 : Special.PoissonTerm(df / 2, v / 2) * df / 2 / v;
        });
        Dist("CHISQ.DIST.RT", 2, 2, x => { var df = Math.Floor(x[1]); Need(x[0] >= 0 && df >= 1); return Special.GammaQ(df / 2, x[0] / 2); });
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
            return x[0] == 1 ? 0 : Special.InvertTail(v => Special.GammaQ(df / 2, v / 2), x[0], 0, df + 1);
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
            Args.Require(df >= 1, x[2] == 0 ? CellError.Div0 : CellError.Num);
            if (x[2] != 0) return Special.StudentCdf(t, df);
            // The binomial term with half the degrees of freedom on the one side and a half on the other.
            return Special.BinomialTerm(0.5, (df + 1) / 2, t * t / (df + t * t), df / (df + t * t)) is var term && t == 0 ? Math.Exp(Special.LogGamma((df + 1) / 2) - Special.LogGamma(df / 2)) / Math.Sqrt(df * Math.PI) : term * df / (df + 1) / Math.Abs(t) / 2;
        });
        Dist("T.DIST.RT", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1); return x[0] > 0 ? Special.StudentTail(x[0], df) : 1 - Special.StudentTail(x[0], df); });
        Dist("T.DIST.2T", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1 && x[0] >= 0); return 2 * Special.StudentTail(x[0], df); });
        Dist("TDIST", 3, 3, x =>
        {
            double df = Math.Floor(x[1]), tails = Math.Floor(x[2]);
            Need(df >= 1 && x[0] >= 0 && tails is 1 or 2);
            return tails * Special.StudentTail(x[0], df);
        });
        Dist("T.INV", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1); return StudentInverse(Probability(x[0]), df); });
        Dist("T.INV.2T", 2, 2, x => { var df = Math.Floor(x[1]); Need(df >= 1 && x[0] is > 0 and < 2); return -StudentInverse(x[0] / 2, df); });
        Alias("TINV", "T.INV.2T");

        Dist("F.DIST", 4, 4, x =>
        {
            double v = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(v >= 0 && a >= 1 && b >= 1);
            if (x[3] != 0) return Special.Beta(a * v / (a * v + b), b / (a * v + b), a / 2, b / 2);
            if (v == 0) return a == 1 ? double.NaN : a == 2 ? 1 : 0;
            return Special.BinomialTerm(a / 2, (a + b) / 2, a * v / (a * v + b), b / (a * v + b)) * a * b / (2 * (a + b)) / v;
        });
        Dist("F.DIST.RT", 3, 3, x =>
        {
            double v = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(v >= 0 && a >= 1 && b >= 1);
            return Special.Beta(b / (b + a * v), a * v / (b + a * v), b / 2, a / 2);
        });
        Alias("FDIST", "F.DIST.RT");
        Dist("F.INV", 3, 3, x =>
        {
            double p = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(p is >= 0 and < 1 && a >= 1 && b >= 1);
            return p == 0 ? 0 : Special.Invert(v => Special.Beta(a * v / (a * v + b), b / (a * v + b), a / 2, b / 2), p, 0, 2, true);
        });
        Dist("F.INV.RT", 3, 3, x =>
        {
            double p = x[0], a = Math.Floor(x[1]), b = Math.Floor(x[2]);
            Need(p is > 0 and <= 1 && a >= 1 && b >= 1);
            return p == 1 ? 0 : Special.InvertTail(v => Special.Beta(b / (a * v + b), a * v / (a * v + b), b / 2, a / 2), p, 0, 2);
        });
        Alias("FINV", "F.INV.RT");

        Dist("BINOM.DIST", 4, 4, x =>
        {
            double k = Math.Floor(x[0]), n = Math.Floor(x[1]), p = x[2];
            Need(k >= 0 && k <= n && p is >= 0 and <= 1 && n <= 1e9);
            if (x[3] == 0) return Special.Binomial(k, n, p);
            return k >= n ? 1 : p <= 0 ? 1 : p >= 1 ? 0 : Special.Beta(1 - p, p, n - k, k + 1);
        });
        Alias("BINOMDIST", "BINOM.DIST");
        Scalar("BINOM.DIST.RANGE", 3, 4, (ev, a) =>
        {
            double n = Math.Floor(ev.Num(a, 0)), p = ev.Num(a, 1), from = Math.Floor(ev.Num(a, 2)), to = !a.Has(3) ? from : Math.Floor(ev.Num(a, 3));
            Need(n >= 0 && n <= 1e6 && p is >= 0 and <= 1 && from >= 0 && from <= n && to >= from && to <= n);
            double s = 0;
            for (var k = (int)from; k <= (int)to; k++) s += Special.Binomial(k, (int)n, p);
            return s;
        });
        Dist("BINOM.INV", 3, 3, x =>
        {
            double n = Math.Floor(x[0]), p = x[1], alpha = x[2];
            Need(n >= 0 && n <= 1e6 && p is > 0 and < 1 && alpha is > 0 and < 1);
            double s = 0;
            for (var k = 0; k <= (int)n; k++)
            {
                s += Special.Binomial(k, n, p);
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
            return Special.Binomial(s, f + s, p) * s / (f + s);
        });
        Dist("NEGBINOMDIST", 3, 3, x =>
        {
            double f = Math.Floor(x[0]), s = Math.Floor(x[1]), p = x[2];
            Need(f >= 0 && s >= 1 && p is > 0 and < 1);
            return Special.Binomial(s, f + s, p) * s / (f + s);
        });
        Dist("HYPGEOM.DIST", 5, 5, x => Hypergeometric(x[0], x[1], x[2], x[3], x[4] != 0));
        Dist("HYPGEOMDIST", 4, 4, x => Hypergeometric(x[0], x[1], x[2], x[3], false));
        Scalar("PERMUT", 2, 2, (ev, a) =>
        {
            double n = Math.Floor(ev.Num(a, 0)), k = Math.Floor(ev.Num(a, 1)), r = 1;
            Need(n >= 0 && n <= int.MaxValue && k >= 0 && k <= n);
            for (var i = 0; i < k; i++) r = Checked(r * (n - i));
            return r;
        });
        Dist("PERMUTATIONA", 2, 2, x => { var (n, k) = (Math.Truncate(x[0]), Math.Truncate(x[1])); Need(n is >= 0 and <= int.MaxValue && k is >= 0 and <= int.MaxValue); return Math.Pow(n, k); });
        Dist("FISHER", 1, 1, x => { Need(Math.Abs(x[0]) < 1); return 0.5 * Math.Log((1 + x[0]) / (1 - x[0])); });
        Dist("FISHERINV", 1, 1, x => Special.Expm1(2 * x[0]) is var e && double.IsInfinity(e) ? 1 : e / (e + 2));

        // ---- tests on data ----
        Fn("Z.TEST", 2, 3, "RSS", (ev, a) =>
        {
            var x = ev.NumberList([a[0]]);
            Args.Require(x.Count > 0, CellError.NA);
            Args.Require(a[0].Ref is not null || a[0].Value.Kind == ValueKind.Array, CellError.Div0);
            double mu = ev.Num(a, 1), sigma = a.Has(2) ? ev.Num(a, 2) : Math.Sqrt(Variance(x, true));
            if (sigma == 0 && !a.Has(2)) return CellError.Div0;
            Need(sigma > 0);
            return Special.NormalCdf(-(Mean(x) - mu) / (sigma / Math.Sqrt(x.Count)));
        });
        Alias("ZTEST", "Z.TEST");
        Fn("CHISQ.TEST", 2, 2, "R", (ev, a) =>
        {
            var actual = ev.Cells(a[0]);
            var expected = ev.Cells(a[1]);
            int rows = actual.GetLength(0), columns = actual.GetLength(1);
            Args.Require(rows == expected.GetLength(0) && columns == expected.GetLength(1) && rows * columns > 1, CellError.NA);
            double chi = 0;
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    if (actual[i, j].IsError) return actual[i, j];
                    if (expected[i, j].IsError) return expected[i, j];
                    // What is no number is passed over together with its partner.
                    if (actual[i, j].Kind != ValueKind.Number || expected[i, j].Kind != ValueKind.Number) continue;
                    double o = actual[i, j].Number, e = expected[i, j].Number;
                    if (e == 0) return CellError.Div0;
                    chi += (o - e) * (o - e) / e;
                }
            var df = rows == 1 ? columns - 1 : columns == 1 ? rows - 1 : (rows - 1) * (columns - 1);
            return Special.GammaQ(df / 2.0, chi / 2);
        });
        Alias("CHITEST", "CHISQ.TEST");
        Fn("F.TEST", 2, 2, "R", (ev, a) =>
        {
            var x = Only(ev.Cells(a[0]));
            var y = Only(ev.Cells(a[1]));
            Args.Require(x.Count > 1 && y.Count > 1, CellError.Div0);
            double vx = Variance(x, true), vy = Variance(y, true);
            Args.Require(vx > 0 && vy > 0, CellError.Div0);
            double dx = x.Count - 1, dy = y.Count - 1;
            double p = dy / (dy + dx * (vx / vy)), q = dx * (vx / vy) / (dy + dx * (vx / vy));
            return 2 * Math.Min(Special.Beta(p, q, dy / 2, dx / 2), Special.Beta(q, p, dx / 2, dy / 2));
        });
        Alias("FTEST", "F.TEST");
        Fn("T.TEST", 4, 4, "RRSS", (ev, a) =>
        {
            CellValue[,] first = ev.Cells(a[0]), second = ev.Cells(a[1]);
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
                var x = Only(first);
                var y = Only(second);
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
            return tails * Special.StudentTail(t, df);
        });
        Alias("TTEST", "T.TEST");
    }

    private static double StudentInverse(double p, double df)
    {
        if (p == 0.5) return 0;
        var t = Special.InvertTail(v => Special.StudentTail(v, df), Math.Min(p, 1 - p), 0, 2);
        return p > 0.5 ? t : -t;
    }

    private static double BetaValue(double v, double a, double b, bool cumulative, double lo, double hi)
    {
        Need(a > 0 && b > 0 && hi > lo && v >= lo && v <= hi);
        var z = (v - lo) / (hi - lo);
        if (cumulative) return Special.Beta(z, a, b);
        if (z is 0 or 1) return (z == 0 ? a : b) > 1 ? 0 : double.NaN;
        return Special.Binomial(a, a + b, z) * a * b / (a + b) / (z * (1 - z)) / (hi - lo);
    }

    private static double Hypergeometric(double k, double n, double successes, double total, bool cumulative)
    {
        k = Math.Floor(k); n = Math.Floor(n); successes = Math.Floor(successes); total = Math.Floor(total);
        Need(k >= 0 && n >= 0 && n <= total && successes >= 0 && successes <= total && total <= 1e7);
        double share = n / total;
        double One(double i) => total == 0 ? 1 : Special.Binomial(i, successes, share) * Special.Binomial(n - i, total - successes, share) / Special.Binomial(n, total, share);
        if (!cumulative) return k > Math.Min(n, successes) || k < n - total + successes ? 0 : One(k);
        double s = 0;
        for (var i = Math.Max(0, n - total + successes); i <= Math.Min(k, Math.Min(n, successes)); i++) s += One(i);
        return s;
    }
}
