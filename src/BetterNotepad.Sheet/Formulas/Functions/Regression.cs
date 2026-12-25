namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>A straight line through pairs: CORREL, SLOPE and their relatives.</summary>
    private static void Line(string name, int min, Func<double, double, double, double, double, int, Operand> of) => Fn(name, 2, 2, "R", (ev, a) =>
    {
        var (x, y) = NumberPairs(ev, a[0], a[1]);
        var n = x.Count;
        if (n < min) return CellError.Div0;
        double mx = Mean(x), my = Mean(y), sxx = 0, syy = 0, sxy = 0;
        for (var i = 0; i < n; i++)
        {
            sxx += (x[i] - mx) * (x[i] - mx);
            syy += (y[i] - my) * (y[i] - my);
            sxy += (x[i] - mx) * (y[i] - my);
        }
        return of(mx, my, sxx, syy, sxy, n);
    });

    private static double[] Vector(Evaluator ev, CellValue[,] t) => t.Cast<CellValue>().Select((CellValue v) =>
    {
        Args.Require(v.Kind == ValueKind.Number, v.IsError ? v.Error : CellError.Value);
        return v.Number;
    }).ToArray();

    /// <summary>Least squares: observations in rows, one column per variable, and how the answers are shaped.</summary>
    private sealed record Model(double[] Y, double[][] X, bool YInColumn, bool YInRow);

    private static Model Observations(Evaluator ev, Operand[] a, bool logarithmic)
    {
        var known = ev.Table(a[0]);
        var y = Vector(ev, known);
        if (logarithmic)
        {
            Need(y.All(v => v > 0));
            y = [.. y.Select(v => Math.Log(v))];
        }
        var inColumn = known.GetLength(1) == 1;
        var inRow = !inColumn && known.GetLength(0) == 1;
        double[][] x;
        if (!a.Has(1)) x = [.. Enumerable.Range(1, y.Length).Select(i => new double[] { i })];
        else
        {
            var t = ev.Table(a[1]);
            if (t.Length == y.Length && (t.GetLength(0) == known.GetLength(0) || !inColumn && !inRow))
                x = [.. Vector(ev, t).Select(v => new[] { v })];
            else
            {
                if (inRow) t = Flip(t);
                Args.Require((inColumn || inRow) && t.GetLength(0) == y.Length, CellError.Ref);
                var flat = Vector(ev, t);
                var k = t.GetLength(1);
                x = [.. Enumerable.Range(0, y.Length).Select(i => flat[(i * k)..((i + 1) * k)])];
            }
        }
        return new Model(y, x, inColumn, inRow);
    }

    private sealed record Fit(double[] Coefficients, double Intercept, double[] Errors, double InterceptError, double R2, double Error, double F, double Df, double Regression, double Residual);

    private static Fit Solve(Model m, bool withIntercept)
    {
        int n = m.Y.Length, k = m.X[0].Length;
        Args.Require(n >= 1 && k >= 1 && k <= 64, CellError.Ref);
        var means = new double[k];
        double my = 0;
        if (withIntercept)
        {
            for (var j = 0; j < k; j++) means[j] = m.X.Average(row => row[j]);
            my = m.Y.Average();
        }
        // The columns of the centered data are made perpendicular, from the last one on. One that is made up of others is left out: its
        // coefficient is 0.
        var kept = new List<int>();
        var across = new List<double[]>();
        var upper = new double[k, k];
        for (var j = k - 1; j >= 0; j--)
        {
            var column = new double[n];
            for (var i = 0; i < n; i++) column[i] = m.X[i][j] - means[j];
            var size = Math.Sqrt(Dot(column, column));
            var at = kept.Count;
            // Twice, so that no digits are lost.
            for (var pass = 0; pass < 2; pass++)
                for (var l = 0; l < at; l++)
                {
                    var part = Dot(across[l], column);
                    upper[l, at] += part;
                    for (var i = 0; i < n; i++) column[i] -= part * across[l][i];
                }
            var left = Math.Sqrt(Dot(column, column));
            if (left <= 1e-12 * Math.Max(size, Math.Abs(means[j]) * Math.Sqrt(n)))
            {
                for (var l = 0; l < at; l++) upper[l, at] = 0;
                continue;
            }
            for (var i = 0; i < n; i++) column[i] /= left;
            upper[at, at] = left;
            across.Add(column);
            kept.Add(j);
        }
        var used = kept.Count;
        // The inverse of the triangle gives the coefficients and their errors.
        var triangle = new double[used, used];
        for (var j = 0; j < used; j++)
        {
            triangle[j, j] = 1 / upper[j, j];
            for (var i = j - 1; i >= 0; i--)
            {
                double sum = 0;
                for (var l = i + 1; l <= j; l++) sum += upper[i, l] * triangle[l, j];
                triangle[i, j] = -sum / upper[i, i];
            }
        }
        var away = new double[n];
        for (var i = 0; i < n; i++) away[i] = m.Y[i] - my;
        var b = new double[k];
        var right = new double[used];
        for (var l = 0; l < used; l++) right[l] = Dot(across[l], away);
        for (var i = used - 1; i >= 0; i--)
        {
            var sum = right[i];
            for (var l = i + 1; l < used; l++) sum -= upper[i, l] * b[kept[l]];
            b[kept[i]] = sum / upper[i, i];
        }

        static double Dot(double[] p, double[] q)
        {
            double sum = 0;
            for (var i = 0; i < p.Length; i++) sum += p[i] * q[i];
            return sum;
        }
        if (used == 1)
        {
            // One variable: a line through whole numbers comes out exact.
            double sxy = 0, sxx = 0;
            for (var i = 0; i < n; i++)
            {
                var x = m.X[i][kept[0]] - means[kept[0]];
                sxy += x * away[i];
                sxx += x * x;
            }
            if (sxy == Math.Floor(sxy) && sxx == Math.Floor(sxx)) b[kept[0]] = sxy / sxx;
        }
        var intercept = my;
        for (var j = 0; j < k; j++) intercept = Values.Add(intercept, -b[j] * means[j]);

        double residual = 0, total = 0;
        for (var i = 0; i < n; i++)
        {
            var predicted = intercept;
            for (var j = 0; j < k; j++) predicted += b[j] * m.X[i][j];
            residual += (m.Y[i] - predicted) * (m.Y[i] - predicted);
            total += (m.Y[i] - my) * (m.Y[i] - my);
        }
        double df = n - used - (withIntercept ? 1 : 0);
        var regression = total - residual;
        var variance = df > 0 ? residual / df : 0;
        var errors = new double[k];
        double spread = withIntercept ? 1.0 / n : 0;
        for (var j = 0; j < used; j++)
        {
            double own = 0, all = 0;
            for (var l = j; l < used; l++) own += triangle[j, l] * triangle[j, l];
            errors[kept[j]] = Math.Sqrt(variance * own);
            for (var l = 0; l <= j; l++) all += triangle[l, j] * means[kept[l]];
            spread += all * all;
        }
        return new Fit(b, intercept, errors, Math.Sqrt(variance * spread), total == 0 ? 1 : regression / total, Math.Sqrt(variance),
            variance == 0 ? double.PositiveInfinity : regression / Math.Max(1, used) / variance, df, regression, residual);
    }

    private static Operand Estimate(Evaluator ev, Operand[] a, bool exponential)
    {
        var withIntercept = !a.Has(2) || ev.Flag(a, 2);
        var statistics = ev.Flag(a, 3);
        var fit = Solve(Observations(ev, a, exponential), withIntercept);
        var k = fit.Coefficients.Length;
        var r = ev.NewArray(statistics ? 5 : 1, k + 1);
        for (var i = 0; i < r.GetLength(0); i++)
            for (var j = 0; j <= k; j++) r[i, j] = CellValue.Of(CellError.NA);
        double Shown(double v) => exponential ? Math.Exp(v) : v;
        // Coefficients come last variable first, the constant at the end.
        for (var j = 0; j < k; j++) r[0, j] = CellValue.Of(Shown(fit.Coefficients[k - 1 - j]));
        r[0, k] = CellValue.Of(withIntercept ? Shown(fit.Intercept) : exponential ? 1.0 : 0.0);
        if (!statistics) return r;
        for (var j = 0; j < k; j++) r[1, j] = CellValue.Of(fit.Errors[k - 1 - j]);
        if (withIntercept) r[1, k] = CellValue.Of(fit.InterceptError);
        r[2, 0] = CellValue.Of(fit.R2);
        r[2, 1] = CellValue.Of(fit.Error);
        r[3, 0] = CellValue.Of(fit.F);
        r[3, 1] = CellValue.Of(fit.Df);
        r[4, 0] = CellValue.Of(fit.Regression);
        r[4, 1] = CellValue.Of(fit.Residual);
        return r;
    }

    private static Operand Predict(Evaluator ev, Operand[] a, bool exponential)
    {
        var model = Observations(ev, a, exponential);
        var withIntercept = !a.Has(3) || ev.Flag(a, 3);
        var fit = Solve(model, withIntercept);
        var k = fit.Coefficients.Length;
        CellValue[,] wanted;
        if (a.Has(2)) wanted = ev.Table(a[2]);
        else if (a.Has(1)) wanted = ev.Table(a[1]);
        else
        {
            wanted = ev.NewArray(model.YInRow ? 1 : model.Y.Length, model.YInRow ? model.Y.Length : 1);
            for (var i = 0; i < model.Y.Length; i++) wanted[model.YInRow ? 0 : i, model.YInRow ? i : 0] = CellValue.Of((double)(i + 1));
        }
        double Value(double[] x)
        {
            var v = withIntercept ? fit.Intercept : 0;
            for (var j = 0; j < k; j++) v += fit.Coefficients[j] * x[j];
            return exponential ? Math.Exp(v) : v;
        }
        var flat = Vector(ev, wanted);
        if (k == 1)
        {
            var r = ev.NewArray(wanted.GetLength(0), wanted.GetLength(1));
            for (var i = 0; i < flat.Length; i++) r[i / wanted.GetLength(1), i % wanted.GetLength(1)] = CellValue.Of(Value([flat[i]]));
            return r;
        }
        if (model.YInRow) wanted = Flip(wanted);
        Args.Require(wanted.GetLength(1) == k, CellError.Ref);
        flat = Vector(ev, wanted);
        var result = ev.NewArray(wanted.GetLength(0), 1);
        for (var i = 0; i < wanted.GetLength(0); i++) result[i, 0] = CellValue.Of(Value(flat[(i * k)..((i + 1) * k)]));
        return model.YInRow ? Flip(result) : result;
    }

    static partial void RegisterRegression()
    {
        Line("CORREL", 2, (_, _, sxx, syy, sxy, _) => sxx == 0 || syy == 0 ? CellError.Div0 : sxy / Math.Sqrt(sxx * syy));
        Alias("PEARSON", "CORREL");
        Line("RSQ", 2, (_, _, sxx, syy, sxy, _) => sxx == 0 || syy == 0 ? CellError.Div0 : sxy * sxy / (sxx * syy));
        Line("COVAR", 1, (_, _, _, _, sxy, n) => sxy / n);
        Alias("COVARIANCE.P", "COVAR");
        Line("COVARIANCE.S", 2, (_, _, _, _, sxy, n) => sxy / (n - 1));
        // Their arguments are known ys first.
        Line("SLOPE", 2, (_, _, _, syy, sxy, _) => syy == 0 ? CellError.Div0 : sxy / syy);
        Line("INTERCEPT", 2, (my, mx, _, syy, sxy, _) => syy == 0 ? CellError.Div0 : my - sxy / syy * mx);
        Line("STEYX", 3, (_, _, sxx, syy, sxy, n) => syy == 0 ? CellError.Div0 : Math.Sqrt(Math.Max(0, sxx - sxy * sxy / syy) / (n - 2)));
        Fn("FORECAST", 3, 3, "SR", (ev, a) =>
        {
            var at = ev.Num(a, 0);
            var (y, x) = NumberPairs(ev, a[1], a[2]);
            Args.Require(x.Count > 0, CellError.Div0);
            double mx = Mean(x), my = Mean(y), sxx = 0, sxy = 0;
            for (var i = 0; i < x.Count; i++)
            {
                sxx += (x[i] - mx) * (x[i] - mx);
                sxy += (x[i] - mx) * (y[i] - my);
            }
            // Slope and intercept first, as Excel does it.
            return sxx == 0 ? CellError.Div0 : my - sxy / sxx * mx + sxy / sxx * at;
        });
        Alias("FORECAST.LINEAR", "FORECAST");
        Fn("LINEST", 1, 4, "AACC", (ev, a) => Estimate(ev, a, false));
        Fn("LOGEST", 1, 4, "AACC", (ev, a) => Estimate(ev, a, true));
        Fn("TREND", 1, 4, "AAAC", (ev, a) => Predict(ev, a, false));
        Fn("GROWTH", 1, 4, "AAAC", (ev, a) => Predict(ev, a, true));
    }
}
