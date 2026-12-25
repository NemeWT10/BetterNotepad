namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// Forecasts by exponential smoothing with additive errors, trend and season (AAA). The model, its start without a season, the statistics and the
/// interval are Excel's to the last digit; the weights are searched more thoroughly than Excel does it, so forecasts may differ a little.
/// </summary>
internal static partial class FunctionLibrary
{
    private const double NoSeason = 2.220446049250313E-16;

    private sealed record Smoothed(double Alpha, double Beta, double Gamma, double Level, double Trend, double[] Season, double[] Values, double[] Errors, double First, double Step, bool Months)
    {
        public double Spread => Math.Sqrt(Errors.Sum(e => e * e) / Errors.Length);

        /// <summary>How many steps a point lies behind the last one of the timeline.</summary>
        public double Ahead(double at, bool date1904) => (Months ? MonthsBetween(First, at, date1904) : (at - First) / Step) - (Values.Length - 1);

        public double Forecast(double steps) => Level + steps * Trend + (Season.Length > 1 ? Season[(Values.Length - 1 + Math.Max(0, (int)Math.Ceiling(steps - 1e-9))) % Season.Length] : 0);

        public double Interval(double steps, double confidence)
        {
            double sum = 1;
            for (var j = 1; j < steps - 1e-9; j++)
            {
                var c = Alpha + Beta * j + (Season.Length > 1 && j % Season.Length == 0 ? Gamma : 0);
                sum += c * c;
            }
            return Special.NormalInverse((1 + confidence) / 2) * Spread * Math.Sqrt(sum);
        }
    }

    private static double MonthsBetween(double from, double to, bool date1904)
    {
        var ((y1, m1, d1), (y2, m2, d2)) = (Dates.Parts(from, date1904), Dates.Parts(to, date1904));
        return (y2 - y1) * 12 + m2 - m1 + (d2 == d1 || d2 == Day.DaysIn(y2, m2) && d1 > d2 || d1 == Day.DaysIn(y1, m1) && d2 == Day.DaysIn(y2, m2) ? 0 : (d2 - d1) / 31.0);
    }

    static partial void RegisterSmoothing()
    {
        Fn("FORECAST.ETS", 3, 6, "SAASSS", (ev, a) =>
        {
            var at = ev.Num(a, 0);
            var m = Smooth(ev, a[1], a[2], ev.Int(a, 3, 1), ev.Int(a, 4, 1), ev.Int(a, 5, 1));
            var steps = m.Ahead(at, ev.Date1904);
            Need(steps >= 0);
            return m.Forecast(steps);
        });
        Fn("FORECAST.ETS.CONFINT", 3, 7, "SAASSSS", (ev, a) =>
        {
            double at = ev.Num(a, 0), confidence = ev.Num(a, 3, 0.95);
            Need(confidence is > 0 and < 1);
            var m = Smooth(ev, a[1], a[2], ev.Int(a, 4, 1), ev.Int(a, 5, 1), ev.Int(a, 6, 1));
            var steps = m.Ahead(at, ev.Date1904);
            Need(steps >= 0);
            return m.Interval(steps, confidence);
        });
        Fn("FORECAST.ETS.SEASONALITY", 2, 4, "AASS", (ev, a) =>
        {
            var (y, _, _, _) = Timeline(ev, a[0], a[1], ev.Int(a, 2, 1), ev.Int(a, 3, 1));
            return SeasonOf(y) is > 1 and var season ? season : 0;
        });
        Fn("FORECAST.ETS.STAT", 3, 6, "AASSSS", (ev, a) =>
        {
            var which = ev.Int(a, 2);
            Need(which is >= 1 and <= 8);
            var m = Smooth(ev, a[0], a[1], ev.Int(a, 3, 1), ev.Int(a, 4, 1), ev.Int(a, 5, 1));
            // With a season the last one is what the errors are taken from, and what stands before it the measure.
            int n = m.Values.Length, from = m.Season.Length > 1 ? n - m.Season.Length : 0, before = from > 0 ? from : n;
            double sum = 0, squares = 0, relative = 0, naive = 0;
            for (var i = from; i < n; i++)
            {
                double e = Math.Abs(m.Errors[i]), size = Math.Abs(m.Values[i]) + Math.Abs(m.Values[i] - m.Errors[i]);
                sum += e;
                squares += e * e;
                if (size > 0) relative += 2 * e / size;
            }
            for (var i = 1; i < before; i++) naive += Math.Abs(m.Values[i] - m.Values[i - 1]);
            var count = n - from;
            return which switch
            {
                1 => m.Alpha, 2 => m.Beta, 3 => m.Gamma, 4 => naive == 0 ? 0 : sum / count / (naive / (before - 1)), 5 => relative / count, 6 => sum / count, 7 => Math.Sqrt(squares / count), _ => m.Step,
            };
        });
    }

    /// <summary>The values in the order of time, one for each step: several of one time are put together, missing ones filled in.</summary>
    private static (double[] Values, double First, double Step, bool Months) Timeline(Evaluator ev, in Operand values, in Operand times, int completion, int aggregation)
    {
        Need(completion is 0 or 1 && aggregation is >= 1 and <= 7);
        CellValue[,] ys = ev.Cells(values), ts = ev.Cells(times);
        Args.Require(ys.Length == ts.Length, CellError.NA);
        var points = new List<(double Time, CellValue Value)>();
        using (var y = ys.Cast<CellValue>().GetEnumerator())
            foreach (var t in ts)
            {
                y.MoveNext();
                if (t.IsError) throw new EvalError(t.Error);
                if (y.Current.IsError) throw new EvalError(y.Current.Error);
                Args.Require(t.Kind == ValueKind.Number, CellError.Value);
                points.Add((t.Number, y.Current));
            }
        var groups = points.GroupBy(p => p.Time).OrderBy(g => g.Key).ToArray();
        Need(groups.Length > 1);
        var at = Array.ConvertAll(groups, g => g.Key);
        var months = at[0] >= 1 && Array.TrueForAll(at, t => t == Math.Floor(t)) && at[1] - at[0] >= 28 && Array.TrueForAll(at, t => MonthsBetween(at[0], t, ev.Date1904) % 1 == 0);
        var place = Array.ConvertAll(at, t => months ? MonthsBetween(at[0], t, ev.Date1904) : t - at[0]);
        var step = double.MaxValue;
        for (var i = 1; i < place.Length; i++) step = Math.Min(step, place[i] - place[i - 1]);
        Need(step > 0 && place[^1] / step < 1e6);
        var n = (int)Math.Round(place[^1] / step) + 1;
        // Up to 30 % may be missing.
        Need(n - at.Length <= 0.3 * n);
        var result = new double[n];
        var known = new bool[n];
        for (var i = 0; i < groups.Length; i++)
        {
            var k = place[i] / step;
            Need(Math.Abs(k - Math.Round(k)) < 1e-6);
            var g = groups[i].Where(p => p.Value.Kind == ValueKind.Number).Select(p => p.Value.Number).ToList();
            var all = groups[i].Count(p => !p.Value.IsEmpty);
            if (g.Count == 0 && aggregation is not (2 or 3)) continue;
            result[(int)Math.Round(k)] = aggregation switch { 1 => g.Average(), 2 => g.Count, 3 => all, 4 => g.Max(), 5 => Median(g), 6 => g.Min(), _ => g.Sum() };
            known[(int)Math.Round(k)] = true;
        }
        if (completion == 1)
            for (var i = 1; i < n; i++)
            {
                if (known[i] || !known[i - 1]) continue;
                var next = Array.IndexOf(known, true, i);
                if (next < 0) break;
                for (var k = i; k < next; k++) result[k] = result[i - 1] + (result[next] - result[i - 1]) * (k - i + 1) / (next - i + 1);
                i = next;
            }
        return (result, at[0], months ? step : step, months);

        static double Median(List<double> x)
        {
            x.Sort();
            return x.Count % 2 == 1 ? x[x.Count / 2] : (x[x.Count / 2 - 1] + x[x.Count / 2]) / 2;
        }
    }

    /// <summary>The length of the season: where the values without their trend are most like themselves; 1 when nowhere.</summary>
    private static int SeasonOf(double[] y)
    {
        var n = y.Length;
        if (n < 4) return 1;
        var (slope, start) = Line(y);
        var rest = y.Select((v, i) => v - start - slope * i).ToArray();
        var total = rest.Sum(v => v * v);
        if (total <= 1e-20 * y.Sum(v => v * v)) return 1;
        var best = 1;
        double most = 0;
        for (var lag = 2; lag <= Math.Min(n / 2, 8760); lag++)
        {
            double sum = 0, a = 0, b = 0;
            for (var i = lag; i < n; i++)
            {
                sum += rest[i] * rest[i - lag];
                a += rest[i] * rest[i];
                b += rest[i - lag] * rest[i - lag];
            }
            var like = a > 0 && b > 0 ? sum / Math.Sqrt(a * b) : 0;
            // More than chance: 1.96 / √n, and at least half; a multiple of a season is only taken when it is clearly better.
            if (like > Math.Max(0.5, 1.96 / Math.Sqrt(n)) && like > most + 0.02) (best, most) = (lag, like);
        }
        return best;
    }

    private static (double Slope, double Start) Line(double[] y)
    {
        double n = y.Length, middle = (n - 1) / 2, mean = y.Average(), sum = 0;
        for (var i = 0; i < y.Length; i++) sum += (i - middle) * (y[i] - mean);
        var slope = sum / (n * (n * n - 1) / 12);
        return (slope, mean - slope * middle);
    }

    private static Smoothed Smooth(Evaluator ev, in Operand values, in Operand times, int seasonality, int completion, int aggregation)
    {
        Need(seasonality is >= 0 and <= 8760);
        var (y, first, step, months) = Timeline(ev, values, times, completion, aggregation);
        // Left out and 1 both leave it to the program to find the season, as in Excel; 0 is none.
        var m = seasonality == 0 ? 1 : seasonality == 1 ? SeasonOf(y) : seasonality;
        if (y.Length < 2 * m) m = 1;
        var season = m > 1 ? StartSeason(y, m) : [0];
        var trend = Line(m > 1 ? y.Select((v, i) => v - season[i % m]).ToArray() : y).Slope;
        var errors = new double[y.Length];
        var work = new double[m];

        // The sum of the squared errors of a set of weights.
        double Run(double alpha, double beta, double gamma, out double level, out double slope)
        {
            season.CopyTo(work, 0);
            level = y[0] - work[0];
            slope = trend;
            errors[0] = 0;
            double sum = 0;
            for (var i = 1; i < y.Length; i++)
            {
                var e = y[i] - level - slope - work[i % m];
                errors[i] = e;
                sum += e * e;
                level += slope + alpha * e;
                slope += beta * e;
                if (m > 1) work[i % m] += gamma * e;
            }
            return sum;
        }

        // Weights in thousandths: the best of a coarse net, then ever smaller steps around it.
        var best = (A: 1, B: 1, C: 1);
        var least = double.MaxValue;
        void Try(int a, int b, int c)
        {
            if (a is < 1 or > 999 || b < 1 || b > a || c < 1 || m > 1 && a + c > 1000) return;
            ev.Cancel.ThrowIfCancellationRequested();
            var sum = Run(a / 1000.0, b / 1000.0, c / 1000.0, out _, out _);
            if (sum >= least) return;
            least = sum;
            best = (a, b, c);
        }
        int[] net = y.Length > 20000 ? [1, 100, 500, 900] : [1, 50, 100, 200, 300, 400, 500, 600, 700, 800, 900, 999];
        foreach (var a in net)
            foreach (var b in net)
                if (m == 1) Try(a, b, 1);
                else
                    foreach (var c in net) Try(a, b, c);
        for (var by = 50; by > 0; by = by == 1 ? 0 : (by + 1) / 3)
            for (var moved = true; moved;)
            {
                var (a, b, c) = best;
                for (var i = -1; i <= 1; i++)
                    for (var j = -1; j <= 1; j++)
                        for (var k = m > 1 ? -1 : 0; k <= (m > 1 ? 1 : 0); k++) Try(a + i * by, b + j * by, c + k * by);
                moved = best != (a, b, c);
            }
        double alpha = best.A / 1000.0, beta = best.B / 1000.0, gamma = best.C / 1000.0;
        Run(alpha, beta, gamma, out var last, out var end);
        return new Smoothed(alpha, beta, m > 1 ? gamma : NoSeason, last, end, work, y, errors, first, step, months);
    }

    /// <summary>What each part of the season lies above or below the moving average of a whole one.</summary>
    private static double[] StartSeason(double[] y, int m)
    {
        var sum = new double[m];
        var count = new int[m];
        for (var i = m / 2; i + m / 2 < y.Length; i++)
        {
            double around = 0;
            for (var k = i - m / 2; k <= i + m / 2; k++) around += y[k] * (m % 2 == 0 && (k == i - m / 2 || k == i + m / 2) ? 0.5 : 1);
            sum[i % m] += y[i] - around / m;
            count[i % m]++;
        }
        for (var i = 0; i < m; i++) sum[i] /= Math.Max(1, count[i]);
        var mean = sum.Average();
        for (var i = 0; i < m; i++) sum[i] -= mean;
        return sum;
    }
}
