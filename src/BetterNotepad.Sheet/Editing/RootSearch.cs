using System.Globalization;

namespace BetterNotepad.Sheet.Editing;

/// <summary>
/// Looks for the number at which a function reaches a goal, knowing nothing of the function: it can be steep, flat, broken in places
/// (NaN) or jump. First it follows the slope from the start, then it looks farther and farther out on both sides, then for a place
/// that only touches the goal. Between two values on both sides of the goal the answer is narrowed down to the last digit.
/// </summary>
/// <param name="function">The value at a number; NaN where there is none.</param>
/// <param name="tolerance">How near the goal counts as reached. Nearer is always tried.</param>
/// <param name="tries">How often the function may be computed.</param>
internal sealed class RootSearch(Func<double, double> function, double goal, double tolerance, int tries)
{
    private readonly SortedList<double, double> _seen = [];
    private readonly List<(double A, double B)> _refused = [];
    private double _start, _scale;
    private int _left = tries;

    /// <summary>The number whose value came nearest to the goal, and that value.</summary>
    public double Best { get; private set; } = double.NaN;
    public double BestValue { get; private set; } = double.NaN;

    /// <summary>Every number tried gave the same value: it does not depend on it.</summary>
    public bool IsConstant { get; private set; }

    public bool IsReached => Off <= tolerance || Off <= 1e-12 * Math.Abs(goal);

    private double Off => double.IsNaN(BestValue) ? double.PositiveInfinity : Math.Abs(BestValue - goal);

    /// <summary>What two computations of the same value may differ by: nothing below this can be made better.</summary>
    private double Noise => Math.Max(4e-16 * Math.Abs(goal), 1e-15 * tolerance);

    private bool Finished => Off <= Noise || _left <= 0;

    public void Run(double start)
    {
        _start = start;
        _scale = start == 0 ? 1 : Math.Abs(start);
        var first = At(start);
        for (var step = 0.01 * _scale; double.IsNaN(first) && step < 1e6 * _scale && _left > 0; step *= 10)
            foreach (var x in (double[])[start + step, start - step])
                if (double.IsNaN(first) && At(x) is var v && !double.IsNaN(v)) (first, _start) = (v, x);
        if (double.IsNaN(first)) return;
        if (!Finished && !FollowSlope() && !Finished && !LookAround() && !Finished && !Touch() && !Finished) LookCloser();
        IsConstant = _seen.Count > 2 && _seen.Values.All(v => v == first);
        if (IsReached) Shorten();
    }

    /// <summary>The distance to the goal at a number.</summary>
    private double At(double x)
    {
        if (_seen.TryGetValue(x, out var known)) return known;
        if (!double.IsFinite(x) || _left <= 0) return double.NaN;
        _left--;
        var v = function(x);
        if (!double.IsFinite(v)) return double.NaN;
        if (Math.Abs(v - goal) < Off) (Best, BestValue) = (x, v);
        return _seen[x] = v - goal;
    }

    // ───────────── from the start along the slope ─────────────

    private bool FollowSlope()
    {
        double a = _start, fa = At(a), b = a, fb = double.NaN;
        // the first step has to change something
        for (var step = 0.01 * _scale; step < 1e5 * _scale && !Finished; step *= 10)
        {
            if (Moved(a + step) || Moved(a - step)) break;

            bool Moved(double x)
            {
                (b, fb) = (x, At(x));
                return !double.IsNaN(fb) && fb != fa;
            }
        }
        if (double.IsNaN(fb) || fb == fa) return false;
        var worse = 0;
        for (var i = 0; i < 60 && !Finished; i++)
        {
            if (Between(a, b)) return Narrow(a, b);
            if (Math.Abs(fa) < Math.Abs(fb)) (a, fa, b, fb) = (b, fb, a, fa); // b is the nearer one
            if (fa == fb) return false;
            var step = -fb * (b - a) / (fb - fa);
            // far away the slope says little
            var most = 50 * Math.Max(Math.Abs(b - a), 1e-3 * _scale);
            step = Math.Clamp(step, -most, most);
            var c = b + step;
            if (c == b || Math.Abs(step) <= 1e-15 * Math.Abs(b)) return IsReached;
            var fc = At(c);
            for (var n = 0; n < 12 && double.IsNaN(fc) && _left > 0; n++) fc = At(c = b + (step /= 4));
            if (double.IsNaN(fc)) return false;
            worse = Math.Abs(fc) < Math.Abs(fb) ? 0 : worse + 1;
            if (worse > 2) return IsReached && Math.Abs(b - a) < 1e-7 * _scale; // only rounding is left
            (a, fa, b, fb) = (b, fb, c, fc);
        }
        return Finished;
    }

    // ───────────── both sides of the goal ─────────────

    private bool Between(double a, double b) => _seen.TryGetValue(a, out var x) && _seen.TryGetValue(b, out var y) && x > 0 != y > 0 && !_refused.Exists(r => Math.Min(a, b) >= r.A && Math.Max(a, b) <= r.B);

    /// <summary>The goal lies between two values: closer and closer, by a line where that helps and by halves where not. False when the function jumps over the goal there.</summary>
    private bool Narrow(double a, double b)
    {
        if (a > b) (a, b) = (b, a);
        var (from, to) = (a, b);
        double fa = At(a), fb = At(b);
        var slow = 0;
        while (!Finished)
        {
            var width = b - a;
            if (Math.BitIncrement(a) >= b) break;
            double half = Middle(a, b), x = half;
            if (slow < 2)
            {
                // the line through both ends, never quite at an end
                x = a - fa * width / (fb - fa);
                var edge = Math.Min(width * 1e-3, Math.Max(Math.Abs(a), Math.Abs(b)) * 1e-15);
                if (!(x > a + edge)) x = a + edge;
                if (!(x < b - edge)) x = b - edge;
                if (!(x > a && x < b)) x = half;
            }
            else slow = 0;
            var fx = At(x);
            for (var i = 1; double.IsNaN(fx) && i < 8 && _left > 0; i++) fx = At(x = a + width * (i % 2 == 0 ? i : 8 - i) / 8);
            if (double.IsNaN(fx)) break;
            if (fx > 0 == fa > 0) (a, fa) = (x, fx);
            else (b, fb) = (x, fx);
            // both ends have to come closer: one that stays makes the line useless
            slow = b - a > width / 2 ? slow + 1 : 0;
        }
        if (IsReached) return true;
        _refused.Add((from, to));
        return false;
    }

    /// <summary>Between numbers of very different size the middle is the one between their sizes.</summary>
    private static double Middle(double a, double b) => a > 0 && b / a > 100 ? Math.Sqrt(a) * Math.Sqrt(b) : b < 0 && a / b > 100 ? -Math.Sqrt(-a) * Math.Sqrt(-b) : a + (b - a) / 2;

    // ───────────── farther out ─────────────

    private bool LookAround()
    {
        double left = _start, right = _start;
        for (var step = 0.01 * _scale; step < 1e13 * _scale && !Finished; step *= step < 100 * _scale ? 2 : 10)
        {
            if (Next(ref right, _start + step) || Next(ref left, _start - step)) return true;
        }
        return Finished;

        bool Next(ref double last, double x)
        {
            if (double.IsNaN(At(x))) return false;
            var before = last;
            last = x;
            // what was tried before may lie between
            var from = _seen.IndexOfKey(Math.Min(before, x));
            var to = _seen.IndexOfKey(Math.Max(before, x));
            for (var i = from; i < to; i++)
            {
                var (a, b) = (_seen.Keys[i], _seen.Keys[i + 1]);
                if (Between(a, b)) return Narrow(a, b);
            }
            return false;
        }
    }

    // ───────────── only touching ─────────────

    /// <summary>All values lie on one side: goes down to the lowest place next to the best one.</summary>
    private bool Touch()
    {
        var i = _seen.IndexOfKey(Best);
        if (i <= 0 || i >= _seen.Count - 1) return false;
        double a = _seen.Keys[i - 1], b = Best, c = _seen.Keys[i + 1];
        const double golden = 0.381966011250105;
        for (var n = 0; n < 90 && !Finished && c - a > 1e-15 * Math.Max(Math.Abs(b), 1e-300); n++)
        {
            double fa = Math.Abs(At(a)), fb = Math.Abs(At(b)), fc = Math.Abs(At(c));
            // the lowest point of the parabola through the three, else a part of the longer side
            double p = (b - a) * (b - a) * (fb - fc) - (b - c) * (b - c) * (fb - fa), q = 2 * ((b - a) * (fb - fc) - (b - c) * (fb - fa));
            var x = n % 3 != 2 && q != 0 ? b - p / q : double.NaN;
            if (!(x > a && x < c) || x == b) x = b - a > c - b ? b - golden * (b - a) : b + golden * (c - b);
            if (x == b || x <= a || x >= c) break;
            var fx = At(x);
            if (double.IsNaN(fx)) return false;
            if (Between(b, x)) return Narrow(b, x);
            if (Math.Abs(fx) <= fb) (a, b, c) = x < b ? (a, x, b) : (b, x, c);
            else if (x < b) a = x;
            else c = x;
        }
        return IsReached;
    }

    /// <summary>The last try: between what is known around the start.</summary>
    private void LookCloser()
    {
        for (var tries = 64; tries > 0 && !Finished;)
        {
            var near = _seen.Keys.Where(x => Math.Abs(x - _start) <= 12 * _scale).ToArray();
            if (near.Length < 2) return;
            for (var i = 0; i + 1 < near.Length && tries > 0 && !Finished; i++)
            {
                var x = near[i] + (near[i + 1] - near[i]) / 2;
                tries--;
                if (double.IsNaN(At(x))) continue;
                if (Between(near[i], x) && Narrow(near[i], x) || Between(x, near[i + 1]) && Narrow(x, near[i + 1])) return;
            }
        }
    }

    // ───────────── a number people would write ─────────────

    /// <summary>0.07 instead of 0.0700000000000003, when it is as good.</summary>
    private void Shorten()
    {
        _left = Math.Max(_left, 3);
        var off = Off;
        for (var digits = 0; digits <= 15; digits++)
        {
            var x = digits == 0 ? 0 : double.Parse(Best.ToString("E" + (digits - 1), CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
            if (x == Best) return;
            if (Math.Abs(x - Best) > 1e-9 * (digits == 0 ? _scale : Math.Abs(Best))) continue;
            var v = _seen.TryGetValue(x, out var known) ? known : At(x);
            if (Math.Abs(v) <= Math.Max(off, 1e-14 * Math.Abs(goal)))
            {
                (Best, BestValue) = (x, v + goal);
                return;
            }
            if (_left <= 0) return;
        }
    }
}
