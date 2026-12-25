namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    private static double Checked(double v) => double.IsFinite(v) ? v : throw new EvalError(CellError.Num);

    /// <summary>Rounds a value to digits the way a person would: 2.675 is 2.68 although the stored number is a hair lower.</summary>
    internal static double RoundTo(double v, int digits, MidpointRounding mode = MidpointRounding.AwayFromZero)
    {
        if (digits > 308 || v == 0) return v;
        if (digits < -308) return 0;
        var p = Math.Pow(10, Math.Abs(digits));
        var scaled = digits >= 0 ? v * p : v / p;
        // All digits a double holds are before that place already.
        if (digits > 0 && Math.Abs(scaled) >= 1e15) return v;
        scaled = Values.Round15(scaled);
        var r = mode switch
        {
            MidpointRounding.ToZero => Math.Truncate(scaled),
            MidpointRounding.ToPositiveInfinity => Math.Sign(scaled) * Math.Ceiling(Math.Abs(scaled)),
            _ => Math.Round(scaled, MidpointRounding.AwayFromZero),
        };
        return digits >= 0 ? r / p : r * p;
    }

    private static double Floor15(double v) => Math.Floor(Values.Round15(v));

    private static double Ceiling15(double v) => Math.Ceiling(Values.Round15(v));

    private static double Factorial(double n)
    {
        Args.Require(n is >= 0 and < 171);
        double r = 1;
        for (var i = 2; i <= (int)n; i++) r *= i;
        return r;
    }

    internal static double Combinations(double n, double k)
    {
        n = Math.Floor(n);
        k = Math.Floor(k);
        Args.Require(n is >= 0 and <= int.MaxValue && k >= 0 && k <= n);
        k = Math.Min(k, n - k);
        double r = 1;
        for (var i = 1; i <= k; i++)
        {
            r = r > 1e290 ? r / i * (n - k + i) : r * (n - k + i) / i;
            Args.Require(double.IsFinite(r));
        }
        return Math.Round(r);
    }

    private static double Gcd(double a, double b)
    {
        while (b >= 1) (a, b) = (b, Math.IEEERemainder(a, b) is var m && m < 0 ? m + b : m);
        return a;
    }

    /// <summary>CEILING and FLOOR: to a multiple of the significance.</summary>
    private static double Multiple(double x, double significance, bool up)
    {
        var q = x / significance;
        return (up ? Ceiling15(q) : Floor15(q)) * significance;
    }

    private static void RegisterMath()
    {
        Math1("ABS", Math.Abs);
        Math1("SIGN", x => Math.Sign(x));
        Math1("SQRT", x => x < 0 ? double.NaN : Math.Sqrt(x));
        Math1("SQRTPI", x => x < 0 ? double.NaN : Math.Sqrt(x * Math.PI));
        Math1("EXP", Math.Exp);
        Math1("LN", x => x <= 0 ? double.NaN : Math.Log(x));
        Math1("LOG10", x => x <= 0 ? double.NaN : Math.Log10(x));
        Scalar("LOG", 1, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), b = ev.Num(a, 1, 10);
            Args.Require(x > 0 && b > 0);
            if (b == 1) return CellError.Div0;
            return b == 10 ? Math.Log10(x) : Math.Log(x) / Math.Log(b);
        });
        Scalar("POWER", 2, 2, (ev, a) => Evaluator.Power(ev.Num(a, 0), ev.Num(a, 1)));
        Scalar("PI", 0, 0, (_, _) => Math.PI);
        Math1("SIN", Trigonometry.Sin);
        Math1("COS", Trigonometry.Cos);
        Math1("TAN", Trigonometry.Tan);
        Math1("ASIN", Math.Asin);
        Math1("ACOS", Math.Acos);
        Math1("ATAN", Math.Atan);
        Scalar("ATAN2", 2, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), y = ev.Num(a, 1);
            return x == 0 && y == 0 ? CellError.Div0 : Math.Atan2(y, x);
        });
        Math1("SINH", Math.Sinh);
        Math1("COSH", Math.Cosh);
        Math1("TANH", Math.Tanh);
        Math1("ASINH", x => Math.Abs(x) < 0.1 ? Math.Sign(x) * Special.Log1p(Math.Abs(x) + x * x / (1 + Math.Sqrt(1 + x * x))) : Math.Asinh(x));
        Math1("ACOSH", Math.Acosh);
        Math1("ATANH", x => Math.Abs(x) >= 1 ? double.NaN : Math.Atanh(x));
        Scalar("COT", 1, 1, (ev, a) => ev.Num(a, 0) is var x && x == 0 ? CellError.Div0 : 1 / Trigonometry.Tan(x));
        Scalar("CSC", 1, 1, (ev, a) => ev.Num(a, 0) is var x && x == 0 ? CellError.Div0 : 1 / Trigonometry.Sin(x));
        Math1("SEC", x => 1 / Trigonometry.Cos(x));
        Scalar("COTH", 1, 1, (ev, a) => ev.Num(a, 0) is var x && x == 0 ? CellError.Div0 : 1 / Math.Tanh(x));
        Scalar("CSCH", 1, 1, (ev, a) => ev.Num(a, 0) is var x && x == 0 ? CellError.Div0 : 1 / Math.Sinh(x));
        Math1("SECH", x => 1 / Math.Cosh(x));
        Scalar("ACOT", 1, 1, (ev, a) => Math.Atan2(1, ev.Num(a, 0)));
        Math1("ACOTH", x => Math.Abs(x) <= 1 ? double.NaN : 0.5 * Special.Log1p(2 / (x - 1)));
        Math1("DEGREES", x => x * 180 / Math.PI);
        Math1("RADIANS", x => x * Math.PI / 180);

        Math1("INT", Floor15);
        Scalar("TRUNC", 1, 2, (ev, a) => RoundTo(ev.Num(a, 0), ev.Whole(a, 1), MidpointRounding.ToZero));
        Scalar("ROUND", 2, 2, (ev, a) => ev.Num(a, 0) is var x && ev.Whole(a, 1) is var n && n == int.MaxValue ? 0 : RoundTo(x, n));
        Scalar("ROUNDDOWN", 2, 2, (ev, a) => RoundTo(ev.Num(a, 0), ev.Whole(a, 1), MidpointRounding.ToZero));
        Scalar("ROUNDUP", 2, 2, (ev, a) => RoundTo(ev.Num(a, 0), ev.Whole(a, 1), MidpointRounding.ToPositiveInfinity));
        Math1("EVEN", x => Math.Sign(x) * Ceiling15(Math.Abs(x) / 2) * 2);
        Math1("ODD", x => x == 0 ? 1 : Math.Sign(x) * (Ceiling15((Math.Abs(x) + 1) / 2) * 2 - 1));
        Scalar("MOD", 2, 2, (ev, a) =>
        {
            double n = ev.Num(a, 0), d = ev.Num(a, 1);
            if (d == 0) return CellError.Div0;
            Args.Require(Math.Abs(n / d) < 1125900000000);
            var r = n % d;
            return r != 0 && Math.Sign(r) != Math.Sign(d) ? r + d : r;
        });
        Scalar("QUOTIENT", 2, 2, (ev, a) =>
        {
            double n = ev.Num(a, 0), d = ev.Num(a, 1);
            return d == 0 ? CellError.Div0 : Math.Truncate(n / d);
        });
        Scalar("MROUND", 2, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), m = ev.Num(a, 1);
            if (x == 0 || m == 0) return 0.0;
            Args.Require(Math.Sign(x) == Math.Sign(m));
            // Halves go up, also those a hair below because of how the numbers are stored (but not two hairs: MROUND(6.05,0.1) is 6).
            var whole = Math.Floor(x / m);
            return (x / m - whole >= 0.5 - 5e-15 ? whole + 1 : whole) * m;
        });
        Scalar("CEILING", 2, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), s = ev.Num(a, 1);
            if (x == 0 || s == 0) return 0.0;
            Args.Require(!(x > 0 && s < 0));
            return Multiple(x, s, true);
        });
        Scalar("FLOOR", 2, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), s = ev.Num(a, 1);
            if (x == 0) return 0.0;
            if (s == 0) return CellError.Div0;
            Args.Require(!(x > 0 && s < 0));
            return Multiple(x, s, false);
        });
        Scalar("CEILING.MATH", 1, 3, (ev, a) => MathRound(ev, a, true));
        Scalar("FLOOR.MATH", 1, 3, (ev, a) => MathRound(ev, a, false));
        Scalar("CEILING.PRECISE", 1, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), s = Math.Abs(ev.Num(a, 1, 1));
            return s == 0 ? 0 : Multiple(x, s, true);
        });
        Alias("ISO.CEILING", "CEILING.PRECISE");
        Scalar("FLOOR.PRECISE", 1, 2, (ev, a) =>
        {
            double x = ev.Num(a, 0), s = Math.Abs(ev.Num(a, 1, 1));
            return s == 0 ? 0 : Multiple(x, s, false);
        });

        Math1("FACT", x => x < 0 ? double.NaN : Factorial(Math.Floor(x)));
        Math1("FACTDOUBLE", x =>
        {
            Args.Require(x >= -1 && x < 301);
            double r = 1;
            for (var i = (int)x; i > 1; i -= 2) r *= i;
            return r;
        });
        Scalar("COMBIN", 2, 2, (ev, a) => Combinations(ev.Num(a, 0), ev.Num(a, 1)));
        Scalar("COMBINA", 2, 2, (ev, a) =>
        {
            double n = Math.Floor(ev.Num(a, 0)), k = Math.Floor(ev.Num(a, 1));
            Args.Require(n is >= 0 and <= int.MaxValue && k is >= 0 and <= int.MaxValue && (n > 0 || k == 0));
            return k == 0 ? 1 : Combinations(n + k - 1, k);
        });
        Fn("GCD", 1, Many, "R", (ev, a) =>
        {
            double r = 0;
            foreach (var x in EveryNumber(ev, a))
            {
                Args.Require(x >= 0 && x < 9e15);
                r = Gcd(Math.Max(r, Math.Floor(x)), Math.Min(r, Math.Floor(x)));
            }
            return r;
        });
        Fn("LCM", 1, Many, "R", (ev, a) =>
        {
            double r = 1;
            var numbers = EveryNumber(ev, a);
            Args.Require(numbers.All(x => x is >= 0 and < 9e15));
            foreach (var x in numbers)
            {
                var v = Math.Floor(x);
                if (v == 0) return 0.0;
                r = r / Gcd(Math.Max(r, v), Math.Min(r, v)) * v;
                Args.Require(r < 9e15);
            }
            return r;
        });
        Fn("MULTINOMIAL", 1, Many, "R", (ev, a) =>
        {
            double total = 0, r = 1;
            foreach (var x in EveryNumber(ev, a))
            {
                var v = Math.Floor(x);
                Args.Require(v >= 0);
                total += v;
                r = Checked(r * Combinations(total, v));
            }
            return r;
        });

        Fn("RAND", 0, 0, "S", (ev, _) => ev.Options.Random.NextDouble(), isVolatile: true);
        Add(new FunctionDef
        {
            Name = "RANDBETWEEN", Min = 2, Max = 2, Volatile = true, Body = (ev, a) =>
            {
                double lo = Math.Ceiling(ev.Num(a, 0)), hi = Math.Floor(ev.Num(a, 1));
                Args.Require(ev.Num(a, 0) <= ev.Num(a, 1));
                hi = Math.Max(lo, hi);
                return Math.Floor(lo + ev.Options.Random.NextDouble() * (hi - lo + 1));
            },
        });
        Fn("RANDARRAY", 0, 5, "S", (ev, a) =>
        {
            int rows = ev.Int(a, 0, 1), columns = ev.Int(a, 1, 1);
            double min = ev.Num(a, 2, 0), max = ev.Num(a, 3, 1);
            var whole = ev.Flag(a, 4);
            Args.Require(min <= max, CellError.Value);
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    var x = ev.Options.Random.NextDouble();
                    r[i, j] = CellValue.Of(whole ? Math.Min(Math.Floor(max), Math.Ceiling(min) + Math.Floor(x * (Math.Floor(max) - Math.Ceiling(min) + 1))) : min + x * (max - min));
                }
            return r;
        }, isVolatile: true);
        Fn("SEQUENCE", 1, 4, "S", (ev, a) =>
        {
            int rows = ev.Int(a, 0, 1), columns = ev.Int(a, 1, 1);
            double start = ev.Num(a, 2, 1), step = ev.Num(a, 3, 1);
            Args.Require(rows >= 0 && columns >= 0, CellError.Value);
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++) r[i, j] = CellValue.Of(start + step * (i * (long)columns + j));
            return r;
        });

        Scalar("ROMAN", 1, 2, (ev, a) =>
        {
            var n = ev.Int(a, 0);
            var form = i(a, 1);
            Args.Require(n is >= 0 and <= 3999 && form is >= 0 and <= 4, CellError.Value);
            return Roman(n, form);

            int i(Operand[] x, int k) => k < x.Length && x[k].Value.Kind == ValueKind.Bool ? x[k].Value.Bool ? 0 : 4 : ev.Int(x, k);
        });
        Scalar("ARABIC", 1, 1, (ev, a) =>
        {
            var s = ev.Str(a, 0).Trim().ToUpperInvariant();
            var sign = 1;
            if (s.StartsWith('-')) { sign = -1; s = s[1..]; }
            int total = 0, previous = 0;
            for (var i = s.Length - 1; i >= 0; i--)
            {
                var v = s[i] switch { 'I' => 1, 'V' => 5, 'X' => 10, 'L' => 50, 'C' => 100, 'D' => 500, 'M' => 1000, _ => throw new EvalError(CellError.Value) };
                total += v < previous ? -v : v;
                previous = Math.Max(previous, v);
            }
            return sign * total;
        });
        Scalar("BASE", 2, 3, (ev, a) =>
        {
            var x = Math.Floor(ev.Num(a, 0));
            int radix = ev.Int(a, 1), length = ev.Int(a, 2);
            Args.Require(x >= 0 && x < 9007199254740992 && radix is >= 2 and <= 36 && length is >= 0 and < 256);
            var n = (long)x;
            var s = "";
            do { s = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"[(int)(n % radix)] + s; n /= radix; }
            while (n > 0);
            return s.PadLeft(length, '0');
        });
        Scalar("DECIMAL", 2, 2, (ev, a) =>
        {
            var s = ev.Str(a, 0).Trim().ToUpperInvariant();
            var radix = ev.Int(a, 1);
            Args.Require(radix is >= 2 and <= 36 && s.Length < 256);
            double r = 0;
            // Hexadecimal may be written as 0xFF or FFh.
            if (radix == 16) s = s.StartsWith("0X") ? s[2..] : s.StartsWith('X') ? s[1..] : s.EndsWith('H') ? s[..^1] : s;
            foreach (var c in s)
            {
                var d = char.IsAsciiDigit(c) ? c - '0' : char.IsAsciiLetterUpper(c) ? c - 'A' + 10 : 99;
                Args.Require(d < radix);
                r = r * radix + d;
            }
            return Checked(r);
        });

        Fn("SUMSQ", 1, Many, "R", (ev, a) =>
        {
            double r = 0;
            ev.Numbers(a, x => r += x * x);
            return r;
        });
        Fn("SUMPRODUCT", 1, Many, "A", (ev, a) =>
        {
            var tables = a.Select(x => ev.Cells(x)).ToArray();
            int rows = tables[0].GetLength(0), columns = tables[0].GetLength(1);
            // An error inside counts before sizes that do not fit.
            foreach (var t in tables)
                foreach (var v in t)
                    if (v.IsError) return v;
            Args.Require(tables.All(t => t.GetLength(0) == rows && t.GetLength(1) == columns), CellError.Value);
            double total = 0;
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    double p = 1;
                    foreach (var t in tables)
                    {
                        var v = t[i, j];
                        p *= v.Kind == ValueKind.Number ? v.Number : 0;
                    }
                    total += p;
                }
            return total;
        });
        Pairs("SUMX2MY2", (x, y) => x * x - y * y);
        Pairs("SUMX2PY2", (x, y) => x * x + y * y);
        Pairs("SUMXMY2", (x, y) => (x - y) * (x - y));
        Fn("SERIESSUM", 4, 4, "SSSR", (ev, a) =>
        {
            double x = ev.Num(a, 0), n = ev.Num(a, 1), m = ev.Num(a, 2), total = 0;
            var i = 0;
            foreach (var c in ev.Table(a[3]))
            {
                var power = n + m * i++;
                Args.Require(x != 0 || power != 0);
                total += ev.Number(c) * Math.Pow(x, power);
            }
            return Checked(total);
        });

        Fn("MMULT", 2, 2, "A", (ev, a) =>
        {
            var x = Matrix(ev, a[0]);
            var y = Matrix(ev, a[1]);
            Args.Require(x.GetLength(1) == y.GetLength(0), CellError.Value);
            var r = ev.NewArray(x.GetLength(0), y.GetLength(1));
            for (var i = 0; i < x.GetLength(0); i++)
                for (var j = 0; j < y.GetLength(1); j++)
                {
                    double s = 0;
                    for (var k = 0; k < y.GetLength(0); k++) s += x[i, k] * y[k, j];
                    r[i, j] = CellValue.Of(s);
                }
            return r;
        });
        Fn("MDETERM", 1, 1, "A", (ev, a) =>
        {
            var m = Matrix(ev, a[0]);
            Args.Require(m.GetLength(0) == m.GetLength(1), CellError.Value);
            return Eliminate(m, null);
        });
        Fn("MINVERSE", 1, 1, "A", (ev, a) =>
        {
            var m = Matrix(ev, a[0]);
            var n = m.GetLength(0);
            Args.Require(n == m.GetLength(1), CellError.Value);
            var inverse = new double[n, n];
            for (var i = 0; i < n; i++) inverse[i, i] = 1;
            Args.Require(Eliminate(m, inverse) != 0);
            var r = new CellValue[n, n];
            for (var i = 0; i < n; i++)
                for (var j = 0; j < n; j++) r[i, j] = CellValue.Of(inverse[i, j]);
            return r;
        });
        Scalar("MUNIT", 1, 1, (ev, a) =>
        {
            var n = ev.Int(a, 0);
            Args.Require(n > 0, CellError.Value);
            var r = ev.NewArray(n, n);
            for (var i = 0; i < n; i++)
                for (var j = 0; j < n; j++) r[i, j] = CellValue.Of(i == j ? 1 : 0);
            return r;
        });
    }

    /// <summary>
    /// The numbers GCD, LCM and MULTINOMIAL take: one after another, and everything has to be a number. Blank cells are zeros, except one that is all there is.
    /// </summary>
    private static List<double> EveryNumber(Evaluator ev, Operand[] a)
    {
        var list = new List<double>();
        foreach (var o in a)
        {
            if (o.IsMissing || a.Length > 1 && o.Ref is null or { IsSingleCell: true } && ev.Value(o).IsEmpty) continue;
            if (o.Ref is null && o.Value.Kind != ValueKind.Array) { list.Add(ev.Number(o.Value)); continue; }
            foreach (var v in a.Length == 1 ? ev.Cells(o) : ev.Table(o))
                if (v.Kind is ValueKind.Number or ValueKind.Empty) list.Add(v.Number);
                else throw new EvalError(v.IsError ? v.Error : CellError.Value);
        }
        return list;
    }

    private static double MathRound(Evaluator ev, Operand[] a, bool up)
    {
        double x = ev.Num(a, 0), s = Math.Abs(ev.Num(a, 1, 1)), mode = ev.Num(a, 2);
        if (x == 0 || s == 0) return 0;
        // With a mode, negative numbers go away from zero (CEILING) or towards it (FLOOR).
        var direction = up;
        if (x < 0 && mode != 0) direction = !up;
        return Multiple(x, s, direction);
    }

    private static string Roman(int n, int form)
    {
        string[] letters = ["M", "D", "C", "L", "X", "V", "I"];
        int[] values = [1000, 500, 100, 50, 10, 5, 1];
        var s = new System.Text.StringBuilder();
        for (var i = 0; i <= 3; i++)
        {
            var power = i * 2;
            var digit = n / values[power];
            if (digit % 5 == 4)
            {
                var index = digit == 4 ? power - 1 : power - 2;
                var step = 0;
                while (step < form && power < 6 && values[index] - values[power + 1] <= n)
                {
                    step++;
                    power++;
                }
                s.Append(letters[power]).Append(letters[index]);
                n -= values[index] - values[power];
            }
            else
            {
                if (digit > 4) s.Append(letters[power - 1]);
                s.Append(letters[power][0], digit % 5);
                n %= values[power];
            }
        }
        return s.ToString();
    }

    private static void Pairs(string name, Func<double, double, double> term) => Fn(name, 2, 2, "A", (ev, a) =>
    {
        var (x, y) = NumberPairs(ev, a[0], a[1]);
        if (x.Count == 0) return CellError.Div0;
        double s = 0;
        for (var i = 0; i < x.Count; i++) s += term(x[i], y[i]);
        return s;
    });

    /// <summary>Two equally sized ranges read side by side; a position counts only when both hold numbers.</summary>
    private static (List<double> X, List<double> Y) NumberPairs(Evaluator ev, in Operand a, in Operand b)
    {
        var x = ev.Cells(a);
        var y = ev.Cells(b);
        Args.Require(x.Length == y.Length, CellError.NA);
        List<double> xs = new(x.Length), ys = new(x.Length);
        var flatY = y.Cast<CellValue>().ToArray();
        var i = 0;
        foreach (var v in x)
        {
            var w = flatY[i++];
            if (v.IsError) throw new EvalError(v.Error);
            if (w.IsError) throw new EvalError(w.Error);
            if (v.Kind != ValueKind.Number || w.Kind != ValueKind.Number) continue;
            xs.Add(v.Number);
            ys.Add(w.Number);
        }
        return (xs, ys);
    }

    private static double[,] Matrix(Evaluator ev, in Operand o)
    {
        var t = ev.Table(o);
        var m = new double[t.GetLength(0), t.GetLength(1)];
        for (var i = 0; i < t.GetLength(0); i++)
            for (var j = 0; j < t.GetLength(1); j++)
            {
                Args.Require(t[i, j].Kind == ValueKind.Number, t[i, j].IsError ? t[i, j].Error : CellError.Value);
                m[i, j] = t[i, j].Number;
            }
        return m;
    }

    /// <summary>Gauss-Jordan; returns the determinant and, when given an identity matrix, turns it into the inverse.</summary>
    private static double Eliminate(double[,] m, double[,]? inverse)
    {
        var n = m.GetLength(0);
        double det = 1, scale = 0;
        foreach (var v in m) scale = Math.Max(scale, Math.Abs(v));
        for (var c = 0; c < n; c++)
        {
            var pivot = c;
            for (var r = c + 1; r < n; r++)
                if (Math.Abs(m[r, c]) > Math.Abs(m[pivot, c])) pivot = r;
            if (Math.Abs(m[pivot, c]) <= scale * 1e-15) return 0;
            if (pivot != c)
            {
                det = -det;
                for (var k = 0; k < n; k++)
                {
                    (m[c, k], m[pivot, k]) = (m[pivot, k], m[c, k]);
                    if (inverse is not null) (inverse[c, k], inverse[pivot, k]) = (inverse[pivot, k], inverse[c, k]);
                }
            }
            var p = m[c, c];
            det *= p;
            for (var k = 0; k < n; k++)
            {
                m[c, k] /= p;
                if (inverse is not null) inverse[c, k] /= p;
            }
            for (var r = 0; r < n; r++)
            {
                if (r == c || m[r, c] == 0) continue;
                var f = m[r, c];
                for (var k = 0; k < n; k++)
                {
                    m[r, k] -= f * m[c, k];
                    if (inverse is not null) inverse[r, k] -= f * inverse[c, k];
                }
            }
        }
        return det;
    }
}
