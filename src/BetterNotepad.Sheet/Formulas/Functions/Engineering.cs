using System.Globalization;
using System.Numerics;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Units of CONVERT: name → (quantity, size in the quantity's base unit, which prefixes it takes).</summary>
internal static class Units
{
    private enum Prefixes { None, Metric, Binary }

    private static readonly Dictionary<string, (string Kind, double Size, Prefixes Prefixes, int Power)> Table = Build();

    private static Dictionary<string, (string, double, Prefixes, int)> Build()
    {
        var t = new Dictionary<string, (string, double, Prefixes, int)>(StringComparer.Ordinal);
        void Add(string kind, double size, Prefixes p, int power, params string[] names)
        {
            foreach (var n in names) t[n] = (kind, size, p, power);
        }
        const Prefixes m = Prefixes.Metric, n = Prefixes.None;
        Add("mass", 1, m, 1, "g");
        Add("mass", 14593.90294, n, 1, "sg");
        Add("mass", 453.59237, n, 1, "lbm");
        Add("mass", 1 / 6.022141794216764e23, m, 1, "u");
        Add("mass", 28.349523125, n, 1, "ozm");
        Add("mass", 0.06479891, n, 1, "grain");
        Add("mass", 45359.237, n, 1, "cwt", "shweight");
        Add("mass", 50802.34544, n, 1, "uk_cwt", "lcwt", "hweight");
        Add("mass", 6350.29318, n, 1, "stone");
        Add("mass", 907184.74, n, 1, "ton");
        Add("mass", 1016046.9088, n, 1, "uk_ton", "LTON", "brton");
        Add("length", 1, m, 1, "m");
        Add("length", 1609.344, n, 1, "mi");
        Add("length", 1852, n, 1, "Nmi");
        Add("length", 0.0254, n, 1, "in");
        Add("length", 0.3048, n, 1, "ft");
        Add("length", 0.9144, n, 1, "yd");
        Add("length", 1e-10, m, 1, "ang");
        Add("length", 1.143, n, 1, "ell");
        Add("length", 9460730472580800, m, 1, "ly");
        Add("length", 3.08567758128155e16, m, 1, "parsec", "pc");
        Add("length", 0.0254 / 72, n, 1, "Picapt", "Pica");
        Add("length", 0.0254 / 6, n, 1, "pica");
        Add("length", 1609.3472186944373, n, 1, "survey_mi");
        Add("time", 31557600, n, 1, "yr");
        Add("time", 86400, n, 1, "day", "d");
        Add("time", 3600, n, 1, "hr");
        Add("time", 60, n, 1, "mn", "min");
        Add("time", 1, m, 1, "sec", "s");
        Add("pressure", 1, m, 1, "Pa", "p");
        Add("pressure", 101325, m, 1, "atm", "at");
        Add("pressure", 133.322, m, 1, "mmHg");
        Add("pressure", 6894.757293168, n, 1, "psi");
        Add("pressure", 133.3223684210526, n, 1, "Torr");
        Add("force", 1, m, 1, "N");
        Add("force", 1e-5, m, 1, "dyn", "dy");
        Add("force", 4.4482216152605, n, 1, "lbf");
        Add("force", 0.00980665, m, 1, "pond");
        Add("energy", 1, m, 1, "J");
        Add("energy", 1e-7, m, 1, "e");
        Add("energy", 4.184, m, 1, "c");
        Add("energy", 4.1868, m, 1, "cal");
        Add("energy", 1.602176487e-19, m, 1, "eV", "ev");
        Add("energy", 2684519.537696173, n, 1, "HPh", "hh");
        Add("energy", 3600, m, 1, "Wh", "wh");
        Add("energy", 1.3558179483314, n, 1, "flb");
        Add("energy", 1055.05585262, n, 1, "BTU", "btu");
        Add("power", 745.69987158227, n, 1, "HP", "h");
        Add("power", 735.49875, n, 1, "PS");
        Add("power", 1, m, 1, "W", "w");
        Add("magnetism", 1, m, 1, "T");
        Add("magnetism", 1e-4, m, 1, "ga");
        Add("volume", 4.92892159375e-6, n, 1, "tsp");
        Add("volume", 5e-6, n, 1, "tspm");
        Add("volume", 14.78676478125e-6, n, 1, "tbs");
        Add("volume", 29.5735295625e-6, n, 1, "oz");
        Add("volume", 236.5882365e-6, n, 1, "cup");
        Add("volume", 473.176473e-6, n, 1, "pt", "us_pt");
        Add("volume", 568.26125e-6, n, 1, "uk_pt");
        Add("volume", 946.352946e-6, n, 1, "qt");
        Add("volume", 1136.5225e-6, n, 1, "uk_qt");
        Add("volume", 3.785411784e-3, n, 1, "gal");
        Add("volume", 4.54609e-3, n, 1, "uk_gal");
        Add("volume", 1e-3, m, 1, "l", "L", "lt");
        Add("volume", 1, m, 3, "m3", "m^3");
        Add("volume", 0.158987294928, n, 1, "barrel");
        Add("volume", 0.03523907016688, n, 1, "bushel");
        Add("volume", 0.028316846592, n, 1, "ft3", "ft^3");
        Add("volume", 0.000016387064, n, 1, "in3", "in^3");
        Add("volume", 4168181825.440579584, n, 1, "mi3", "mi^3");
        Add("volume", 0.764554857984, n, 1, "yd3", "yd^3");
        Add("volume", 1.13267386368, n, 1, "MTON");
        Add("volume", 1e-30, m, 3, "ang3", "ang^3");
        Add("volume", Math.Pow(9460730472580800, 3), n, 1, "ly3", "ly^3");
        Add("volume", 6352182208, n, 1, "Nmi3", "Nmi^3");
        Add("volume", Math.Pow(0.0254 / 72, 3), n, 1, "Picapt3", "Picapt^3", "Pica3", "Pica^3");
        Add("area", Math.Pow(9460730472580800, 2), n, 1, "ly2", "ly^2");
        Add("area", 3429904, n, 1, "Nmi2", "Nmi^2");
        Add("area", Math.Pow(0.0254 / 72, 2), n, 1, "Picapt2", "Picapt^2", "Pica2", "Pica^2");
        Add("volume", 2.8316846592, n, 1, "GRT", "regton");
        Add("area", 1, m, 2, "m2", "m^2");
        Add("area", 100, m, 1, "ar");
        Add("area", 10000, n, 1, "ha");
        Add("area", 4046.8564224, n, 1, "uk_acre");
        Add("area", 4046.87260987425, n, 1, "us_acre");
        Add("area", 0.09290304, n, 1, "ft2", "ft^2");
        Add("area", 0.00064516, n, 1, "in2", "in^2");
        Add("area", 2589988.110336, n, 1, "mi2", "mi^2");
        Add("area", 0.83612736, n, 1, "yd2", "yd^2");
        Add("area", 2500, n, 1, "Morgen");
        Add("area", 1e-20, m, 2, "ang2", "ang^2");
        Add("information", 1, Prefixes.Binary, 1, "bit");
        Add("information", 8, Prefixes.Binary, 1, "byte");
        Add("speed", 0.44704, n, 1, "mph");
        Add("speed", 1852.0 / 3600, n, 1, "kn");
        Add("speed", 1.0 / 3600, m, 1, "m/h", "m/hr");
        Add("speed", 1, m, 1, "m/s", "m/sec");
        Add("speed", 1.0 / 3600 * 1853.184, n, 1, "admkn");
        return t;
    }

    private static readonly (string Name, double Factor)[] Metric =
    [
        ("da", 1e1), ("Y", 1e24), ("Z", 1e21), ("E", 1e18), ("P", 1e15), ("T", 1e12), ("G", 1e9), ("M", 1e6), ("k", 1e3), ("h", 1e2), ("e", 1e1),
        ("d", 1e-1), ("c", 1e-2), ("m", 1e-3), ("u", 1e-6), ("n", 1e-9), ("p", 1e-12), ("f", 1e-15), ("a", 1e-18), ("z", 1e-21), ("y", 1e-24),
    ];

    private static readonly (string Name, double Factor)[] Binary =
        [("ki", 1024), ("Mi", 1048576), ("Gi", 1073741824), ("Ti", 1099511627776), ("Pi", 1125899906842624), ("Ei", 1152921504606846976), ("Zi", 1180591620717411303424.0), ("Yi", 1208925819614629174706176.0)];

    private static (string Kind, double Size)? Find(string unit)
    {
        if (Table.TryGetValue(unit, out var u)) return (u.Kind, u.Size);
        foreach (var (prefixes, list) in new[] { (Prefixes.Binary, Binary), (Prefixes.Metric, Metric) })
            foreach (var (name, factor) in list)
                if (unit.StartsWith(name, StringComparison.Ordinal) && Table.TryGetValue(unit[name.Length..], out u)
                    && (u.Prefixes == prefixes || prefixes == Prefixes.Metric && u.Prefixes == Prefixes.Binary))
                    return (u.Kind, u.Size * Math.Pow(factor, u.Power));
        return null;
    }

    public static double? Convert(double value, string from, string to)
    {
        if (Temperature(from) is { } a && Temperature(to) is { } b)
        {
            // Kelvin takes prefixes as well.
            value *= Prefix(from);
            var kelvin = a switch { 'C' => value + 273.15, 'F' => (value - 32) * 5 / 9 + 273.15, 'R' => value * 5 / 9, 'r' => value * 1.25 + 273.15, _ => value };
            return 1 / Prefix(to) * (b switch { 'C' => kelvin - 273.15, 'F' => (kelvin - 273.15) * 9 / 5 + 32, 'R' => kelvin * 9 / 5, 'r' => (kelvin - 273.15) * 0.8, _ => kelvin });
        }
        return Find(from) is { } x && Find(to) is { } y && x.Kind == y.Kind ? value * x.Size / y.Size : null;

        static char? Temperature(string u) => u switch { "C" or "cel" => 'C', "F" or "fah" => 'F', "K" or "kel" => 'K', "Rank" => 'R', "Reau" => 'r', _ => u.Length > 1 && u[^1] == 'K' && Array.Exists(Metric, m => m.Name == u[..^1]) ? 'K' : null };

        static double Prefix(string u) => u.Length > 1 && u[^1] == 'K' && Array.Find(Metric, m => m.Name == u[..^1]) is { Name: not null } m ? m.Factor : 1;
    }
}

internal static partial class FunctionLibrary
{
    // ---- number bases: ten digits, two's complement ----

    private static long FromBase(Evaluator ev, Operand[] a, int radix)
    {
        var v = a[0].Value;
        Args.Require(v.Kind != ValueKind.Bool, CellError.Value);
        var s = ev.Text(v).Trim().ToUpperInvariant();
        Need(s.Length <= 10);
        long n = 0;
        foreach (var c in s)
        {
            var d = char.IsAsciiDigit(c) ? c - '0' : char.IsAsciiLetterUpper(c) ? c - 'A' + 10 : 99;
            Need(d < radix);
            n = n * radix + d;
        }
        var full = (long)Math.Pow(radix, 10);
        return s.Length == 10 && n >= full / 2 ? n - full : n;
    }

    private static Operand ToBase(Evaluator ev, long n, int radix, Operand[] a, int placesAt)
    {
        var half = (long)Math.Pow(radix, 10) / 2;
        var limit = radix == 2 ? 512 : half;
        Need(n >= -limit && n < limit);
        var s = "";
        var rest = n < 0 ? n + half * 2 : n;
        do { s = "0123456789ABCDEF"[(int)(rest % radix)] + s; rest /= radix; }
        while (rest > 0);
        if (!a.Has(placesAt)) return s;
        // Negative numbers always take ten places, but the wish is checked all the same.
        var places = ev.Int(a, placesAt);
        Need(places is > 0 and <= 10 && (n < 0 || places >= s.Length));
        return n < 0 ? s : s.PadLeft(places, '0');
    }

    private static void Bases(string name, int from, int to) => Scalar(name, 1, to == 10 ? 1 : 2, (ev, a) =>
    {
        var n = from == 10 ? (long)Math.Truncate(Bounded(ev.Number(a[0].Value))) : FromBase(ev, a, from);
        return to == 10 ? n : ToBase(ev, n, to, a, 1);

        static double Bounded(double x) => Math.Abs(x) < 1e15 ? x : throw new EvalError(CellError.Num);
    });

    private static void Bits(string name, Func<long, long, long> op) => Scalar(name, 2, 2, (ev, a) =>
    {
        double x = ev.Num(a, 0), y = ev.Num(a, 1);
        Need(x >= 0 && y >= 0 && x < 281474976710656 && y < 281474976710656 && x == Math.Floor(x) && y == Math.Floor(y));
        return op((long)x, (long)y);
    });

    private static void Shifts(string name, int direction) => Scalar(name, 2, 2, (ev, a) =>
    {
        double x = ev.Num(a, 0), by = Math.Truncate(ev.Num(a, 1)) * direction;
        Need(x >= 0 && x < 281474976710656 && x == Math.Floor(x));
        if (x == 0) return 0.0;
        Need(Math.Abs(by) <= 53);
        var r = by >= 0 ? x * Math.Pow(2, by) : Math.Floor(x / Math.Pow(2, -by));
        Need(r < 281474976710656);
        return r;
    });

    // ---- complex numbers written as text ----

    private static (Complex Value, char Unit) ParseComplex(Evaluator ev, in CellValue v)
    {
        if (v.Kind is ValueKind.Number or ValueKind.Empty) return (v.Number, 'i');
        Args.Require(v.Kind != ValueKind.Bool, CellError.Value);
        var s = ev.Text(v);
        Need(s.Length > 0);
        var unit = s[^1];
        if (unit is not ('i' or 'j')) return (Part(ev, s), 'i');
        s = s[..^1];
        // The sign that starts the imaginary part: not the first one and not part of an exponent.
        var split = -1;
        for (var i = s.Length - 1; i > 0; i--)
            if (s[i] is '+' or '-' && s[i - 1] is not ('e' or 'E')) { split = i; break; }
        var real = split < 0 ? 0 : Part(ev, s[..split]);
        var rest = split < 0 ? s : s[split..];
        var imaginary = rest is "" or "+" ? 1 : rest == "-" ? -1 : Part(ev, rest);
        return (new Complex(real, imaginary), unit);

        // Each part is read like any text that is a number.
        static double Part(Evaluator ev, string t) => ev.TryNumber(t, out var d) ? d : throw new EvalError(CellError.Num);
    }

    private static string WriteComplex(Evaluator ev, Complex c, char unit)
    {
        double re = Values.Round15(c.Real), im = Values.Round15(c.Imaginary);
        Need(double.IsFinite(re) && double.IsFinite(im));
        if (im == 0) return Values.NumberText(re, ev.Options.DecimalSeparator, 21);
        var imaginary = im == 1 ? "" : im == -1 ? "-" : Values.NumberText(im, ev.Options.DecimalSeparator, 21);
        if (re == 0) return imaginary + unit;
        return Values.NumberText(re, ev.Options.DecimalSeparator, 21) + (im > 0 ? "+" : "") + imaginary + unit;
    }

    private static Complex Quotient(double real, double imaginary, double by) => new(real / by, imaginary / by);

    private static Complex Polar(double size, double angle) => new(size * Trigonometry.Cos(angle), size * Trigonometry.Sin(angle));

    private static void Imaginary(string name, Func<Complex, Complex> f) => Scalar(name, 1, 1, (ev, a) =>
    {
        var (z, unit) = ParseComplex(ev, a[0].Value);
        return WriteComplex(ev, f(z), unit);
    });

    private static void ImaginaryMany(string name, Func<Complex, Complex, Complex> op) => Fn(name, 1, Many, "R", (ev, a) =>
    {
        Complex? total = null;
        var unit = 'i';
        char? written = null;
        foreach (var o in a)
        {
            if (o.IsMissing) continue;
            // A blank cell given by itself is a 0; inside a range it does not count.
            if (o.Ref is { IsSingleCell: true } && ev.Single(o).IsEmpty) { total = total is { } t ? op(t, 0) : 0; continue; }
            ev.Each(o, v =>
            {
                if (v.IsError) throw new EvalError(v.Error);
                var (z, u) = ParseComplex(ev, v);
                // Two different units cannot meet.
                if (v.Kind == ValueKind.Text && v.Text.Length > 0 && v.Text[^1] is 'i' or 'j')
                {
                    Args.Require(written is null || written == u, CellError.Value);
                    written = unit = u;
                }
                total = total is { } t ? op(t, z) : z;
            });
        }
        return WriteComplex(ev, total ?? 0, unit);
    });

    static partial void RegisterEngineering()
    {
        Bases("BIN2DEC", 2, 10);
        Bases("BIN2HEX", 2, 16);
        Bases("BIN2OCT", 2, 8);
        Bases("DEC2BIN", 10, 2);
        Bases("DEC2HEX", 10, 16);
        Bases("DEC2OCT", 10, 8);
        Bases("HEX2BIN", 16, 2);
        Bases("HEX2DEC", 16, 10);
        Bases("HEX2OCT", 16, 8);
        Bases("OCT2BIN", 8, 2);
        Bases("OCT2DEC", 8, 10);
        Bases("OCT2HEX", 8, 16);
        Bits("BITAND", (x, y) => x & y);
        Bits("BITOR", (x, y) => x | y);
        Bits("BITXOR", (x, y) => x ^ y);
        Shifts("BITLSHIFT", 1);
        Shifts("BITRSHIFT", -1);
        Scalar("DELTA", 1, 2, (ev, a) => ev.Num(a, 0) == ev.Num(a, 1) ? 1 : 0);
        Scalar("GESTEP", 1, 2, (ev, a) => ev.Num(a, 0) >= ev.Num(a, 1) ? 1 : 0);
        Scalar("ERF", 1, 2, (ev, a) => a.Has(1) ? Special.Erf(ev.Num(a, 1)) - Special.Erf(ev.Num(a, 0)) : Special.Erf(ev.Num(a, 0)));
        Math1("ERF.PRECISE", Special.Erf);
        Math1("ERFC", Special.Erfc);
        Alias("ERFC.PRECISE", "ERFC");
        Scalar("CONVERT", 3, 3, (ev, a) => Units.Convert(ev.Num(a, 0), ev.Str(a, 1), ev.Str(a, 2)) is { } r ? r : CellError.NA);

        foreach (var kind in "IJKY")
        {
            var k = kind;
            Scalar("BESSEL" + k, 2, 2, (ev, a) =>
            {
                double x = ev.Num(a, 0), order = Math.Floor(ev.Num(a, 1));
                Need(order >= 0);
                if (k == 'K' && x > 750) return 0.0;
                Need(order <= 100 && Math.Abs(x) <= 1000 && (k is 'I' or 'J' || x > 0));
                return Checked(k switch { 'J' => Bessel.J(x, (int)order), 'I' => Bessel.I(x, (int)order), 'K' => Bessel.K(x, (int)order), _ => Bessel.Y(x, (int)order) });
            });
        }

        Scalar("COMPLEX", 2, 3, (ev, a) =>
        {
            var suffix = a.Has(2) && ev.Str(a, 2) is { Length: > 0 } given ? given : "i";
            Args.Require(suffix is "i" or "j", CellError.Value);
            return WriteComplex(ev, new Complex(ev.Num(a, 0), ev.Num(a, 1)), suffix[0]);
        });
        Scalar("IMREAL", 1, 1, (ev, a) => ParseComplex(ev, a[0].Value).Value.Real);
        Scalar("IMAGINARY", 1, 1, (ev, a) => ParseComplex(ev, a[0].Value).Value.Imaginary);
        Scalar("IMABS", 1, 1, (ev, a) => Complex.Abs(ParseComplex(ev, a[0].Value).Value));
        Scalar("IMARGUMENT", 1, 1, (ev, a) =>
        {
            var z = ParseComplex(ev, a[0].Value).Value;
            return z == Complex.Zero ? CellError.Div0 : z.Phase;
        });
        Imaginary("IMCONJUGATE", Complex.Conjugate);
        Imaginary("IMSQRT", z => z == 0 ? 0 : Polar(Math.Sqrt(z.Magnitude), z.Phase / 2));
        Imaginary("IMEXP", z => Polar(Math.Exp(z.Real), z.Imaginary));
        Imaginary("IMLN", z => { Need(z != 0); return Complex.Log(z); });
        Imaginary("IMLOG10", z => { Need(z != 0); return Complex.Log(z) / Math.Log(10); });
        Imaginary("IMLOG2", z => { Need(z != 0); return Complex.Log(z) / Math.Log(2); });
        Imaginary("IMSIN", z => new(Trigonometry.Sin(z.Real) * Math.Cosh(z.Imaginary), Trigonometry.Cos(z.Real) * Math.Sinh(z.Imaginary)));
        Imaginary("IMCOS", z => new(Trigonometry.Cos(z.Real) * Math.Cosh(z.Imaginary), -Trigonometry.Sin(z.Real) * Math.Sinh(z.Imaginary)));
        Imaginary("IMTAN", z => Quotient(Trigonometry.Sin(2 * z.Real), Math.Sinh(2 * z.Imaginary), Trigonometry.Cos(2 * z.Real) + Math.Cosh(2 * z.Imaginary)));
        Imaginary("IMSINH", z => new(Math.Sinh(z.Real) * Trigonometry.Cos(z.Imaginary), Math.Cosh(z.Real) * Trigonometry.Sin(z.Imaginary)));
        Imaginary("IMCOSH", z => new(Math.Cosh(z.Real) * Trigonometry.Cos(z.Imaginary), Math.Sinh(z.Real) * Trigonometry.Sin(z.Imaginary)));
        Imaginary("IMSEC", z => Quotient(2 * Trigonometry.Cos(z.Real) * Math.Cosh(z.Imaginary), 2 * Trigonometry.Sin(z.Real) * Math.Sinh(z.Imaginary), Math.Cosh(2 * z.Imaginary) + Trigonometry.Cos(2 * z.Real)));
        Imaginary("IMCSC", z => { Need(z != 0); return Quotient(2 * Trigonometry.Sin(z.Real) * Math.Cosh(z.Imaginary), -2 * Trigonometry.Cos(z.Real) * Math.Sinh(z.Imaginary), Math.Cosh(2 * z.Imaginary) - Trigonometry.Cos(2 * z.Real)); });
        Imaginary("IMCOT", z => { Need(z != 0); return Quotient(Trigonometry.Sin(2 * z.Real), -Math.Sinh(2 * z.Imaginary), Math.Cosh(2 * z.Imaginary) - Trigonometry.Cos(2 * z.Real)); });
        Imaginary("IMSECH", z => Quotient(2 * Math.Cosh(z.Real) * Trigonometry.Cos(z.Imaginary), -2 * Math.Sinh(z.Real) * Trigonometry.Sin(z.Imaginary), Math.Cosh(2 * z.Real) + Trigonometry.Cos(2 * z.Imaginary)));
        Imaginary("IMCSCH", z => { Need(z != 0); return Quotient(2 * Math.Sinh(z.Real) * Trigonometry.Cos(z.Imaginary), -2 * Math.Cosh(z.Real) * Trigonometry.Sin(z.Imaginary), Math.Cosh(2 * z.Real) - Trigonometry.Cos(2 * z.Imaginary)); });
        Scalar("IMPOWER", 2, 2, (ev, a) =>
        {
            var (z, unit) = ParseComplex(ev, a[0].Value);
            var n = ev.Num(a, 1);
            if (z == 0)
            {
                Need(n > 0);
                return "0";
            }
            return WriteComplex(ev, Polar(Math.Pow(z.Magnitude, n), z.Phase * n), unit);
        });
        Scalar("IMDIV", 2, 2, (ev, a) =>
        {
            var (x, unit) = ParseComplex(ev, a[0].Value);
            var y = ParseComplex(ev, a[1].Value).Value;
            Need(y != 0);
            // "i" and "j" do not mix here.
            Need(!(x.Imaginary != 0 && y.Imaginary != 0 && unit != ParseComplex(ev, a[1].Value).Unit));
            return WriteComplex(ev, x / y, unit);
        });
        Scalar("IMSUB", 2, 2, (ev, a) =>
        {
            var (x, unit) = ParseComplex(ev, a[0].Value);
            return WriteComplex(ev, x - ParseComplex(ev, a[1].Value).Value, unit);
        });
        ImaginaryMany("IMSUM", (x, y) => x + y);
        ImaginaryMany("IMPRODUCT", (x, y) => x * y);
    }
}
