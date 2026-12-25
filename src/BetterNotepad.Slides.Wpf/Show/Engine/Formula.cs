using System.Globalization;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>What the names in a formula stand for. Places and sizes are shares of the slide: 1 = its whole width or height; places are those of the middle.</summary>
internal struct FormulaValues
{
    /// <summary>As laid out on the slide: #ppt_x, #ppt_y, #ppt_w, #ppt_h.</summary>
    public double BaseX, BaseY, BaseW, BaseH;
    /// <summary>As it was when the effect began: ppt_x, ppt_y, ppt_w, ppt_h, ppt_r.</summary>
    public double X, Y, W, H, R;
    /// <summary>$: the value between two keys.</summary>
    public double Value;
}

/// <summary>
/// The small language in which PowerPoint writes where things go: "1+#ppt_h/2", "#ppt_w*sin(2.5*pi*$)". Read once, computed for every
/// picture. What cannot be read is no formula (null), and the behavior with it is left out.
/// </summary>
internal sealed class Formula
{
    private delegate double Term(in FormulaValues v);

    private readonly Term _term;

    private Formula(Term term) => _term = term;

    public double Compute(in FormulaValues v) => _term(v) is var r && double.IsFinite(r) ? r : 0;

    public static Formula? Parse(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        var p = new Parser(text);
        return p.Sum() is { } t && p.AtEnd ? new Formula(t) : null;
    }

    private sealed class Parser(string s)
    {
        private int _at;

        public bool AtEnd
        {
            get
            {
                Skip();
                return _at == s.Length;
            }
        }

        private void Skip()
        {
            while (_at < s.Length && char.IsWhiteSpace(s[_at])) _at++;
        }

        private bool Take(char c)
        {
            Skip();
            if (_at >= s.Length || s[_at] != c) return false;
            _at++;
            return true;
        }

        public Term? Sum()
        {
            var a = Product();
            while (a is not null)
            {
                var left = a;
                if (Take('+')) a = Product() is { } b ? (in FormulaValues v) => left(v) + b(v) : null;
                else if (Take('-')) a = Product() is { } b ? (in FormulaValues v) => left(v) - b(v) : null;
                else break;
            }
            return a;
        }

        private Term? Product()
        {
            var a = Sign();
            while (a is not null)
            {
                var left = a;
                if (Take('*')) a = Sign() is { } b ? (in FormulaValues v) => left(v) * b(v) : null;
                else if (Take('/')) a = Sign() is { } b ? (in FormulaValues v) => left(v) / b(v) : null;
                else if (Take('%')) a = Sign() is { } b ? (in FormulaValues v) => left(v) % b(v) : null;
                else break;
            }
            return a;
        }

        private Term? Sign()
        {
            if (Take('-')) return Sign() is { } t ? (in FormulaValues v) => -t(v) : null;
            return Take('+') ? Sign() : Power();
        }

        private Term? Power()
        {
            if (Atom() is not { } a) return null;
            if (!Take('^')) return a;
            return Sign() is { } b ? (in FormulaValues v) => Math.Pow(a(v), b(v)) : null;
        }

        private Term? Atom()
        {
            if (Take('('))
            {
                var inner = Sum();
                return Take(')') ? inner : null;
            }
            if (Take('$')) return static (in FormulaValues v) => v.Value;
            if (_at >= s.Length) return null;
            var from = _at;
            if (char.IsDigit(s[_at]) || s[_at] == '.')
            {
                while (_at < s.Length && (char.IsDigit(s[_at]) || s[_at] == '.')) _at++;
                if (_at + 1 < s.Length && s[_at] is 'e' or 'E' && (char.IsDigit(s[_at + 1]) || (_at + 2 < s.Length && s[_at + 1] is '-' or '+' && char.IsDigit(s[_at + 2]))))
                {
                    _at += 2;
                    while (_at < s.Length && char.IsDigit(s[_at])) _at++;
                }
                if (!double.TryParse(s.AsSpan(from, _at - from), NumberStyles.Float, CultureInfo.InvariantCulture, out var n)) return null;
                return (in FormulaValues _) => n;
            }
            if (s[_at] == '#') _at++;
            while (_at < s.Length && (char.IsLetterOrDigit(s[_at]) || s[_at] is '_' or '.')) _at++;
            var name = s[from.._at].ToLowerInvariant();
            return Take('(') ? Call(name) : Name(name);
        }

        private static Term? Name(string name) => name switch
        {
            "#ppt_x" => static (in FormulaValues v) => v.BaseX, "#ppt_y" => static (in FormulaValues v) => v.BaseY, "#ppt_w" => static (in FormulaValues v) => v.BaseW, "#ppt_h" => static (in FormulaValues v) => v.BaseH,
            "ppt_x" => static (in FormulaValues v) => v.X, "ppt_y" => static (in FormulaValues v) => v.Y, "ppt_w" => static (in FormulaValues v) => v.W, "ppt_h" => static (in FormulaValues v) => v.H,
            "ppt_r" or "r" or "style.rotation" => static (in FormulaValues v) => v.R, "#ppt_r" => static (in FormulaValues _) => 0,
            "pi" => static (in FormulaValues _) => Math.PI, "e" => static (in FormulaValues _) => Math.E,
            _ => null,
        };

        private Term? Call(string name)
        {
            if (Sum() is not { } a) return null;
            Term? b = null;
            if (Take(',') && (b = Sum()) is null) return null;
            if (!Take(')')) return null;
            if (b is not null)
                return name switch
                {
                    "min" => (in FormulaValues v) => Math.Min(a(v), b(v)), "max" => (in FormulaValues v) => Math.Max(a(v), b(v)), "atan2" => (in FormulaValues v) => Math.Atan2(a(v), b(v)), "pow" => (in FormulaValues v) => Math.Pow(a(v), b(v)), _ => null,
                };
            return name switch
            {
                "abs" => (in FormulaValues v) => Math.Abs(a(v)), "sqrt" => (in FormulaValues v) => Math.Sqrt(a(v)), "sgn" or "sign" => (in FormulaValues v) => a(v) is var x && x > 0 ? 1 : x < 0 ? -1 : 0,
                "sin" => (in FormulaValues v) => Math.Sin(a(v)), "cos" => (in FormulaValues v) => Math.Cos(a(v)), "tan" => (in FormulaValues v) => Math.Tan(a(v)),
                "asin" => (in FormulaValues v) => Math.Asin(a(v)), "acos" => (in FormulaValues v) => Math.Acos(a(v)), "atan" => (in FormulaValues v) => Math.Atan(a(v)),
                "sinh" => (in FormulaValues v) => Math.Sinh(a(v)), "cosh" => (in FormulaValues v) => Math.Cosh(a(v)), "tanh" => (in FormulaValues v) => Math.Tanh(a(v)),
                "exp" => (in FormulaValues v) => Math.Exp(a(v)), "ln" => (in FormulaValues v) => Math.Log(a(v)), "log" => (in FormulaValues v) => Math.Log10(a(v)),
                "floor" => (in FormulaValues v) => Math.Floor(a(v)), "ceil" => (in FormulaValues v) => Math.Ceiling(a(v)), "rad" => (in FormulaValues v) => a(v) * Math.PI / 180, "deg" => (in FormulaValues v) => a(v) * 180 / Math.PI,
                // the same for every picture, so that nothing trembles
                "rand" => (in FormulaValues v) => a(v) / 2,
                _ => null,
            };
        }
    }
}
