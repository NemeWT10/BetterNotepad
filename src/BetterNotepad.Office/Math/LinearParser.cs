using System.Collections.Immutable;
using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>
/// Builds equations up from Word's linear format (UnicodeMath): a/b, x^2, √(x+1), ∑_(i=0)^n x_i, ■(a&amp;b@c&amp;d), and from LaTeX
/// commands standing in it. Works on rows, so parts that are built already take part as they are. What cannot be built stays
/// the text it is.
/// </summary>
public sealed class LinearParser
{
    private readonly MathTokens _t;
    private readonly bool _allowEmpty;
    private int _depth;

    private LinearParser(MathTokens tokens, bool allowEmpty)
    {
        _t = tokens;
        _allowEmpty = allowEmpty;
    }

    /// <summary>Something was built that was not there before.</summary>
    public bool Built { get; private set; }

    /// <summary>The last thing built ends with an empty slot that is to be filled next (the operand of a sum, the argument of sin).</summary>
    public bool EndsOpen { get; private set; }

    public static MathRow Parse(string text) => Parse(MathRow.Of(text), MathTextProps.Default, false, out _);

    /// <param name="row">Text and built parts.</param>
    /// <param name="props">Text properties for what is made new.</param>
    /// <param name="allowEmpty">A root or operator without an operand gets an empty slot (the user asked for it with a space).</param>
    /// <param name="parser">Tells whether anything was built.</param>
    public static MathRow Parse(MathRow row, MathTextProps props, bool allowEmpty, out LinearParser parser)
    {
        parser = new LinearParser(new MathTokens(row, props), allowEmpty);
        var list = new NodeList();
        while (!parser._t.AtEnd) parser.Expression(list, Stop.None);
        return parser.Built ? list.ToRow() : row;
    }

    [Flags]
    private enum Stop { None = 0, Close = 1, Cells = 2, Bar = 4, DoubleBar = 8, Brace = 16 }

    private bool IsStop(Stop stop)
    {
        if (_t.AtEnd) return true;
        var t = _t.Current;
        if (t.Node is not null || t.Style.Literal) return false;
        var c = t.CodePoint;
        if ((stop & Stop.Close) != 0 && (c == '│' || c < 0x10000 && MathSymbols.IsClosing((char)c))) return true;
        if ((stop & Stop.Cells) != 0 && c is '&' or '@') return true;
        if ((stop & Stop.Brace) != 0 && c == '}') return true;
        return (stop & Stop.Bar) != 0 && c == '|' || (stop & Stop.DoubleBar) != 0 && c == '‖';
    }

    private T Make<T>(T s) where T : MathStructure
    {
        Built = true;
        return _t.New(s);
    }

    // ───────────── expressions ─────────────

    private void Expression(NodeList to, Stop stop)
    {
        while (!_t.AtEnd && !IsStop(stop))
        {
            var t = _t.Current;
            if (t.Is(' ') && to.Last is MathStructure && _justBuilt)
            {
                // the space that ended an operand was only typed for that
                _t.Position++;
                _justBuilt = false;
                continue;
            }
            _justBuilt = false;
            var before = _t.Position;
            Fraction(to, stop);
            if (_t.Position == before && !_t.AtEnd)
            {
                to.Add(_t.Current.Node ?? _t.Text(_t.Current));
                _t.Position++;
            }
        }
    }

    private bool _justBuilt;

    private static FractionKind? FractionOperator(MathToken t) => t.Node is not null || t.Style.Literal ? null : t.CodePoint switch
    {
        '/' or '⊘' => FractionKind.Bar, '¦' or '⒞' => FractionKind.NoBar, '⁄' => FractionKind.Skewed, '∕' => FractionKind.Linear, _ => null,
    };

    private void Fraction(NodeList to, Stop stop)
    {
        var left = Operand(stop, false, false);
        if (left.Count == 0) return;
        while (!_t.AtEnd && FractionOperator(_t.Current) is { } kind)
        {
            var choose = _t.Current.CodePoint == '⒞';
            var save = _t.Position++;
            if (_t.At(' ')) _t.Position++; // "a \over b"
            var right = Operand(stop, false, false);
            if (right.Count == 0)
            {
                _t.Position = save;
                break;
            }
            MathStructure f = Make(new MathFraction(Unwrap(left), Unwrap(right), kind));
            if (choose) f = Make(new MathDelimiter("(", ")", new MathRow(f)));
            left = [f];
            _justBuilt = true;
        }
        to.Add(left);
    }

    /// <summary>Brackets that only held an operand together are dropped: (a+b)/c.</summary>
    private static MathRow Unwrap(List<MathNode> nodes) =>
        nodes is [MathDelimiter { Slots.Length: 1 } d] && (d.Begin == "(" && d.End == ")" || d.Begin.Length == 0 && d.End.Length == 0) ? d.Slots[0] : NodeList.Row(nodes);

    /// <summary>Everything up to the next operator, space or bracket that closes.</summary>
    private List<MathNode> Operand(Stop stop, bool noSub, bool noSup)
    {
        var list = new List<MathNode>();
        if (++_depth > 100)
        {
            _depth--;
            return list;
        }
        while (!IsStop(stop))
        {
            var f = Factor(stop, noSub, noSup);
            if (f is null) break;
            list.AddRange(f);
            if (_operandEnded)
            {
                _operandEnded = false;
                break;
            }
        }
        _depth--;
        return list;
    }

    /// <summary>A function or operator took its operand and the space after it.</summary>
    private bool _operandEnded;

    // ───────────── scripts ─────────────

    private List<MathNode>? Factor(Stop stop, bool noSub, bool noSup)
    {
        var b = Atom(stop);
        if (b is null) return null;
        while (!_t.AtEnd && _t.Current is { Node: null } t)
        {
            var c = t.CodePoint;
            if (MathLetters.IsCombining(c) && !t.Style.Literal)
            {
                _t.Position++;
                b = [Make(new MathAccent(char.ConvertFromUtf32(c), Unwrap(b)))];
                _justBuilt = true;
                continue;
            }
            if ((t.Is('┬') || t.Is('┴')) && _script == 0)
            {
                var save = _t.Position++;
                _script++;
                var limit = Operand(stop, true, true);
                _script--;
                if (limit.Count == 0)
                {
                    _t.Position = save;
                    break;
                }
                b = [Make(new MathLimit(Unwrap(b), Unwrap(limit), c == '┴'))];
                _justBuilt = true;
                continue;
            }
            if (t.Is('\u2061') && _script == 0)
            {
                // the name was built already: 〖sin〗^2⁡x
                _t.Position++;
                b = [Make(new MathFunction(Unwrap(b), Unhide(Operand(stop, false, false))))];
                _operandEnded = _justBuilt = true;
                break;
            }
            if (IsPrime(t) || t.Is('^') && !noSup || t.Is('_') && !noSub)
            {
                if (Scripts(b, stop, noSub, noSup) is not { } s) break;
                b = [s];
                _justBuilt = true;
                continue;
            }
            break;
        }
        return b;
    }

    /// <summary>Inside the operand of a script: what applies a function belongs to the text around it.</summary>
    private int _script;

    private static bool IsPrime(MathToken t) => t.Node is null && !t.Style.Literal && t.CodePoint is '′' or '″' or '‴' or '⁗' or '\'';

    private MathNode? Scripts(List<MathNode> b, Stop stop, bool noSub, bool noSup)
    {
        MathRow? sub = null, sup = null;
        List<MathNode>? primes = null;
        while (!_t.AtEnd)
        {
            var t = _t.Current;
            if (IsPrime(t) && sup is null)
            {
                (primes ??= []).Add(_t.Text(t.CodePoint == '\'' ? "′" : char.ConvertFromUtf32(t.CodePoint), t.Style));
                _t.Position++;
                continue;
            }
            var isSub = t.Is('_');
            if (isSub ? noSub || sub is not null : !t.Is('^') || noSup || sup is not null) break;
            var save = _t.Position++;
            var s = ScriptOperand(stop, isSub, isSub ? sup is not null : sub is not null);
            if (s is null)
            {
                _t.Position = save;
                break;
            }
            if (isSub) sub = s;
            else sup = s;
        }
        if (primes is not null) sup = NodeList.Row([.. primes, .. sup?.Items ?? []]);
        if (sub is null && sup is null) return null;
        // over a brace, "^" and "_" are its text
        if (b is [MathGroupCharacter g])
        {
            MathStructure r = g;
            if (sub is not null) r = Make(new MathLimit(new MathRow(r), sub, false));
            if (sup is not null) r = Make(new MathLimit(new MathRow(r), sup, true));
            return r;
        }
        var @base = NodeList.Row(b);
        // a bracket pair without brackets was only there to hold the base together
        if (b is [MathDelimiter { Begin: "", End: "", Slots.Length: 1 } d]) @base = d.Slots[0];
        return sub is null ? Make(MathScript.Sup(@base, sup!)) : sup is null ? Make(MathScript.Sub(@base, sub)) : Make(MathScript.SubSup(@base, sub, sup));
    }

    /// <summary>What follows "^" or "_": an operand, one with a sign in front, a single sign, or a LaTeX group.</summary>
    private MathRow? ScriptOperand(Stop stop, bool isSub, bool otherDone)
    {
        if (_t.At('{')) return LatexGroup();
        if (_t.AtEnd || IsStop(stop)) return null;
        var t = _t.Current;
        List<MathNode> sign = [];
        if (t.Node is null && !t.Style.Literal && MathSymbols.ClassOf(t.CodePoint) is MathClass.Binary or MathClass.Relation)
        {
            sign.Add(_t.Text(t));
            _t.Position++;
            if (t.CodePoint is not ('+' or '-' or '−' or '±' or '∓')) return NodeList.Row(sign);
        }
        _script++;
        var o = Operand(stop, !isSub && !otherDone, isSub && !otherDone);
        _script--;
        if (o.Count == 0)
        {
            // "x^-" is still being typed, "x^+ " is not
            return sign.Count > 0 && (_allowEmpty || !_t.AtEnd) ? NodeList.Row(sign) : null;
        }
        if (sign.Count == 0) return Unwrap(o);
        return NodeList.Row([.. sign, .. o]);
    }

    private MathRow? LatexGroup()
    {
        var latex = new LatexParser(_t);
        var row = latex.Group();
        if (row is not null) Built = true;
        return row;
    }

    // ───────────── atoms ─────────────

    private List<MathNode>? Atom(Stop stop)
    {
        var t = _t.Current;
        if (t.Node is { } node)
        {
            _t.Position++;
            return [node];
        }
        if (t.Style.Literal)
        {
            _t.Position++;
            return [_t.Text(t)];
        }
        var c = t.CodePoint;
        switch (c)
        {
            case '\\': return Command(stop);
            case '"': return Quoted();
            case '|' or '‖': return Bracket(stop);
            case '√' or '∛' or '∜': return Root(stop);
            case '■' or '⒨' or 'ⓢ' or 'Ⓢ' or '⒱' or '⒩': return Matrix();
            case '█' or 'Ⓒ': return Array();
            case '¯' or '▁' or '▭' or '□' or '⟡' or '⬄' or '⇳' or '⬍' or '⬆' or '⬇' or '⬌' or '⏞' or '⏟' or '⏜' or '⏝' or '⏠' or '⏡' or '⎴' or '⎵': return Prefix(stop);
        }
        if (c < 0x10000 && MathSymbols.Closing((char)c) != '\0') return Bracket(stop);
        if (MathSymbols.IsNary(c)) return Nary(stop);
        if (c < 128 && char.IsAsciiLetter((char)c)) return Letters(stop);
        if (c < 128 && char.IsAsciiDigit((char)c))
        {
            var from = _t.Position;
            var sb = new StringBuilder();
            while (_t.Current is { Node: null } d && !d.Style.Literal && d.Style == t.Style
                && (IsDigit(d) || d.CodePoint is '.' or ',' && _t.Position > from && IsDigit(_t[_t.Position + 1]) && IsDigit(_t[_t.Position - 1])))
            {
                sb.Append((char)d.CodePoint);
                _t.Position++;
            }
            return [_t.Text(sb.ToString(), t.Style)];
        }
        if (!MathSymbols.IsOperand(c) || MathLetters.IsCombining(c)) return null;
        _t.Position++;
        return [_t.Text(t)];
    }

    private static bool IsDigit(MathToken t) => t.Node is null && t.CodePoint is >= '0' and <= '9';

    private List<MathNode> Letters(Stop stop)
    {
        var t = _t.Current;
        var word = _t.LettersAt(_t.Position);
        if (word.Length > 1 && !IsLetter(_t[_t.Position - 1]) && MathSymbols.IsFunction(word) ) return Function(word, stop);
        if (t.Style.Face == MathFace.Plain && t.Style.Alphabet == MathAlphabet.Roman && word.Length > 1)
        {
            // an upright word is one thing
            var n = 0;
            while (n < word.Length && _t[_t.Position + n].Style == t.Style) n++;
            _t.Position += n;
            return [_t.Text(word[..n], t.Style)];
        }
        _t.Position++;
        return [_t.Text(t)];
    }

    private static bool IsLetter(MathToken t) => t.Node is null && t.CodePoint is > 0 and < 128 && char.IsAsciiLetter((char)t.CodePoint);

    private List<MathNode> Function(string word, Stop stop)
    {
        for (var i = 0; i < word.Length; i++)
            if (_t[_t.Position + i].Style != MathRunStyle.Upright) Built = true;
        _t.Position += word.Length;
        MathRow name = new(_t.Text(word, MathRunStyle.Upright));
        MathRow? sub = null, sup = null;
        while (!_t.AtEnd && (_t.At('_') && sub is null || _t.At('^') && sup is null || _t.At('┬') && sub is null))
        {
            bool isSub = !_t.At('^');
            var back = _t.Position++;
            if (ScriptOperand(stop, isSub, isSub ? sup is not null : sub is not null) is not { } s)
            {
                _t.Position = back;
                break;
            }
            if (isSub) sub = s;
            else sup = s;
        }
        // decided before anything is made: "max=" is only a name
        var spaced = _t.At(' ') || _t.At('\u2061');
        if (spaced) _t.Position++;
        var argument = Operand(stop, false, false);
        if (argument.Count == 0 && (!_t.AtEnd || !(_allowEmpty || spaced)))
        {
            if (sub is null && sup is null)
            {
                if (spaced) _t.Position--;
                return [.. name.Items];
            }
        }
        if (sub is not null && MathSymbols.TakesLimit(word))
        {
            name = new MathRow(Make(new MathLimit(name, sub, false)));
            if (sup is not null) name = new MathRow(Make(MathScript.Sup(name, sup)));
        }
        else if (sub is not null) name = new MathRow(sup is null ? Make(MathScript.Sub(name, sub)) : Make(MathScript.SubSup(name, sub, sup)));
        else if (sup is not null) name = new MathRow(Make(MathScript.Sup(name, sup)));
        if (argument.Count == 0 && !_t.AtEnd)
        {
            if (spaced) _t.Position--;
            return [.. name.Items];
        }
        EndsOpen = argument.Count == 0;
        _justBuilt = true;
        // a function ends the operand it stands in: "sin x cos y"
        return [Make(new MathFunction(name, Unhide(argument)))];
    }

    private List<MathNode>? Nary(Stop stop)
    {
        var save = _t.Position;
        var t = _t.Current;
        _t.Position++;
        MathRow? sub = null, sup = null;
        bool? stacked = null;
        while (!_t.AtEnd)
        {
            bool low = _t.At('_') || _t.At('┬'), high = _t.At('^') || _t.At('┴');
            if (!(low && sub is null || high && sup is null)) break;
            if (_t.At('┬') || _t.At('┴')) stacked = true;
            var back = _t.Position++;
            if (ScriptOperand(stop, low, low ? sup is not null : sub is not null) is not { } s)
            {
                _t.Position = back;
                break;
            }
            if (low) sub = s;
            else sup = s;
        }
        if (_t.At('_') || _t.At('^'))
        {
            // a limit is still being typed
            _t.Position = save;
            return null;
        }
        var spaced = _t.At(' ') || _t.At('▒');
        if (spaced) _t.Position++;
        var operand = Operand(stop, false, false);
        var integral = MathSymbols.IsIntegral(t.CodePoint);
        // "∫ f(x) dx": the differential belongs to the integral
        while (integral && operand.Count > 0 && _t.At(' ') && _t[_t.Position + 1] is { Node: null, CodePoint: 'd' or 'ⅆ' } && _t[_t.Position + 2] is { Node: null } v && MathSymbols.IsOperand(v.CodePoint))
        {
            operand.Add(_t.Text(" ", MathRunStyle.Default));
            _t.Position++;
            operand.AddRange(Operand(stop, false, false));
        }
        if (operand.Count == 0 && (!_t.AtEnd || sub is null && sup is null && !_allowEmpty))
        {
            if (sub is null && sup is null)
            {
                _t.Position = save + 1;
                return [_t.Text(t)];
            }
        }
        EndsOpen = operand.Count == 0 && _t.AtEnd;
        _justBuilt = true;
        return
        [
            Make(new MathNary(char.ConvertFromUtf32(t.CodePoint), sub ?? MathRow.Empty, sup ?? MathRow.Empty, Unhide(operand))
            {
                HideSub = sub is null, HideSup = sup is null, LimitsUnderOver = stacked ?? !integral,
            }),
        ];
    }

    /// <summary>〖a+b〗 as an operand: the brackets nobody sees are dropped.</summary>
    private static MathRow Unhide(List<MathNode> nodes) => nodes is [MathDelimiter { Begin: "", End: "", Slots.Length: 1 } d] ? d.Slots[0] : NodeList.Row(nodes);

    private List<MathNode>? Bracket(Stop stop)
    {
        var save = _t.Position;
        if (_t.Open.Contains(save)) return null;
        var built = Built;
        var open = (char)_t.Current.CodePoint;
        _t.Position++;
        var begin = open.ToString();
        if (open == '〖') begin = "";
        else if (open == '├')
        {
            begin = "";
            if (BracketCharacter() is { } b) begin = b;
        }
        var inner = open switch { '|' => stop | Stop.Bar, '‖' => stop | Stop.DoubleBar, _ => (stop & ~(Stop.Bar | Stop.DoubleBar)) | Stop.Close };
        var parts = ImmutableArray.CreateBuilder<MathRow>();
        while (true)
        {
            var list = new NodeList();
            _justBuilt = false;
            var script = _script;
            _script = 0;
            Expression(list, inner);
            _script = script;
            parts.Add(list.ToRow());
            if (_t.At('│') && open is not ('|' or '‖'))
            {
                _t.Position++;
                continue;
            }
            break;
        }
        if (_t.AtEnd || _t.Current is not { Node: null } close || (open is '|' or '‖' ? close.CodePoint != open || parts[0].IsEmpty : !(close.CodePoint < 0x10000 && MathSymbols.IsClosing((char)close.CodePoint))))
        {
            _t.Position = save;
            _t.Open.Add(save);
            Built = built;
            return null;
        }
        _t.Position++;
        var end = close.CodePoint switch { '〗' => "", '┤' => BracketCharacter() ?? "", _ => char.ConvertFromUtf32(close.CodePoint) };
        _justBuilt = true;
        return [Make(new MathDelimiter(begin, end, parts.ToImmutable()) )];
    }

    /// <summary>The bracket after ├ or ┤: it opens or closes whatever way it faces.</summary>
    private string? BracketCharacter()
    {
        if (_t.AtEnd || _t.Current is not { Node: null } t || t.CodePoint > 0xFFFF) return null;
        var c = (char)t.CodePoint;
        if (c is not ('|' or '‖') && MathSymbols.Closing(c) == '\0' && !MathSymbols.IsClosing(c) || c is '〖' or '〗' or '├' or '┤') return null;
        _t.Position++;
        return c.ToString();
    }

    private List<MathNode>? Root(Stop stop)
    {
        var save = _t.Position;
        var c = _t.Current.CodePoint;
        _t.Position++;
        var degree = c switch { '∛' => MathRow.Of("3"), '∜' => MathRow.Of("4"), _ => null };
        MathRow content;
        if (degree is null && _t.At('(') && Cells(true) is { } cells)
        {
            content = cells[0][^1];
            if (cells[0].Count > 1) degree = cells[0][0];
        }
        else
        {
            if (_t.At(' ') && _t.Position + 1 < _t.Count) _t.Position++; // "\sqrt x"
            var o = Operand(stop, false, false);
            if (o.Count == 0 && !(_allowEmpty && _t.AtEnd))
            {
                _t.Position = save + 1;
                return [_t.Text(((char)c).ToString(), MathRunStyle.Default)];
            }
            EndsOpen = o.Count == 0;
            content = Unwrap(o);
            if (_t.At('▒') && degree is null)
            {
                _t.Position++;
                degree = content;
                content = Unwrap(Operand(stop, false, false));
            }
        }
        _justBuilt = true;
        return [Make(degree is null ? new MathRadical(content) : new MathRadical(degree, content))];
    }

    /// <summary>"(a&amp;b@c&amp;d)": the cells, row by row; null when it is not that (and nothing is read).</summary>
    /// <param name="onlyRoot">Take it only as "(n&amp;x)".</param>
    private List<List<MathRow>>? Cells(bool onlyRoot = false)
    {
        var save = _t.Position;
        // (-save - 1): the same bracket may still be an ordinary pair
        if (_t.Open.Contains(-save - 1)) return null;
        var built = Built;
        _t.Position++;
        List<List<MathRow>> rows = [[]];
        while (true)
        {
            var list = new NodeList();
            _justBuilt = false;
            Expression(list, Stop.Close | Stop.Cells);
            rows[^1].Add(list.ToRow());
            if (_t.Take('&')) continue;
            if (!_t.Take('@')) break;
            rows.Add([]);
        }
        if (_t.At(')') && (!onlyRoot || rows is [{ Count: 2 }]))
        {
            _t.Position++;
            return rows;
        }
        _t.Position = save;
        _t.Open.Add(-save - 1);
        Built = built;
        return null;
    }

    private List<MathNode>? Matrix()
    {
        var c = _t.Current.CodePoint;
        if (!_t[_t.Position + 1].Is('(')) return null;
        _t.Position++;
        if (Cells() is not { } rows)
        {
            _t.Position--;
            return null;
        }
        _justBuilt = true;
        MathStructure m = Make(MatrixOf(rows));
        (string, string)? around = c switch { '⒨' => ("(", ")"), 'ⓢ' => ("[", "]"), 'Ⓢ' => ("{", "}"), '⒱' => ("|", "|"), '⒩' => ("‖", "‖"), _ => null };
        return [around is var (a, b) ? Make(new MathDelimiter(a, b, new MathRow(m))) : m];
    }

    internal static MathMatrix MatrixOf(List<List<MathRow>> rows)
    {
        var columns = rows.Max(r => r.Count);
        return new MathMatrix(columns, [.. rows.SelectMany(r => Enumerable.Range(0, columns).Select(i => i < r.Count ? r[i] : MathRow.Empty))]);
    }

    private List<MathNode>? Array()
    {
        var cases = _t.Current.CodePoint == 'Ⓒ';
        if (!_t[_t.Position + 1].Is('(')) return null;
        _t.Position++;
        if (Cells() is not { } rows)
        {
            _t.Position--;
            return null;
        }
        _justBuilt = true;
        var a = Make(ArrayOf(rows, _t));
        return [cases ? Make(new MathDelimiter("{", "", new MathRow(a))) : a];
    }

    /// <summary>The "&amp;" of equation arrays stay in the lines as marks.</summary>
    internal static MathArray ArrayOf(List<List<MathRow>> rows, MathTokens t) =>
        new([.. rows.Select(r => NodeList.Row([.. r.SelectMany((c, i) => i == 0 ? c.Items : [t.Text("&", MathRunStyle.Default), .. c.Items])]))]);

    private List<MathNode>? Prefix(Stop stop)
    {
        var save = _t.Position;
        var c = _t.Current.CodePoint;
        _t.Position++;
        var o = c is '⏞' or '⏟' or '⏜' or '⏝' or '⏠' or '⏡' or '⎴' or '⎵' && _t.At('(') ? Bracket(stop) ?? [] : Operand(stop, true, true);
        if (o.Count == 0 && !(_allowEmpty && _t.AtEnd))
        {
            _t.Position = save + 1;
            return [_t.Text(((char)c).ToString(), MathRunStyle.Default)];
        }
        EndsOpen = o.Count == 0;
        var e = Unwrap(o);
        _justBuilt = true;
        return
        [
            Make<MathStructure>(c switch
            {
                '¯' => new MathBar(e, true),
                '▁' => new MathBar(e, false),
                '▭' => new MathBorderBox(e),
                '□' => new MathBox(e),
                '⟡' => new MathPhantom(e) { Show = false },
                '⬄' => new MathPhantom(e) { Show = false, ZeroAscent = true, ZeroDescent = true },
                '⇳' => new MathPhantom(e) { Show = false, ZeroWidth = true },
                '⬍' => new MathPhantom(e) { ZeroAscent = true, ZeroDescent = true },
                '⬆' => new MathPhantom(e) { ZeroAscent = true },
                '⬇' => new MathPhantom(e) { ZeroDescent = true },
                '⬌' => new MathPhantom(e) { ZeroWidth = true },
                _ => new MathGroupCharacter(((char)c).ToString(), e, c is '⏞' or '⏜' or '⏠' or '⎴'),
            }),
        ];
    }

    private List<MathNode>? Quoted()
    {
        for (var i = _t.Position + 1; i < _t.Count; i++)
        {
            if (!_t[i].Is('"')) continue;
            var sb = new StringBuilder();
            for (var k = _t.Position + 1; k < i; k++)
            {
                if (_t[k].Node is MathRun r) sb.Append(r.Text);
                else if (_t[k].Node is null) sb.Append(char.ConvertFromUtf32(_t[k].CodePoint));
            }
            _t.Position = i + 1;
            if (sb.Length == 0) return [];
            Built = true;
            return [_t.Text(sb.ToString(), MathRunStyle.Text)];
        }
        return null;
    }

    /// <summary>A backslash: a LaTeX command with its arguments, the name of a symbol, or a character that is only to be itself.</summary>
    private List<MathNode>? Command(Stop stop)
    {
        var name = _t.LettersAt(_t.Position + 1);
        if (name.Length == 0)
        {
            var next = _t[_t.Position + 1];
            if (next.Node is not null || next.CodePoint == 0 || next.Is(' ')) return null;
            _t.Position += 2;
            Built = true;
            return [_t.Text(char.ConvertFromUtf32(next.CodePoint), next.Style with { Literal = true })];
        }
        var after = _t[_t.Position + name.Length + 1];
        if (LatexParser.TakesArguments(name) && (after.Is('{') || after.Is('[') || name is "left" or "begin"))
        {
            var save = _t.Position;
            var nodes = new LatexParser(_t).Command();
            if (nodes is not null)
            {
                Built = true;
                _justBuilt = true;
                return nodes;
            }
            _t.Position = save;
            return null;
        }
        if (MathSymbols.Named(name) is not { } symbol) return null;
        Built = true;
        // the symbol may be an operator of the format itself (\sqrt, \sum): it is read as if it had been typed
        _t.Substitute(_t.Position, name.Length + (_t[_t.Position + name.Length + 1].Is(' ') ? 2 : 1), symbol);
        return Atom(stop);
    }
}
