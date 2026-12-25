using System.Globalization;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Builds the tree of a formula (without "="). Accepts English and Polish names; separators follow the locale.</summary>
public sealed class Parser
{
    private const int MaxLength = 32767, MaxDepth = 256;
    private readonly string _text;
    private readonly FormulaLocale _locale;
    private readonly List<Token> _tokens = [];
    private readonly List<bool> _spaced = [];
    private readonly int _row, _column;
    private int _pos, _depth;
    /// <summary>Operands of "@" and "#", which files write as function calls.</summary>
    private List<Wrap>? _wraps;

    /// <summary>An operator token and the first and last character of what it applies to.</summary>
    internal readonly record struct Wrap(char Operator, int At, int Start, int End);

    private Parser(string text, FormulaLocale locale, List<Token> tokens, int row, int column)
    {
        _text = text;
        _locale = locale;
        _row = row;
        _column = column;
        var space = false;
        foreach (var t in tokens)
        {
            if (t.Kind == TokenKind.Whitespace) { space = true; continue; }
            _tokens.Add(t);
            _spaced.Add(space);
            space = false;
        }
    }

    /// <summary>Parses; relative references become offsets from (row, column).</summary>
    public static Node Parse(string text, int row = 0, int column = 0, FormulaLocale? locale = null)
    {
        locale ??= FormulaLocale.English;
        return Parse(text, Tokenizer.Tokenize(text, locale), row, column, locale);
    }

    /// <summary>The text of a defined name, which may list several ranges without parentheses ("Sheet1!$A$1:$A$5,Sheet1!$C$1:$C$5").</summary>
    internal static Node ParseName(string text)
    {
        if (text.StartsWith('=')) text = text[1..];
        try { return Parse(text); }
        catch (FormulaException) when (text.Contains(',')) { return Parse("(" + text + ")"); }
    }

    internal static Node Parse(string text, List<Token> tokens, int row, int column, FormulaLocale locale, List<Wrap>? wraps = null)
    {
        if (text.Length > MaxLength) throw new FormulaException(FormulaError.TooLong, MaxLength);
        var p = new Parser(text, locale, tokens, row, column) { _wraps = wraps };
        if (p._tokens.Count == 0) throw new FormulaException(FormulaError.Empty, 0);
        var node = p.Expression(0);
        if (p._pos < p._tokens.Count) throw p.Unexpected();
        return node;
    }

    private Token Current => _tokens[_pos];
    private bool More => _pos < _tokens.Count;
    private bool Is(TokenKind k) => _pos < _tokens.Count && _tokens[_pos].Kind == k;
    private bool IsOperator(char c) => Is(TokenKind.Operator) && Current.Length == 1 && _text[Current.Start] == c;

    private FormulaException Unexpected()
    {
        if (!More) return new FormulaException(FormulaError.UnexpectedEnd, _text.Length);
        var t = Current;
        return new FormulaException(t.Kind == TokenKind.Unknown && _text[t.Start] == '"' ? FormulaError.UnclosedText : FormulaError.UnexpectedToken, t.Start, t.In(_text));
    }

    private static int Precedence(string op) => op switch
    {
        "=" or "<>" or "<" or ">" or "<=" or ">=" => 1, "&" => 2, "+" or "-" => 3, "*" or "/" => 4, "^" => 5, "%" => 6, "," => 8, " " => 9, ":" => 10, _ => -1,
    };

    private const int Negation = 7;

    private Node Expression(int minimum)
    {
        if (++_depth > MaxDepth) throw new FormulaException(FormulaError.TooLong, More ? Current.Start : _text.Length);
        var left = Unary();
        var percents = 0;
        while (More)
        {
            if (_spaced[_pos] && minimum <= 9 && IsReferenceLike(left) && StartsReference(Current))
            {
                left = new BinaryNode(" ", left, Expression(10));
                continue;
            }
            if (!Is(TokenKind.Operator)) break;
            var op = Current.In(_text);
            var precedence = Precedence(op);
            if (precedence < minimum || precedence < 0) break;
            _pos++;
            if (op == "%")
            {
                if (++percents > MaxDepth) throw new FormulaException(FormulaError.TooLong, _tokens[_pos - 1].Start);
                left = new UnaryNode('%', left);
            }
            else left = new BinaryNode(op, left, Expression(precedence + 1));
        }
        _depth--;
        return left;
    }

    private static bool IsReferenceLike(Node n) => n switch
    {
        RefNode or NameNode or StructuredNode or CallNode or ErrorNode { Error: CellError.Ref } => true,
        ParenNode p => IsReferenceLike(p.Inner),
        BinaryNode b => b.Operator is ":" or " " or ",",
        UnaryNode u => u.Operator is '#' or '@',
        _ => false,
    };

    private static bool StartsReference(Token t) => t.Kind is TokenKind.Reference or TokenKind.Name or TokenKind.Function or TokenKind.Structured or TokenKind.OpenParen or TokenKind.Error;

    private Node Unary()
    {
        if (IsOperator('-') || IsOperator('+') || IsOperator('@'))
        {
            var at = Current.Start;
            var op = _text[at];
            _pos++;
            var from = _pos;
            var operand = Expression(op == '@' ? 9 : Negation);
            if (op == '@') _wraps?.Add(new Wrap('@', at, _tokens[from].Start, _tokens[_pos - 1].End));
            return new UnaryNode(op, operand);
        }
        var first = _pos;
        var node = Primary();
        for (var n = 0; More; n++)
        {
            if (n > MaxDepth) throw new FormulaException(FormulaError.TooLong, Current.Start);
            if (Is(TokenKind.OpenParen) && !_spaced[_pos] && node is (CallNode or InvokeNode or ParenNode))
            {
                _pos++;
                node = new InvokeNode(node, Arguments());
            }
            else if (IsOperator('#') && !_spaced[_pos] && IsReferenceLike(node)) 
            {
                _wraps?.Add(new Wrap('#', Current.Start, _tokens[first].Start, _tokens[_pos - 1].End));
                _pos++;
                node = new UnaryNode('#', node);
            }
            else break;
        }
        return node;
    }

    private Node Primary()
    {
        if (!More) throw new FormulaException(FormulaError.UnexpectedEnd, _text.Length);
        var t = Current;
        switch (t.Kind)
        {
            case TokenKind.Number:
                _pos++;
                return new NumberNode(Number(t));
            case TokenKind.Text:
                _pos++;
                return new TextNode(Unquote(t));
            case TokenKind.Bool:
                _pos++;
                Tokenizer.IsBool(t.In(_text), out var b);
                return new BoolNode(b);
            case TokenKind.Error:
                _pos++;
                return new ErrorNode(CellValue.ParseError(t.In(_text).ToUpperInvariant()) ?? CellError.Value);
            case TokenKind.Reference:
                _pos++;
                return new RefNode(Relative(t.Ref!));
            case TokenKind.Name:
                _pos++;
                return Name(t.In(_text));
            case TokenKind.Structured:
                _pos++;
                return Structured(t);
            case TokenKind.Function:
                return Call(t);
            case TokenKind.OpenParen:
            {
                _pos++;
                var inner = Expression(0);
                while (Is(TokenKind.ArgumentSeparator)) { _pos++; inner = new BinaryNode(",", inner, Expression(0)); }
                if (!Is(TokenKind.CloseParen)) throw new FormulaException(FormulaError.MissingParenthesis, More ? Current.Start : _text.Length);
                _pos++;
                return new ParenNode(inner);
            }
            case TokenKind.OpenBrace:
                return Array();
            default:
                throw new FormulaException(t.Kind == TokenKind.Unknown && _text[t.Start] == '"' ? FormulaError.UnclosedText : FormulaError.ExpectedOperand, t.Start, t.In(_text));
        }
    }

    private static NameNode Name(string s)
    {
        var bang = s.LastIndexOf('!');
        if (bang < 0) return new NameNode(null, StripPrefix(s)) { Optional = s.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) };
        var sheet = s[..bang];
        if (sheet.Length > 1 && sheet[0] == '\'') sheet = sheet[1..^1].Replace("''", "'");
        return new NameNode(sheet, s[(bang + 1)..]);
    }

    internal static string StripPrefix(string name)
    {
        while (name.Length > 6 && name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase))
        {
            var dot = name.IndexOf('.');
            if (dot < 0) break;
            name = name[(dot + 1)..];
        }
        return name;
    }

    private double Number(Token t)
    {
        var s = t.In(_text);
        if (_locale.DecimalSeparator != '.') s = s.Replace(_locale.DecimalSeparator, '.');
        // Excel reads 15 digits of a typed number and takes zeros for the rest.
        if (s.Length > 15) s = FirstDigits(s);
        var v = double.Parse(s, NumberStyles.Float, CultureInfo.InvariantCulture);
        // The largest number Excel takes in a formula; a file with a larger one does not open.
        return v <= 9.99999999999999E+307 ? v : throw new FormulaException(FormulaError.UnexpectedToken, t.Start, t.In(_text));
    }

    private static string FirstDigits(string s)
    {
        var c = s.ToCharArray();
        var digits = 0;
        for (var i = 0; i < c.Length && c[i] is not ('e' or 'E'); i++)
            if (char.IsAsciiDigit(c[i]) && (digits > 0 || c[i] != '0') && ++digits > 15) c[i] = '0';
        return new string(c);
    }

    private string Unquote(Token t) => _text.Substring(t.Start + 1, t.Length - 2).Replace("\"\"", "\"");

    private RefInfo Relative(RefInfo r)
    {
        if (_row == 0 && _column == 0) return r;
        return r with { A = Shift(r.A), B = Shift(r.B) };

        RefPart Shift(RefPart p) => p with
        {
            Row = p.RowAbsolute || r.Kind == RefKind.Columns ? p.Row : p.Row - _row,
            Column = p.ColumnAbsolute || r.Kind == RefKind.Rows ? p.Column : p.Column - _column,
        };
    }

    private Node Call(Token t)
    {
        var name = t.In(_text);
        _pos++;
        if (!Is(TokenKind.OpenParen)) throw Unexpected();
        _pos++;
        var args = Arguments();
        if (name.Contains('!')) return new InvokeNode(Name(name), args);
        var def = FunctionLibrary.Find(name);
        if (def is null)
        {
            var bare = StripPrefix(name);
            return ReferenceText.TrimOf(bare) is not RefTrim.None and var trim && args is [RefNode { Ref: var trimmed }] ? new RefNode(trimmed with { Trim = trim }) : new CallNode(bare, args);
        }
        if (args.Length < def.Min) throw new FormulaException(FormulaError.TooFewArguments, t.Start, def.Name);
        if (args.Length > def.Max) throw new FormulaException(FormulaError.TooManyArguments, t.Start, def.Name);
        if (def.Name == "LAMBDA")
            for (var i = 0; i < args.Length - 1; i++)
                if (args[i] is StructuredNode { Table: null, Parts: TablePart.None, FirstColumn: { } parameter, LastColumn: null }) args[i] = new NameNode(null, parameter) { Optional = true };
        return new CallNode(def.Name, args) { Function = def };
    }

    private Node[] Arguments()
    {
        var args = new List<Node>();
        if (Is(TokenKind.CloseParen)) { _pos++; return []; }
        while (true)
        {
            args.Add(Is(TokenKind.ArgumentSeparator) || Is(TokenKind.CloseParen) ? MissingNode.Instance : Expression(0));
            if (Is(TokenKind.ArgumentSeparator)) { _pos++; continue; }
            if (!Is(TokenKind.CloseParen)) throw new FormulaException(FormulaError.MissingParenthesis, More ? Current.Start : _text.Length);
            _pos++;
            return [.. args];
        }
    }

    private Node Array()
    {
        var open = Current.Start;
        _pos++;
        var rows = new List<List<CellValue>> { new() };
        while (true)
        {
            var negative = false;
            if (IsOperator('-') || IsOperator('+')) { negative = IsOperator('-'); _pos++; }
            if (!More) throw new FormulaException(FormulaError.MissingBrace, _text.Length);
            var t = Current;
            CellValue v;
            switch (t.Kind)
            {
                case TokenKind.Number: v = CellValue.Of(negative ? -Number(t) : Number(t)); break;
                case TokenKind.Text when !negative: v = CellValue.Of(Unquote(t)); break;
                case TokenKind.Bool when !negative: Tokenizer.IsBool(t.In(_text), out var b); v = CellValue.Of(b); break;
                case TokenKind.Error when !negative: v = CellValue.Of(CellValue.ParseError(t.In(_text).ToUpperInvariant()) ?? CellError.Value); break;
                default: throw new FormulaException(FormulaError.BadArray, t.Start, t.In(_text));
            }
            _pos++;
            rows[^1].Add(v);
            if (Is(TokenKind.ArrayColumnSeparator)) _pos++;
            else if (Is(TokenKind.ArrayRowSeparator)) { _pos++; rows.Add([]); }
            else if (Is(TokenKind.CloseBrace)) { _pos++; break; }
            else throw new FormulaException(FormulaError.MissingBrace, More ? Current.Start : _text.Length);
        }
        if (rows.Any(r => r.Count != rows[0].Count)) throw new FormulaException(FormulaError.BadArray, open);
        var values = new CellValue[rows.Count, rows[0].Count];
        for (var r = 0; r < rows.Count; r++)
            for (var c = 0; c < rows[0].Count; c++) values[r, c] = rows[r][c];
        return new ArrayNode(values);
    }

    private StructuredNode Structured(Token t) => Structured(t.In(_text), t.Start);

    internal static StructuredNode Structured(string s, int position)
    {
        var bracket = s.IndexOf('[');
        var table = bracket > 0 ? s[..bracket] : null;
        var inner = s[(bracket + 1)..^1];
        var parts = TablePart.None;
        string? first = null, last = null;
        var i = 0;
        if (inner.Length == 0) return new StructuredNode(table, parts, null, null);
        if (inner.StartsWith('@')) { parts |= TablePart.ThisRow; i = 1; }
        if (i < inner.Length && !HasBracket(inner, i)) Item(inner[i..]);
        else
        {
            var range = false;
            while (i < inner.Length)
            {
                if (inner[i] == '[')
                {
                    var end = i + 1;
                    while (end < inner.Length && inner[end] != ']') end += inner[end] == '\'' ? 2 : 1;
                    if (end >= inner.Length) throw new FormulaException(FormulaError.BadStructuredReference, position, s);
                    var item = inner[(i + 1)..end];
                    if (range) { last = Unescape(item); range = false; }
                    else Item(item);
                    i = end + 1;
                }
                else
                {
                    if (inner[i] == ':') range = true;
                    else if (inner[i] == '@') parts |= TablePart.ThisRow;
                    i++;
                }
            }
        }
        return new StructuredNode(table, parts, first, last);

        void Item(string item)
        {
            switch (item.ToUpperInvariant())
            {
                case "#ALL" or "#WSZYSTKO": parts |= TablePart.All; break;
                case "#DATA" or "#DANE": parts |= TablePart.Data; break;
                case "#HEADERS" or "#NAGŁÓWKI": parts |= TablePart.Headers; break;
                case "#TOTALS" or "#SUMY": parts |= TablePart.Totals; break;
                case "#THIS ROW" or "#TEN WIERSZ": parts |= TablePart.ThisRow; break;
                default: first = Unescape(item); break;
            }
        }

        // An apostrophe takes the next character literally: "Price '[zł']".
        static bool HasBracket(string v, int from)
        {
            for (var k = from; k < v.Length; k++)
                if (v[k] == '\'') k++;
                else if (v[k] == '[') return true;
            return false;
        }

        static string Unescape(string v)
        {
            if (!v.Contains('\'')) return v;
            var sb = new System.Text.StringBuilder(v.Length);
            for (var k = 0; k < v.Length; k++)
            {
                if (v[k] == '\'' && k + 1 < v.Length) k++;
                sb.Append(v[k]);
            }
            return sb.ToString();
        }
    }
}
