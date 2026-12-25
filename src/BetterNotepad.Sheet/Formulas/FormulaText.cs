using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Formula text between the file's form and what the user sees and types. Spacing is kept: only the words that differ are swapped.</summary>
public static class FormulaText
{
    /// <summary>File form → the user's language and separators. <paramref name="table"/>: the table the formula stands in, whose name is left out.</summary>
    public static string ToDisplay(string formula, FormulaLocale locale, string? table = null)
    {
        var tokens = Tokenizer.Tokenize(formula);
        var sb = new StringBuilder(formula.Length + 8);
        // Open parentheses: '#' and '@' for those of ANCHORARRAY and SINGLE, which the user sees as operators.
        Stack<char>? open = null;
        for (var i = 0; i < tokens.Count; i++)
        {
            var t = tokens[i];
            var s = t.In(formula);
            switch (t.Kind)
            {
                case TokenKind.Function:
                {
                    // _xlfn.ANCHORARRAY(A1) is shown as A1#, _xlfn.SINGLE(A1) as @A1.
                    var bare = Parser.StripPrefix(s);
                    var single = bare.Equals("SINGLE", StringComparison.OrdinalIgnoreCase);
                    if ((single || bare.Equals("ANCHORARRAY", StringComparison.OrdinalIgnoreCase)) && IsPlainOperand(tokens, i + 1, formula))
                    {
                        if (single) sb.Append('@');
                        (open ??= []).Push(single ? '@' : '#');
                        i++;
                        break;
                    }
                    // _xlfn._TRO_TRAILING(A1:B9) is shown as A1:.B9.
                    if (ReferenceText.TrimOf(bare) is not RefTrim.None and var trim && i + 3 < tokens.Count && tokens[i + 1].Kind == TokenKind.OpenParen && tokens[i + 2].Kind == TokenKind.Reference && tokens[i + 3].Kind == TokenKind.CloseParen)
                    {
                        sb.Append(ReferenceText.Write(tokens[i + 2].Ref! with { Trim = trim }));
                        i += 3;
                        break;
                    }
                    if (FunctionLibrary.Find(s) is { } def) sb.Append(locale.Polish ? def.PolishName : def.Name);
                    else sb.Append(bare);
                    break;
                }
                case TokenKind.OpenParen:
                    open?.Push('(');
                    sb.Append('(');
                    break;
                case TokenKind.CloseParen:
                {
                    var kind = open is { Count: > 0 } ? open.Pop() : '(';
                    if (kind != '@') sb.Append(kind == '#' ? '#' : ')');
                    break;
                }
                case TokenKind.Name:
                    if (s.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase)) sb.Append('[').Append(Parser.StripPrefix(s)).Append(']');
                    // A function passed by its name ("BYROW(A1:B9,SUM)").
                    else if (locale.Polish && s.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase) && FunctionLibrary.Find(s) is { } passed) sb.Append(passed.PolishName);
                    else sb.Append(Parser.StripPrefix(s));
                    break;
                case TokenKind.ArgumentSeparator: sb.Append(locale.ArgumentSeparator); break;
                case TokenKind.ArrayColumnSeparator: sb.Append(locale.ArrayColumnSeparator); break;
                case TokenKind.ArrayRowSeparator: sb.Append(locale.ArrayRowSeparator); break;
                case TokenKind.Number: sb.Append(locale.DecimalSeparator == '.' ? s : s.Replace('.', locale.DecimalSeparator)); break;
                case TokenKind.Bool:
                    Tokenizer.IsBool(s, out var b);
                    sb.Append(Bool(b, locale.Polish));
                    break;
                case TokenKind.Error: sb.Append(Error(s, locale.Polish)); break;
                case TokenKind.Reference when locale.Polish && t.Ref!.Kind == RefKind.Invalid: sb.Append(s, 0, s.Length - 5).Append("#ADR!"); break;
                case TokenKind.Structured: sb.Append(Structured(s, locale, table, true)); break;
                default: sb.Append(s); break;
            }
        }
        return sb.ToString();
    }

    /// <summary>True when what stands in the parentheses can follow "@" or precede "#" without them: a reference, a name or a call.</summary>
    private static bool IsPlainOperand(List<Token> tokens, int open, string text)
    {
        if (open + 1 >= tokens.Count || tokens[open].Kind != TokenKind.OpenParen) return false;
        var i = open + 1;
        switch (tokens[i].Kind)
        {
            case TokenKind.Reference or TokenKind.Name or TokenKind.Structured: i++; break;
            case TokenKind.Function:
            {
                var depth = 0;
                for (i++; i < tokens.Count; i++)
                {
                    if (tokens[i].Kind == TokenKind.OpenParen) depth++;
                    else if (tokens[i].Kind == TokenKind.CloseParen && --depth == 0) { i++; break; }
                }
                break;
            }
        }
        return i < tokens.Count && tokens[i].Kind == TokenKind.CloseParen;
    }

    /// <summary>
    /// What the user typed (either language) → the file's form. Throws <see cref="FormulaException"/> when it does not parse.
    /// <paramref name="table"/>: the table the formula stands in, which files name where the user need not ("[@Price]").
    /// <paramref name="isTable"/>: tells names of tables, which files follow by "[]" when all data is meant.
    /// </summary>
    public static string ToFile(string typed, FormulaLocale locale, string? table = null, Func<string, bool>? isTable = null)
    {
        var tokens = Tokenizer.Tokenize(typed, locale);
        var wraps = new List<Parser.Wrap>();
        var tree = Parser.Parse(typed, tokens, 0, 0, locale, wraps);
        var optional = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var parameters = Parameters(tree, optional);
        var passed = PassedFunctions(tree);
        // Outer operators open first; they all close with the same parenthesis.
        wraps.Sort((a, b) => a.Start != b.Start ? a.Start - b.Start : b.End != a.End ? b.End - a.End : a.Operator == '@' ? -1 : 1);
        var sb = new StringBuilder(typed.Length + 8);
        foreach (var t in tokens)
        {
            var s = t.In(typed);
            foreach (var w in wraps)
                if (w.Start == t.Start) sb.Append(w.Operator == '@' ? "_xlfn.SINGLE(" : "_xlfn.ANCHORARRAY(");
            switch (t.Kind)
            {
                case TokenKind.Function:
                    if (FunctionLibrary.Find(s) is { } def) sb.Append(def.Prefix).Append(def.Name);
                    else sb.Append(parameters.Contains(s) ? "_xlpm." + s : s);
                    break;
                case TokenKind.Name:
                {
                    var bare = Parser.StripPrefix(s);
                    if (parameters.Contains(bare)) sb.Append(s.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) ? s : "_xlpm." + bare);
                    else if (passed.Contains(bare)) sb.Append("_xleta.").Append(FunctionLibrary.Find(bare)!.Name);
                    else sb.Append(s).Append(isTable?.Invoke(s) == true ? "[]" : "");
                    break;
                }
                case TokenKind.ArgumentSeparator: sb.Append(','); break;
                case TokenKind.ArrayColumnSeparator: sb.Append(','); break;
                case TokenKind.ArrayRowSeparator: sb.Append(';'); break;
                case TokenKind.Number: sb.Append(locale.DecimalSeparator == '.' ? s : s.Replace(locale.DecimalSeparator, '.')); break;
                case TokenKind.Bool:
                    Tokenizer.IsBool(s, out var b);
                    sb.Append(Bool(b, false));
                    break;
                // Written as such, Excel does not open the file.
                case TokenKind.Error when CellValue.ParseError(s.ToUpperInvariant()) is CellError.Spill or CellError.Calc or CellError.GettingData: throw new FormulaException(FormulaError.UnexpectedToken, t.Start, s);
                case TokenKind.Error: sb.Append(Error(s, false)); break;
                case TokenKind.Reference when ReferenceText.TrimFunction(t.Ref!.Trim) is { } trim: sb.Append("_xlfn.").Append(trim).Append('(').Append(ReferenceText.Write(InOrder(t.Ref with { Trim = RefTrim.None }))).Append(')'); break;
                case TokenKind.Reference: sb.Append(ReferenceText.Write(InOrder(t.Ref!))); break;
                case TokenKind.Structured:
                    if (s[0] == '[' && optional.Contains(s[1..^1])) sb.Append("_xlop.").Append(s, 1, s.Length - 2);
                    // a table there is not: Excel does not take the formula, nor open a file that has it
                    else if (isTable is not null && (s[0] == '[' ? table is null : !isTable(s[..s.IndexOf('[')]))) throw new FormulaException(FormulaError.UnexpectedToken, t.Start, s);
                    else sb.Append(Structured(s, FormulaLocale.English, table, false));
                    break;
                case TokenKind.Operator when s is "@" or "#" && wraps.Exists(w => w.At == t.Start): break;
                default: sb.Append(s); break;
            }
            foreach (var w in wraps)
                if (w.End == t.End) sb.Append(')');
        }
        return sb.ToString();
    }

    /// <summary>"B9:A1" is written as "A1:B9".</summary>
    private static RefInfo InOrder(RefInfo r) => r.Kind is RefKind.Cell or RefKind.Invalid ? r : References.Ordered(r);

    /// <summary>A structured reference in the user's words ("[@Price]", "[#Dane]") or in the file's ("Sales[[#This Row],[Price]]").</summary>
    private static string Structured(string s, FormulaLocale locale, string? table, bool display)
    {
        if (s.EndsWith("[]")) return display ? s[..^2] : s;
        StructuredNode node;
        try { node = Parser.Structured(s, 0); }
        catch (FormulaException) { return s; }
        var own = node.Table is null || string.Equals(node.Table, table, StringComparison.OrdinalIgnoreCase);
        if (!display) node = node with { Table = node.Table ?? table };
        else if (own && ((node.Parts & TablePart.ThisRow) != 0 || node.Parts == TablePart.None && node.FirstColumn is not null)) node = node with { Table = null };
        var sb = new StringBuilder();
        PrintStructured(sb, node, locale.Polish, display);
        return sb.ToString();
    }

    /// <summary>The names LET and LAMBDA bind.</summary>
    private static HashSet<string> Parameters(Node tree, HashSet<string> optional)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var work = new Stack<Node>();
        work.Push(tree);
        while (work.TryPop(out var n))
        {
            if (n is CallNode { Name: "LET" or "LAMBDA" } c)
                for (var i = 0; i < c.Arguments.Length - 1; i += c.Name == "LET" ? 2 : 1)
                    if (c.Arguments[i] is NameNode p)
                    {
                        names.Add(p.Name);
                        if (p.Optional) optional.Add(p.Name);
                    }
            foreach (var child in Children(n)) work.Push(child);
        }
        return names;
    }

    /// <summary>Built-in functions given by name where a LAMBDA is expected.</summary>
    private static HashSet<string> PassedFunctions(Node tree)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var work = new Stack<Node>();
        work.Push(tree);
        while (work.TryPop(out var n))
        {
            if (n is CallNode { Function.TakesFunction: true } c)
                foreach (var a in c.Arguments)
                    if (a is NameNode { Sheet: null } p && FunctionLibrary.Find(p.Name) is not null) names.Add(p.Name);
            foreach (var child in Children(n)) work.Push(child);
        }
        return names;
    }

    internal static IEnumerable<Node> Children(Node n) => n switch
    {
        UnaryNode u => [u.Operand],
        BinaryNode b => [b.Left, b.Right],
        ParenNode p => [p.Inner],
        CallNode c => c.Arguments,
        InvokeNode i => [i.Target, .. i.Arguments],
        _ => [],
    };

    private static string Bool(bool value, bool polish) => value ? polish ? "PRAWDA" : "TRUE" : polish ? "FAŁSZ" : "FALSE";

    private static string Error(string s, bool polish) => CellValue.ParseError(s.ToUpperInvariant()) is { } e ? CellValue.ErrorText(e, polish) : s;

    /// <summary>Writes a tree as formula text (references taken as anchored at (row, column)).</summary>
    public static string Print(Node node, FormulaLocale? locale = null, int row = 0, int column = 0)
    {
        var sb = new StringBuilder();
        Print(sb, node, locale ?? FormulaLocale.English, row, column);
        return sb.ToString();
    }

    private static void Print(StringBuilder sb, Node n, FormulaLocale l, int row, int column)
    {
        switch (n)
        {
            case NumberNode x:
                var number = x.Value.ToString("R", CultureInfo.InvariantCulture);
                sb.Append(l.DecimalSeparator == '.' ? number : number.Replace('.', l.DecimalSeparator));
                break;
            case TextNode x: sb.Append('"').Append(x.Value.Replace("\"", "\"\"")).Append('"'); break;
            case BoolNode x: sb.Append(Bool(x.Value, l.Polish)); break;
            case ErrorNode x: sb.Append(CellValue.ErrorText(x.Error, l.Polish)); break;
            case RefNode x: sb.Append(ReferenceText.Write(References.Resolve(x.Ref, row, column))); break;
            case NameNode x: sb.Append(ReferenceText.Prefix(null, x.Sheet, null)).Append(x.Optional ? "[" + x.Name + "]" : x.Name); break;
            case StructuredNode x: PrintStructured(sb, x, l.Polish, false); break;
            case ArrayNode x:
                sb.Append('{');
                for (var r = 0; r < x.Values.GetLength(0); r++)
                    for (var c = 0; c < x.Values.GetLength(1); c++)
                    {
                        if (c > 0) sb.Append(l.ArrayColumnSeparator);
                        else if (r > 0) sb.Append(l.ArrayRowSeparator);
                        var v = x.Values[r, c];
                        Print(sb, v.Kind switch
                        {
                            ValueKind.Number => new NumberNode(v.Number), ValueKind.Bool => new BoolNode(v.Bool), ValueKind.Error => new ErrorNode(v.Error), _ => new TextNode(v.ToString()),
                        }, l, row, column);
                    }
                sb.Append('}');
                break;
            case UnaryNode x when x.Operator is '%' or '#':
                Print(sb, x.Operand, l, row, column);
                sb.Append(x.Operator);
                break;
            case UnaryNode x:
                sb.Append(x.Operator);
                Print(sb, x.Operand, l, row, column);
                break;
            case BinaryNode x:
            {
                // A long sum nests to the left as deep as it is long.
                var chain = new Stack<BinaryNode>();
                Node first = x;
                while (first is BinaryNode b)
                {
                    chain.Push(b);
                    first = b.Left;
                }
                Print(sb, first, l, row, column);
                foreach (var b in chain)
                {
                    sb.Append(b.Operator == "," ? l.ArgumentSeparator.ToString() : b.Operator);
                    Print(sb, b.Right, l, row, column);
                }
                break;
            }
            case ParenNode x:
                sb.Append('(');
                Print(sb, x.Inner, l, row, column);
                sb.Append(')');
                break;
            case CallNode x:
                sb.Append(x.Function is { } f ? l.Polish ? f.PolishName : f.Name : x.Name);
                PrintArguments(sb, x.Arguments, l, row, column);
                break;
            case InvokeNode x:
                Print(sb, x.Target, l, row, column);
                PrintArguments(sb, x.Arguments, l, row, column);
                break;
        }
    }

    private static void PrintArguments(StringBuilder sb, Node[] args, FormulaLocale l, int row, int column)
    {
        sb.Append('(');
        for (var i = 0; i < args.Length; i++)
        {
            if (i > 0) sb.Append(l.ArgumentSeparator);
            Print(sb, args[i], l, row, column);
        }
        sb.Append(')');
    }

    private static void PrintStructured(StringBuilder sb, StructuredNode s, bool polish, bool shortRow)
    {
        sb.Append(s.Table).Append('[');
        if (s.Parts == TablePart.None && s.FirstColumn is null) { sb.Append(']'); return; }
        if (shortRow && s.Parts == TablePart.ThisRow)
        {
            // [@Price], [@[Unit price]], [@[Jan]:[Dec]], [@]
            sb.Append('@');
            if (s.FirstColumn is { } only)
            {
                var bare = s.LastColumn is null && only.All(c => char.IsLetterOrDigit(c) || c == '_');
                sb.Append(bare ? only : "[" + Escape(only) + "]" + (s.LastColumn is { } to ? ":[" + Escape(to) + "]" : ""));
            }
            sb.Append(']');
            return;
        }
        var items = new List<string>();
        if ((s.Parts & TablePart.All) != 0) items.Add(polish ? "[#Wszystko]" : "[#All]");
        if ((s.Parts & TablePart.Headers) != 0) items.Add(polish ? "[#Nagłówki]" : "[#Headers]");
        if ((s.Parts & TablePart.Data) != 0) items.Add(polish ? "[#Dane]" : "[#Data]");
        if ((s.Parts & TablePart.Totals) != 0) items.Add(polish ? "[#Sumy]" : "[#Totals]");
        if ((s.Parts & TablePart.ThisRow) != 0) items.Add(polish ? "[#Ten wiersz]" : "[#This Row]");
        if (s.FirstColumn is { } first) items.Add("[" + Escape(first) + "]" + (s.LastColumn is { } last ? ":[" + Escape(last) + "]" : ""));
        if (items.Count == 1 && s.LastColumn is null) sb.Append(items[0], 1, items[0].Length - 2);
        else sb.AppendJoin(',', items);
        sb.Append(']');

        static string Escape(string v)
        {
            var r = new StringBuilder(v.Length);
            foreach (var c in v)
            {
                if (c is '[' or ']' or '#' or '\'') r.Append('\'');
                r.Append(c);
            }
            return r.ToString();
        }
    }
}
