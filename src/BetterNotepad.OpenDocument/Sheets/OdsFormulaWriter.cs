using System.Text;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// Turns formulas of a workbook into OpenFormula: "SUM(A1:B2,1)" → "of:=SUM([.A1:.B2];1)". What OpenFormula has no words for — columns of
/// tables — becomes the cells it stands for. Null when the formula cannot be read.
/// </summary>
/// <param name="link">The address of another file by its number in formulas ("1"); null when it is not known.</param>
internal sealed class OdsFormulaWriter(Workbook book, Func<string, string?> link)
{
    private string _s = "";
    private List<Token> _tokens = [];
    private int _i, _row, _column, _sheet, _depth;

    private sealed class Unknown : Exception;

    /// <param name="formula">Without "=", in the form of the file.</param>
    /// <param name="row">The cell it stands in: "this row" of a table counts from there.</param>
    public string? Write(string formula, Worksheet sheet, int row, int column) => Bare(formula, sheet, row, column) is { } f ? "of:=" + f : null;

    /// <summary>The same without the mark in front, for conditions.</summary>
    public string? Bare(string formula, Worksheet sheet, int row, int column)
    {
        _tokens = Tokenizer.Tokenize(formula);
        (_s, _i, _row, _column, _sheet, _depth) = (formula, 0, row, column, sheet.Index, 0);
        try
        {
            var result = Expression(false);
            return _i == _tokens.Count && result.Length > 0 ? result : null;
        }
        catch (Unknown)
        {
            return null;
        }
    }

    private static bool Ends(TokenKind k) => k is TokenKind.Reference or TokenKind.Name or TokenKind.Structured or TokenKind.CloseParen;

    private static bool Starts(TokenKind k) => k is TokenKind.Reference or TokenKind.Name or TokenKind.Structured or TokenKind.OpenParen or TokenKind.Function;

    /// <summary>Up to the end, or to a separator or parenthesis that belongs to the caller.</summary>
    private string Expression(bool inArguments)
    {
        if (++_depth > 200) throw new Unknown();
        var sb = new StringBuilder();
        for (; _i < _tokens.Count; _i++)
        {
            var t = _tokens[_i];
            switch (t.Kind)
            {
                case TokenKind.CloseParen:
                case TokenKind.ArgumentSeparator when inArguments:
                    _depth--;
                    return sb.ToString();
                // in plain parentheses a comma joins areas
                case TokenKind.ArgumentSeparator: sb.Append('~'); break;
                case TokenKind.Whitespace when _i > 0 && _i + 1 < _tokens.Count && Ends(_tokens[_i - 1].Kind) && Starts(_tokens[_i + 1].Kind): sb.Append('!'); break;
                case TokenKind.Whitespace: sb.Append(t.In(_s)); break;
                case TokenKind.OpenParen:
                    _i++;
                    sb.Append('(').Append(Expression(false)).Append(')');
                    if (_i >= _tokens.Count) throw new Unknown();
                    break;
                case TokenKind.Function: sb.Append(Call(t.In(_s))); break;
                case TokenKind.Reference: sb.Append(Reference(t.Ref!)); break;
                case TokenKind.Structured when _i + 2 < _tokens.Count && _tokens[_i + 1] is { Kind: TokenKind.Operator or TokenKind.Unknown } mark && mark.In(_s) == "!" && _tokens[_i + 2].Kind == TokenKind.Name && link(t.In(_s).Trim('[', ']')) is { } file:
                    sb.Append('\'').Append(file.Replace("'", "''")).Append("'#").Append(_tokens[_i + 2].In(_s));
                    _i += 2;
                    break;
                case TokenKind.Structured: sb.Append(Table(t)); break;
                case TokenKind.Name:
                {
                    var name = t.In(_s);
                    // a name of a sheet or of another file
                    if (name.LastIndexOf('!') is >= 0 and var mark)
                    {
                        var place = name[..mark].Trim('\'').Replace("''", "'");
                        name = place is ['[', .., ']'] ? $"'{(link(place.Trim('[', ']')) ?? throw new Unknown()).Replace("'", "''")}'#{name[(mark + 1)..]}" : $"{Quoted(place)}.{name[(mark + 1)..]}";
                    }
                    sb.Append(name);
                    break;
                }
                case TokenKind.OpenBrace or TokenKind.CloseBrace: sb.Append(t.In(_s)); break;
                case TokenKind.ArrayColumnSeparator: sb.Append(';'); break;
                case TokenKind.ArrayRowSeparator: sb.Append('|'); break;
                case TokenKind.Unknown: throw new Unknown();
                default: sb.Append(t.In(_s)); break;
            }
        }
        _depth--;
        return sb.ToString();
    }

    private string Call(string name)
    {
        _i++;
        while (_i < _tokens.Count && _tokens[_i].Kind == TokenKind.Whitespace) _i++;
        if (_i >= _tokens.Count || _tokens[_i].Kind != TokenKind.OpenParen) throw new Unknown();
        _i++;
        var arguments = new List<string>();
        while (true)
        {
            var one = Expression(true);
            if (_i >= _tokens.Count) throw new Unknown();
            var last = _tokens[_i].Kind == TokenKind.CloseParen;
            if (!last || arguments.Count > 0 || one.Trim().Length > 0) arguments.Add(one);
            if (last) break;
            _i++;
        }
        var bare = name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? name[6..] : name;
        // "cumulative" stands at the end there
        if (bare.Equals("BETA.DIST", StringComparison.OrdinalIgnoreCase) && arguments.Count is >= 4 and <= 6)
            return $"BETADIST({string.Join(';', [arguments[0], arguments[1], arguments[2], arguments.Count > 4 ? arguments[4] : "0", arguments.Count > 5 ? arguments[5] : "1", arguments[3]])})";
        return OdsNames.ToOpenFormula(name) + "(" + string.Join(';', arguments) + ")";
    }

    // ───────────── places ─────────────

    private string Reference(RefInfo r)
    {
        if (r.Kind == RefKind.Invalid) return "[.#REF!]";
        var file = "";
        if (r.Book is { Length: > 0 } number)
        {
            if (r.Sheet is null || link(number.Trim('[', ']')) is not { } address) throw new Unknown();
            file = "'" + address.Replace("'", "''") + "'#";
        }
        var a = r.A;
        var b = r.B;
        switch (r.Kind)
        {
            // whole columns and rows from edge to edge: every program reads that
            case RefKind.Columns: (a, b) = (a with { Row = 0, RowAbsolute = true }, b with { Row = CellRef.MaxRows - 1, RowAbsolute = true }); break;
            case RefKind.Rows: (a, b) = (a with { Column = 0, ColumnAbsolute = true }, b with { Column = CellRef.MaxColumns - 1, ColumnAbsolute = true }); break;
        }
        var first = $"{file}{SheetPrefix(r.Sheet)}.{Corner(a)}";
        if (r.Kind == RefKind.Cell && r.LastSheet is null) return $"[{first}]";
        return $"[{first}:{SheetPrefix(r.LastSheet)}.{Corner(r.Kind == RefKind.Cell ? a : b)}]";
    }

    private static string SheetPrefix(string? sheet) => sheet is null ? "" : "$" + Quoted(sheet);

    private static string Corner(RefPart p) => $"{(p.ColumnAbsolute ? "$" : "")}{OdsReference.ColumnName(p.Column)}{(p.RowAbsolute ? "$" : "")}{p.Row + 1}";

    public static string Quoted(string sheet) => sheet.Length > 0 && !char.IsAsciiDigit(sheet[0]) && sheet.All(static c => char.IsLetterOrDigit(c) || c == '_') ? sheet : "'" + sheet.Replace("'", "''") + "'";

    /// <summary>A range as attributes name it: "Sheet1.A1:Sheet1.B2".</summary>
    public static string Address(string sheet, CellRange r)
    {
        var s = Quoted(sheet);
        return r.IsSingle ? $"{s}.{Cell(r.Top, r.Left)}" : $"{s}.{Cell(r.Top, r.Left)}:{s}.{Cell(r.Bottom, r.Right)}";
    }

    public static string Cell(int row, int column) => OdsReference.Area(row, column, row, column);

    private string Table(Token t)
    {
        StructuredNode node;
        try
        {
            node = Parser.Structured(t.In(_s), t.Start);
        }
        catch (Exception e) when (e is not Unknown)
        {
            throw new Unknown();
        }
        ICellSource source = book;
        var table = node.Table is { } name ? source.TableByName(name) : book.Sheets[_sheet].TableAt(_row, _column) is { } own ? source.TableByName(own.Name) : null;
        if (table is null || Evaluator.TableArea(table, node, _row) is not { } area) return "[.#REF!]";
        var thisRow = (node.Parts & TablePart.ThisRow) != 0;
        var r = area.Range;
        var prefix = area.Sheet == _sheet ? "" : SheetPrefix(source.SheetName(area.Sheet));
        string Of(int row, int column) => $"${OdsReference.ColumnName(column)}{(thisRow ? "" : "$")}{row + 1}";
        return r.IsSingle ? $"[{prefix}.{Of(r.Top, r.Left)}]" : $"[{prefix}.{Of(r.Top, r.Left)}:.{Of(r.Bottom, r.Right)}]";
    }
}
