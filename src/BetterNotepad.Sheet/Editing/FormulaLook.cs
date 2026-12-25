using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet;

/// <summary>
/// The number format a cell takes from the formula typed into it, as in Excel: sums of money are money, dates stay dates, a payment is
/// money, a rate a percentage. Beyond Excel money times a number stays money, and dates that functions give are shown as dates.
/// </summary>
public sealed partial class WorkbookEditor
{
    private CellStyle? FormatFor(Worksheet s, int row, string formula)
    {
        Node tree;
        try
        {
            tree = Parser.Parse(formula, Tokenizer.Tokenize(formula), 0, 0, FormulaLocale.English);
        }
        catch (FormulaException)
        {
            return null;
        }
        return LookOf(tree, s, row, 0);
    }

    private CellStyle Known(int id) => WithBuiltIn(CellStyle.Default, id);

    private FormatCategory KindOf(CellStyle? look) => look is null ? FormatCategory.General : NumberFormats.Get(_book.Styles.CodeOf(look)).Category;

    private CellStyle? LookOf(Node node, Worksheet s, int row, int depth)
    {
        if (depth > 40) return null;
        CellStyle? Of(Node n) => LookOf(n, s, row, depth + 1);
        switch (node)
        {
            case ParenNode p: return Of(p.Inner);
            case UnaryNode { Operator: not '%' } u: return Of(u.Operand);
            case RefNode { Ref: { Book: null, Kind: RefKind.Cell or RefKind.Range } r }: return (r.Sheet is { } n ? _book.Sheet(n) : s) is { State: LoadState.Ready } on ? At(on, r.A.Row, r.A.Column) : null;
            case StructuredNode { Parts: TablePart.None or TablePart.ThisRow, FirstColumn: { } name } t:
                Worksheet? home = s;
                if ((t.Table is null ? s.Tables.IndexOf(x => row >= x.Range.Top && row <= x.Range.Bottom) is >= 0 and var i ? s.Tables[i] : null : _book.Table(t.Table, out home)) is not { } table || home is null) return null;
                var column = table.Columns.IndexOf(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));
                return column < 0 ? null : At(home, t.Parts == TablePart.ThisRow ? row : table.Body.Top, table.Range.Left + column);
            case BinaryNode { Operator: "+" or "-" } b:
                CellStyle? left = Of(b.Left), right = Of(b.Right);
                // the difference of two days is a number of days
                return b.Operator == "-" && KindOf(left) == FormatCategory.Date && KindOf(right) == FormatCategory.Date ? null : left ?? right;
            case BinaryNode { Operator: "*" or "/" } b:
                CellStyle? x = Of(b.Left), y = Of(b.Right);
                bool money = IsMoney(x), other = IsMoney(y);
                return money && !other ? x : other && !money && b.Operator == "*" ? y : null;
            case CallNode c: return Call(c);
            default: return null;
        }

        bool IsMoney(CellStyle? look) => KindOf(look) is FormatCategory.Currency or FormatCategory.Accounting;

        CellStyle? At(Worksheet on, int r, int c) => on.Style(r, c) is var style && KindOf(style) is not (FormatCategory.General or FormatCategory.Text) ? style : null;

        CellStyle? Call(CallNode c)
        {
            CellStyle? Argument(int i) => i < c.Arguments.Length ? Of(c.Arguments[i]) : null;
            switch (c.Function?.Name)
            {
                case "SUM" or "AVERAGE" or "MAX" or "MIN" or "MEDIAN" or "ROUND" or "ROUNDUP" or "ROUNDDOWN" or "INT" or "TRUNC" or "MOD" or "ABS" or "LARGE" or "SMALL" or "SUMIFS" or "AVERAGEIFS" or "MAXIFS" or "MINIFS" or "IFERROR" or "IFNA" or "SINGLE": return Argument(0);
                case "SUBTOTAL": return Argument(1);
                case "AGGREGATE": return Argument(2);
                case "SUMIF" or "AVERAGEIF": return Argument(c.Arguments.Length > 2 ? 2 : 0);
                case "IF" when c.Arguments.Length == 3: return Argument(1) is { } yes && Argument(2) is { } no && (yes.NumberFormat, yes.BuiltInFormat) == (no.NumberFormat, no.BuiltInFormat) ? yes : null;
                case "XLOOKUP": return Found(2, 0);
                case "INDEX": return Found(0, Literal(2) ?? 1);
                case "VLOOKUP": return Found(1, Literal(2) ?? 0);
                case "PMT" or "PV" or "FV" or "NPV" or "IPMT" or "PPMT" or "SLN" or "SYD" or "DB" or "DDB" or "VDB": return Known(8);
                case "RATE" or "IRR" or "MIRR": return Known(9);
                case "TODAY" or "DATE" or "EDATE" or "EOMONTH" or "WORKDAY" or "WORKDAY.INTL" or "DATEVALUE": return Known(14);
                case "NOW": return Known(22);
                case "TIME": return Known(18);
                default: return null;
            }

            int? Literal(int i) => i < c.Arguments.Length && c.Arguments[i] is NumberNode { Value: >= 1 and <= CellRef.MaxColumns } n ? (int)n.Value : null;

            // what is looked up lies below a heading: the first number of the column tells
            CellStyle? Found(int argument, int column)
            {
                if (argument >= c.Arguments.Length || c.Arguments[argument] is not RefNode { Ref: { Book: null, LastSheet: null, Kind: RefKind.Range or RefKind.Columns } r } || (r.Sheet is { } n ? _book.Sheet(n) : s) is not { State: LoadState.Ready } on) return null;
                var at = r.A.Column + Math.Max(0, column - 1);
                if (at > r.B.Column) return null;
                int from = r.Kind == RefKind.Columns ? 0 : r.A.Row, to = r.Kind == RefKind.Columns ? CellRef.MaxRows - 1 : r.B.Row;
                for (int y = on.Store.NextRow(from), left = 50; y >= 0 && y <= to && left > 0; y = on.Store.NextRow(y + 1), left--)
                    if (on.Value(y, at).Kind == ValueKind.Number) return At(on, y, at);
                return null;
            }
        }
    }
}
