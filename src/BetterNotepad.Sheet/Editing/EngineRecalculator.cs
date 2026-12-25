using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Editing;

/// <summary>The formula engine behind <see cref="IRecalculator"/>. A changed structure only drops it: the next edit reads the dependencies again.</summary>
internal sealed class EngineRecalculator(Workbook book) : IRecalculator
{
    private CalcEngine? _engine;

    public CalcEngine Engine => _engine ??= EngineFor(book, book);

    /// <summary>An engine with the workbook's settings over its cells, or over other values in them.</summary>
    internal static CalcEngine EngineFor(ICellSource cells, Workbook book) => new(cells, new CalcOptions
    {
        DecimalSeparator = book.Culture.DecimalSeparator is [var c, ..] ? c : '.', Polish = book.Culture.PolishTerms, SpaceGroups = book.Culture.GroupSeparator == " ", AnsiCodePage = book.Culture.AnsiCodePage, FileName = book.FileName,
    });

    public void Recalculate(IReadOnlyList<(int Sheet, CellRange Range)> changed)
    {
        foreach (var (sheet, r) in changed)
        {
            if (r.IsSingle) Engine.CellChanged(sheet, r.Top, r.Left);
            else Engine.RangeChanged(sheet, r);
        }
        Engine.Recalculate();
    }

    public void Reset() => _engine = null;

    public void RecalculateAll() => Engine.RecalculateAll();

    public CellValue Evaluate(string formula, int sheet, CellRef origin, CellRef at, bool asArray = false) => Engine.Evaluate(formula, sheet, at.Row, at.Column, asArray, origin.Row, origin.Column);
}

/// <summary>What a typed formula can give: Excel writes one that can only give a single value like in old files, others as dynamic arrays.</summary>
internal static class SpillAnalysis
{
    public enum Result : byte { Single, ByResult, Array }

    private static readonly HashSet<string> Arrays = new(StringComparer.OrdinalIgnoreCase)
    {
        "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TRANSPOSE", "TAKE", "DROP", "CHOOSEROWS", "CHOOSECOLS", "VSTACK", "HSTACK", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "TRIMRANGE",
        "TEXTSPLIT", "MMULT", "MINVERSE", "MUNIT", "FREQUENCY", "LINEST", "LOGEST", "TREND", "GROWTH", "MODE.MULT", "MAP", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "GROUPBY", "PIVOTBY", "FILTERXML", "FORECAST.ETS.STAT",
    };

    private static readonly HashSet<string> ByResult = new(StringComparer.OrdinalIgnoreCase) { "INDIRECT", "IFS", "SWITCH", "LET", "LAMBDA", "REDUCE", "REGEXEXTRACT" };

    /// <summary>
    /// Whether Excel computes a typed formula as a dynamic one: because its result may take several cells, or because on the way whole ranges are
    /// computed with ("SUM(A1:A3*B1:B3)"), which an ordinary formula of old would do only for the cell of its own row.
    /// </summary>
    public static bool IsDynamic(string formula)
    {
        try
        {
            var spreads = false;
            return Of(Parser.Parse(formula, Tokenizer.Tokenize(formula), 0, 0, FormulaLocale.English), ref spreads) != Result.Single || spreads;
        }
        catch (FormulaException)
        {
            return false;
        }
    }

    /// <summary>What a part of a formula gives. <paramref name="spreads"/> is set when several values stand where one is meant.</summary>
    private static Result Of(Node n, ref bool spreads)
    {
        switch (n)
        {
            case ArrayNode: return Result.Array;
            case RefNode r: return r.Ref.Kind is RefKind.Cell or RefKind.Invalid && r.Ref.LastSheet is null ? Result.Single : Result.Array;
            case StructuredNode s: return s.Parts.HasFlag(TablePart.ThisRow) && s.LastColumn is null ? Result.Single : Result.Array;
            case NameNode: return Result.ByResult;
            case ParenNode p: return Of(p.Inner, ref spreads);
            case UnaryNode { Operator: '@' } u:
                Of(u.Operand, ref spreads);
                return Result.Single;
            case UnaryNode { Operator: '#' }: return Result.Array;
            case UnaryNode u: return Single(u.Operand, ref spreads);
            case BinaryNode { Operator: ":" or " " or "," } b:
                Of(b.Left, ref spreads);
                Of(b.Right, ref spreads);
                return Result.Array;
            case BinaryNode b: return Max(Single(b.Left, ref spreads), Single(b.Right, ref spreads));
            case CallNode c: return Call(c, ref spreads);
            default:
                foreach (var child in FormulaText.Children(n)) Of(child, ref spreads);
                return n is InvokeNode ? Result.ByResult : Result.Single;
        }
    }

    /// <summary>A part that stands for one value.</summary>
    private static Result Single(Node n, ref bool spreads)
    {
        var r = Of(n, ref spreads);
        spreads |= r != Result.Single;
        return r;
    }

    private static Result Call(CallNode c, ref bool spreads)
    {
        var name = c.Function?.Name ?? Parser.StripPrefix(c.Name).ToUpperInvariant();
        var a = c.Arguments;
        var result = Result.Single;
        switch (name)
        {
            case "SINGLE":
                foreach (var x in a) Of(x, ref spreads);
                return Result.Single;
            case "ANCHORARRAY": return Result.Array;
            case "IF" or "CHOOSE":
                if (a.Length == 0) return Result.Single;
                // CHOOSE({1,2},…) puts columns together, also in formulas of old.
                if (!(name == "CHOOSE" && a[0] is ArrayNode)) result = Single(a[0], ref spreads);
                else result = Result.Array;
                for (var i = 1; i < a.Length; i++) result = Max(result, Of(a[i], ref spreads));
                return result;
            case "IFERROR" or "IFNA":
                foreach (var x in a) result = Max(result, Single(x, ref spreads));
                return result;
            case "ROW" or "COLUMN" or "TYPE" or "CELL" when a.Length > 0:
                return Single(a[^1], ref spreads);
            case "INDEX" when a.Length > 1:
                // Only with fixed numbers it is known to be one cell.
                result = Of(a[0], ref spreads) == Result.Array && a[0] is RefNode or StructuredNode ? Result.Single : Result.ByResult;
                for (var i = 1; i < a.Length; i++)
                {
                    result = Max(result, Single(a[i], ref spreads));
                    if (a[i] is not NumberNode { Value: > 0 }) result = Max(result, Result.ByResult);
                }
                return result;
            case "OFFSET" when a.Length > 0:
                result = Of(a[0], ref spreads);
                for (var i = 1; i < a.Length; i++) result = Max(result, Single(a[i], ref spreads));
                return a.Length > 3 ? Result.Array : result;
            case "XLOOKUP" when a.Length > 2:
                result = Single(a[0], ref spreads);
                Of(a[1], ref spreads);
                var from = Of(a[2], ref spreads);
                for (var i = 3; i < a.Length; i++) Of(a[i], ref spreads);
                return IsLine(a[1], out var down) && IsLine(a[2], out var alsoDown) && down == alsoDown ? result : Max(result, from == Result.Single ? Result.Single : Result.ByResult);
        }
        for (var i = 0; i < a.Length; i++)
            if (c.Function is { } f && f.Lazy is null && f.IsSingleAt(i)) result = Max(result, Single(a[i], ref spreads));
            else Of(a[i], ref spreads);
        // Written for one cell TRANSPOSE never gave more than its first value.
        spreads |= name == "TRANSPOSE";
        if (Arrays.Contains(name)) return Result.Array;
        return ByResult.Contains(name) || c.Function is null ? Result.ByResult : result;
    }

    /// <summary>One row or one column of cells.</summary>
    private static bool IsLine(Node n, out bool down)
    {
        down = false;
        if (n is StructuredNode { FirstColumn: not null, LastColumn: null } s && !s.Parts.HasFlag(TablePart.ThisRow)) return down = true;
        if (n is not RefNode { Ref: { LastSheet: null } r }) return false;
        down = r.Kind == RefKind.Columns ? r.A.Column == r.B.Column : r.Kind == RefKind.Range && r.A.Column == r.B.Column;
        return down || r.Kind == RefKind.Range && r.A.Row == r.B.Row || r.Kind == RefKind.Rows && r.A.Row == r.B.Row;
    }

    private static Result Max(Result a, Result b) => a > b ? a : b;
}
