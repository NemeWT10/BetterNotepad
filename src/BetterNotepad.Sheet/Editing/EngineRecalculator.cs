using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Editing;

/// <summary>The formula engine behind <see cref="IRecalculator"/>. A changed structure only drops it: the next edit reads the dependencies again.</summary>
internal sealed class EngineRecalculator(Workbook book) : IRecalculator
{
    private CalcEngine? _engine;

    public CalcEngine Engine => _engine ??= new CalcEngine(book, new CalcOptions
    {
        DecimalSeparator = book.Culture.DecimalSeparator is [var c, ..] ? c : '.', Polish = book.Culture.PolishTerms, AnsiCodePage = book.Culture.AnsiCodePage, FileName = book.FileName,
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
        "TEXTSPLIT", "MMULT", "MINVERSE", "MUNIT", "FREQUENCY", "LINEST", "LOGEST", "TREND", "GROWTH", "MODE.MULT", "MAP", "SCAN", "BYROW", "BYCOL", "MAKEARRAY",
    };

    private static readonly HashSet<string> ByResult = new(StringComparer.OrdinalIgnoreCase)
    {
        "INDEX", "OFFSET", "INDIRECT", "CHOOSE", "IF", "IFS", "IFERROR", "IFNA", "SWITCH", "XLOOKUP", "LET", "LAMBDA", "REDUCE", "REGEXEXTRACT", "ANCHORARRAY",
    };

    public static Result Of(string formula)
    {
        try
        {
            return Of(Parser.Parse(formula, Tokenizer.Tokenize(formula), 0, 0, FormulaLocale.English));
        }
        catch (FormulaException)
        {
            return Result.Single;
        }
    }

    private static Result Of(Node n) => n switch
    {
        ArrayNode => Result.Array,
        RefNode r => r.Ref.Kind is RefKind.Cell or RefKind.Invalid ? Result.Single : Result.Array,
        StructuredNode s => s.Parts.HasFlag(TablePart.ThisRow) && s.LastColumn is null ? Result.Single : Result.Array,
        NameNode or InvokeNode => Result.ByResult,
        ParenNode p => Of(p.Inner),
        UnaryNode { Operator: '@' } => Result.Single,
        UnaryNode { Operator: '#' } => Result.Array,
        UnaryNode u => Of(u.Operand),
        BinaryNode { Operator: ":" or " " or "," } => Result.Array,
        BinaryNode b => Max(Of(b.Left), Of(b.Right)),
        CallNode c => Call(c),
        _ => Result.Single,
    };

    private static Result Call(CallNode c)
    {
        var name = c.Function?.Name ?? Parser.StripPrefix(c.Name);
        if (Arrays.Contains(name)) return Result.Array;
        if (name.Equals("SINGLE", StringComparison.OrdinalIgnoreCase)) return Result.Single;
        if (ByResult.Contains(name) || c.Function is null) return Result.ByResult;
        // a range where the function wants one value makes it work on every cell of the range
        var result = Result.Single;
        var spec = c.Function.Spec;
        for (var i = 0; i < c.Arguments.Length; i++)
            if (spec[Math.Min(i, spec.Length - 1)] == 'S') result = Max(result, Of(c.Arguments[i]));
        return result;
    }

    private static Result Max(Result a, Result b) => a > b ? a : b;
}
