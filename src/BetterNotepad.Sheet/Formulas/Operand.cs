namespace BetterNotepad.Sheet.Formulas;

/// <summary>A block of cells on one sheet.</summary>
internal readonly record struct Area(int Sheet, CellRange Range);

/// <summary>A reference as a value: one block, or several (union, 3-D).</summary>
internal sealed class RefValue(params Area[] areas)
{
    public Area[] Areas { get; } = areas;
    public bool IsSingleCell => Areas.Length == 1 && Areas[0].Range.IsSingle;
}

/// <summary>
/// What OFFSET and INDIRECT give for arrays of numbers or addresses: a reference (or an error) for each. A cell cannot show it, but
/// SUBTOTAL, SUMIF or N work on one after another: SUMPRODUCT(SUBTOTAL(3,OFFSET(A2,ROW(A2:A9)-2,0))*…) counts what a filter lets through.
/// </summary>
internal sealed class RefGrid(Operand[,] cells)
{
    public Operand[,] Cells { get; } = cells;
}

/// <summary>HSTACK(SUM,COUNT): several functions for GROUPBY and PIVOTBY, side by side or below each other, perhaps with names for their headings.</summary>
internal sealed record FunctionList(Lambda[] Items, bool Down, string[]? Names = null);

/// <summary>Names bound by LET and LAMBDA.</summary>
internal sealed class Scope(string name, Operand value, Scope? parent)
{
    public string Name { get; } = name;
    public Operand Value { get; } = value;
    public Scope? Parent { get; } = parent;
}

/// <summary>A LAMBDA value with what was bound where it was written.</summary>
internal sealed record Lambda(string[] Parameters, Node Body, Scope? Scope)
{
    /// <summary>How many parameters must be given; the rest was written in brackets.</summary>
    public int Required { get; init; }
    /// <summary>Written in a name of the whole workbook: the names in it are those of the workbook.</summary>
    public bool OfBook { get; init; }
    /// <summary>A built-in function passed by its name instead of a body.</summary>
    public FunctionDef? BuiltIn { get; init; }
}

/// <summary>What an expression gives: a value (possibly an array), a reference or a function.</summary>
internal readonly struct Operand
{
    public readonly CellValue Value;
    private readonly object? _extra;

    public Operand(CellValue value) => Value = value;
    public Operand(RefValue reference) => _extra = reference;
    public Operand(Lambda lambda) => _extra = lambda;
    public Operand(RefGrid grid) => _extra = grid;
    /// <summary>A cell shows such a list as #CALC!.</summary>
    public Operand(FunctionList functions)
    {
        _extra = functions;
        Value = CellValue.Of(CellError.Calc);
    }

    private Operand(object marker) => _extra = marker;

    /// <summary>An argument left empty between separators: "IF(A1,,2)". Reads as an empty value.</summary>
    public static readonly Operand Missing = new((object)"missing");

    public bool IsMissing => ReferenceEquals(_extra, Missing._extra);

    public RefValue? Ref => _extra as RefValue;
    public Lambda? Lambda => _extra as Lambda;
    public RefGrid? Grid => _extra as RefGrid;
    public FunctionList? Functions => _extra as FunctionList;

    public static implicit operator Operand(CellValue v) => new(v);
    public static implicit operator Operand(double v) => new(CellValue.Of(v));
    public static implicit operator Operand(string v) => new(CellValue.Of(v));
    public static implicit operator Operand(bool v) => new(CellValue.Of(v));
    public static implicit operator Operand(CellError v) => new(CellValue.Of(v));
    public static implicit operator Operand(CellValue[,] v) => new(CellValue.Of(v));
}

/// <summary>Ends an evaluation with an error value.</summary>
internal sealed class EvalError(CellError error) : Exception
{
    public CellError Error { get; } = error;
}
