namespace BetterNotepad.Sheet.Formulas;

/// <summary>A block of cells on one sheet.</summary>
internal readonly record struct Area(int Sheet, CellRange Range);

/// <summary>A reference as a value: one block, or several (union, 3-D).</summary>
internal sealed class RefValue(params Area[] areas)
{
    public Area[] Areas { get; } = areas;
    public bool IsSingleCell => Areas.Length == 1 && Areas[0].Range.IsSingle;
}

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

    private Operand(object marker) => _extra = marker;

    /// <summary>An argument left empty between separators: "IF(A1,,2)". Reads as an empty value.</summary>
    public static readonly Operand Missing = new((object)"missing");

    public bool IsMissing => ReferenceEquals(_extra, Missing._extra);

    public RefValue? Ref => _extra as RefValue;
    public Lambda? Lambda => _extra as Lambda;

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
