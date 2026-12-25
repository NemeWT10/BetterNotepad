namespace BetterNotepad.Sheet.Formulas;

/// <summary>A node of a parsed formula. Relative parts of references are stored as offsets from the formula's cell, so filled formulas share one tree.</summary>
public abstract record Node;

public sealed record NumberNode(double Value) : Node;

public sealed record TextNode(string Value) : Node;

public sealed record BoolNode(bool Value) : Node;

public sealed record ErrorNode(CellError Error) : Node;

/// <summary>An argument left out ("IF(A1,,2)").</summary>
public sealed record MissingNode : Node
{
    public static MissingNode Instance { get; } = new();
}

public sealed record RefNode(RefInfo Ref) : Node;

public sealed record NameNode(string? Sheet, string Name) : Node
{
    /// <summary>A parameter of LAMBDA written in brackets: it may be left out.</summary>
    public bool Optional { get; init; }
}

/// <summary>Parts of a table a structured reference picks.</summary>
[Flags]
public enum TablePart : byte { None = 0, All = 1, Data = 2, Headers = 4, Totals = 8, ThisRow = 16 }

public sealed record StructuredNode(string? Table, TablePart Parts, string? FirstColumn, string? LastColumn) : Node;

public sealed record ArrayNode(CellValue[,] Values) : Node;

/// <summary>Unary "-", "+", "@", "%" (postfix) and "#" (spill, postfix).</summary>
public sealed record UnaryNode(char Operator, Node Operand) : Node;

/// <summary>Operators: + - * / ^ &amp; = &lt;&gt; &lt; &gt; &lt;= &gt;= : (range) " " (intersection) , (union).</summary>
public sealed record BinaryNode(string Operator, Node Left, Node Right) : Node
{
    /// <summary>The operator's first character with its second one, if any, in the upper half: cheaper to branch on than text.</summary>
    internal readonly int Code = Operator.Length == 1 ? Operator[0] : Operator[0] | Operator[1] << 16;

    internal const int LessEqual = '<' | '=' << 16, GreaterEqual = '>' | '=' << 16, NotEqual = '<' | '>' << 16;

    /// <summary>Joins cells (":", " ", ","), not values.</summary>
    internal bool OnReferences => Code is ':' or ' ' or ',';
}

public sealed record CallNode(string Name, Node[] Arguments) : Node
{
    internal FunctionDef? Function { get; init; }
}

/// <summary>A call of what an expression gives: "LAMBDA(x, x+1)(2)".</summary>
public sealed record InvokeNode(Node Target, Node[] Arguments) : Node;

public sealed record ParenNode(Node Inner) : Node;
