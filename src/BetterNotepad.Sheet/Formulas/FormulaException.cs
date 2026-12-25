namespace BetterNotepad.Sheet.Formulas;

/// <summary>Why a formula cannot be read; the editor words it in the user's language.</summary>
public enum FormulaError { Empty, UnexpectedToken, UnexpectedEnd, MissingParenthesis, MissingBrace, UnclosedText, ExpectedOperand, BadArray, TooFewArguments, TooManyArguments, TooLong, BadStructuredReference }

/// <summary>A formula that does not parse, with the place of the problem.</summary>
public sealed class FormulaException(FormulaError code, int position, string? detail = null)
    : Exception($"{code} at {position}{(detail is null ? "" : ": " + detail)}")
{
    public FormulaError Code { get; } = code;
    public int Position { get; } = position;
    /// <summary>The function name or token in question.</summary>
    public string? Detail { get; } = detail;
}
