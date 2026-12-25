namespace BetterNotepad.Sheet.Formulas;

/// <summary>How formulas are written for one user: separators and the language of function, boolean and error names.</summary>
public sealed record FormulaLocale(bool Polish, char ArgumentSeparator, char DecimalSeparator, char ArrayColumnSeparator, char ArrayRowSeparator)
{
    /// <summary>The form stored in files.</summary>
    public static FormulaLocale English { get; } = new(false, ',', '.', ',', ';');

    public static FormulaLocale PolishDefault { get; } = new(true, ';', ',', '\\', ';');

    /// <summary>A locale for a language with the user's separators.</summary>
    public static FormulaLocale For(bool polish, bool decimalComma) => new(polish, decimalComma ? ';' : ',', decimalComma ? ',' : '.', decimalComma ? '\\' : ',', ';');
}
