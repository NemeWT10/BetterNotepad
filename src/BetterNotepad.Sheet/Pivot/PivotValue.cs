namespace BetterNotepad.Sheet.Pivots;

public enum PivotValueKind : byte { Blank, Number, Date, Text, Bool, Error }

/// <summary>A value of a source column as the cache of a pivot table keeps it: unlike a cell it knows whether a number is a date.</summary>
public readonly record struct PivotValue
{
    private PivotValue(PivotValueKind kind, double number, string? text) => (Kind, Number, _text) = (kind, number, text);

    private readonly string? _text;

    public PivotValueKind Kind { get; }
    /// <summary>The number; days since 1900 (or 1904) of a date, 1 / 0 of true / false, the code of an error.</summary>
    public double Number { get; }
    public string Text => _text ?? "";
    public CellError Error => (CellError)(byte)Number;

    public static PivotValue Blank => default;
    public static PivotValue Of(double v) => new(PivotValueKind.Number, v + 0.0, null);
    public static PivotValue Date(double serial) => new(PivotValueKind.Date, serial, null);
    public static PivotValue Of(string v) => new(PivotValueKind.Text, 0, v);
    public static PivotValue Of(bool v) => new(PivotValueKind.Bool, v ? 1 : 0, null);
    public static PivotValue Of(CellError e) => new(PivotValueKind.Error, (double)e, null);

    public static PivotValue Of(in CellValue v, bool date) => v.Kind switch
    {
        ValueKind.Number => date ? Date(v.Number) : Of(v.Number), ValueKind.Text => Of(v.Text), ValueKind.Bool => Of(v.Bool), ValueKind.Error => Of(v.Error), _ => default,
    };

    /// <summary>As a cell holds it.</summary>
    public CellValue Cell => Kind switch
    {
        PivotValueKind.Number or PivotValueKind.Date => CellValue.Of(Number), PivotValueKind.Text => CellValue.Of(Text), PivotValueKind.Bool => CellValue.Of(Number != 0), PivotValueKind.Error => CellValue.Of(Error), _ => default,
    };

    public bool IsNumeric => Kind is PivotValueKind.Number or PivotValueKind.Date;
}
