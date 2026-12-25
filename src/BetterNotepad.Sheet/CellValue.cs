using System.Globalization;

namespace BetterNotepad.Sheet;

public enum ValueKind : byte { Empty, Number, Text, Bool, Error, Array }

/// <summary>Excel's error values.</summary>
public enum CellError : byte { Null, Div0, Value, Ref, Name, Num, NA, GettingData, Spill, Calc }

/// <summary>A value a cell holds or a formula gives. Dates are numbers (days since 1900), as in Excel.</summary>
public readonly struct CellValue : IEquatable<CellValue>
{
    private readonly double _number;
    private readonly object? _ref;

    private CellValue(ValueKind kind, double number, object? reference)
    {
        Kind = kind;
        _number = number;
        _ref = reference;
    }

    public ValueKind Kind { get; }

    public static CellValue Empty => default;
    public static CellValue True { get; } = new(ValueKind.Bool, 1, null);
    public static CellValue False { get; } = new(ValueKind.Bool, 0, null);

    /// <summary>A number; what is none becomes #NUM!, and -0 becomes 0.</summary>
    public static CellValue Of(double v) => double.IsFinite(v) ? new(ValueKind.Number, v + 0.0, null) : Of(CellError.Num);
    public static CellValue Of(string v) => new(ValueKind.Text, 0, v);
    public static CellValue Of(bool v) => v ? True : False;
    public static CellValue Of(CellError e) => new(ValueKind.Error, (double)e, null);
    /// <summary>Rows × columns; an array inside an array is not allowed.</summary>
    public static CellValue Of(CellValue[,] v) => new(ValueKind.Array, 0, v);

    public double Number => _number;
    public string Text => (string)_ref!;
    public bool Bool => _number != 0;
    public CellError Error => (CellError)(byte)_number;
    public CellValue[,] Array => (CellValue[,])_ref!;
    public bool IsError => Kind == ValueKind.Error;
    public bool IsEmpty => Kind == ValueKind.Empty;

    public bool Equals(CellValue o) => Kind == o.Kind && _number.Equals(o._number) && Equals(_ref, o._ref);
    public override bool Equals(object? obj) => obj is CellValue v && Equals(v);
    public override int GetHashCode() => HashCode.Combine(Kind, _number, _ref);
    public static bool operator ==(CellValue a, CellValue b) => a.Equals(b);
    public static bool operator !=(CellValue a, CellValue b) => !a.Equals(b);

    /// <summary>For debugging and tests; what a cell shows comes from its number format.</summary>
    public override string ToString() => Kind switch
    {
        ValueKind.Number => _number.ToString("R", CultureInfo.InvariantCulture), ValueKind.Text => Text, ValueKind.Bool => Bool ? "TRUE" : "FALSE", ValueKind.Error => ErrorText(Error), ValueKind.Array => "{…}", _ => "",
    };

    /// <summary>As in files and English Excel ("#N/A"); Polish Excel shows the same codes except #ADR! (Ref), #ARG! (Value), #DZIEL/0! (Div0), #LICZBA! (Num), #N/D (NA), #NAZWA? (Name), #ZERO! (Null).</summary>
    public static string ErrorText(CellError e, bool polish = false) => e switch
    {
        CellError.Null => polish ? "#ZERO!" : "#NULL!", CellError.Div0 => polish ? "#DZIEL/0!" : "#DIV/0!", CellError.Value => polish ? "#ARG!" : "#VALUE!", CellError.Ref => polish ? "#ADR!" : "#REF!",
        CellError.Name => polish ? "#NAZWA?" : "#NAME?", CellError.Num => polish ? "#LICZBA!" : "#NUM!", CellError.NA => polish ? "#N/D" : "#N/A", CellError.GettingData => "#GETTING_DATA",
        CellError.Spill => polish ? "#ROZLANIE!" : "#SPILL!", _ => polish ? "#OBL!" : "#CALC!",
    };

    public static CellError? ParseError(string s) => s switch
    {
        "#NULL!" or "#ZERO!" => CellError.Null, "#DIV/0!" or "#DZIEL/0!" => CellError.Div0, "#VALUE!" or "#ARG!" => CellError.Value, "#REF!" or "#ADR!" => CellError.Ref,
        "#NAME?" or "#NAZWA?" => CellError.Name, "#NUM!" or "#LICZBA!" => CellError.Num, "#N/A" or "#N/D" or "#N/D!" => CellError.NA, "#GETTING_DATA" => CellError.GettingData,
        "#SPILL!" or "#ROZLANIE!" => CellError.Spill, "#CALC!" or "#OBL!" => CellError.Calc, _ => null,
    };
}
