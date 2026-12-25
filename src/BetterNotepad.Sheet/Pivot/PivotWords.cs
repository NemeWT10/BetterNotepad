namespace BetterNotepad.Sheet.Pivots;

/// <summary>The words Excel writes into the cells of a report, in the language of the workbook's terms.</summary>
public sealed class PivotWords
{
    private PivotWords() { }

    public required string RowLabels { get; init; }
    public required string ColumnLabels { get; init; }
    public required string Values { get; init; }
    public required string GrandTotal { get; init; }
    public required string All { get; init; }
    public required string Several { get; init; }
    public required string Blank { get; init; }
    /// <summary>"{0}" = the name of the value field.</summary>
    internal string TotalOf { get; init; } = "";
    /// <summary>"{0}" = the item.</summary>
    internal string SubtotalOf { get; init; } = "";
    internal string[] Functions { get; init; } = [];
    internal string[] FunctionTotals { get; init; } = [];
    internal string Quarter { get; init; } = "";
    /// <summary>Names of the fields grouping makes, from seconds to years.</summary>
    internal string[] Units { get; init; } = [];
    /// <summary>The series of a chart over a report without column fields.</summary>
    internal string Total { get; init; } = "";
    internal string Group { get; init; } = "";
    internal string Of { get; init; } = "";
    /// <summary>"<3 or (blank)": the first group of numbers.</summary>
    internal string Or { get; init; } = "";

    /// <summary>"Sum of Sales".</summary>
    public string ValueName(PivotFunction f, string field) => Functions[(int)f] + Of + field;

    public static readonly PivotWords English = new()
    {
        RowLabels = "Row Labels", ColumnLabels = "Column Labels", Values = "Values", GrandTotal = "Grand Total", All = "(All)", Several = "(Multiple Items)", Blank = "(blank)", TotalOf = "Total {0}", SubtotalOf = "{0} Total", Of = " of ", Or = " or ", Quarter = "Qtr", Total = "Total", Group = "Group", Units = ["Seconds", "Minutes", "Hours", "Days", "Months", "Quarters", "Years"],
        Functions = ["Sum", "Count", "Average", "Max", "Min", "Product", "Count", "StdDev", "StdDevp", "Var", "Varp"],
        FunctionTotals = ["Sum", "Count", "Average", "Max", "Min", "Product", "Count Nums", "StdDev", "StdDevp", "Var", "Varp"],
    };

    public static readonly PivotWords Polish = new()
    {
        RowLabels = "Etykiety wierszy", ColumnLabels = "Etykiety kolumn", Values = "Wartości", GrandTotal = "Suma końcowa", All = "(Wszystko)", Several = "(Wiele elementów)", Blank = "(puste)", TotalOf = "Razem: {0}", SubtotalOf = "{0} Suma", Of = " z ", Or = " lub ", Quarter = "Kwartał", Total = "Suma", Group = "Grupuj", Units = ["Sekundy", "Minuty", "Godziny", "Dni", "Miesiące", "Kwartały", "Lata"],
        Functions = ["Suma", "Liczba", "Średnia", "Maksimum", "Minimum", "Iloczyn", "Liczba", "Odchylenie standardowe", "OdchStdc", "Wariancja", "Wariancja populacji"],
        FunctionTotals = ["Suma", "Liczba", "Średnia", "Maksimum", "Minimum", "Iloczyn", "Liczba", "Odchylenie standardowe", "OdchStdc", "Wariancja", "Wariancja populacji"],
    };
}
