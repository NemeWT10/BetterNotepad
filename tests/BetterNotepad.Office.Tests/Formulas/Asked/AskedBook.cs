using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>
/// The workbook the asked formulas read: numbers, texts, blanks, errors, dates and tables of many kinds. It is made anew for every run by
/// the program's own editor and writer; Excel gets the file and enters the formulas on the empty sheet "F".
/// </summary>
internal static class AskedBook
{
    /// <summary>
    /// A: numbers, B: texts, C: a bit of everything, D: ascending, E: descending, F: dates, G: cash flows, H: more numbers, I: probabilities, J: rates, K: booleans,
    /// L: nothing, M: errors, N: in Polish order, O: complex numbers, P: with gaps, Q: days of the flows.
    /// </summary>
    private static readonly object?[][] Data =
    [
        [5, "apple", 1, 1, 21, 1, -1000, 2, 0.1, 0.05, true, null, "#NULL!", "ananas", "3+4i", 1, 39448],
        [-3, "Banana", "1", 2, 13, 59, 200, 4, 0.2, 0.02, false, null, "#DIV/0!", "banan", "1-i", null, 39508],
        [12.5, "cherry", true, 2, 8, 60, 300, 4, 0.05, 0.1, true, null, "#VALUE!", "czereśnia", "2", 3, 39751],
        [0, "apple pie", false, 3, 8, 61, -50, 5, 0.15, -0.03, true, null, "#REF!", "ćma", "-i", "x", 39859],
        [7, "", null, 5, 8, 36526, 400, 7, 0.1, 0.07, false, null, "#NAME?", "dąb", "1,5+2,5i", 5, 39904],
        [7, null, "#N/A", 8, 5, 45292, 350, 9, 0.1, 0, true, null, "#NUM!", "lis", "3+4j", true, 40000],
        [100, "ŁÓDŹ", "tekst", 8, 3, 45351, 0, 11, 0.05, 0.25, false, null, "#N/A", "łódka", 0, 7, 40100],
        [0.1, "łódź", 1.5, 8, 2, 45657, 120, 12, 0.05, 0.005, false, null, 5, "ósma", "x", null, 40200],
        [-3, "a*b", "1,5", 13, 2, 45366.75, 80, 18, 0.1, 0.12, true, null, "x", "Zebra", "i", 9, 40300],
        [42, "a?b", "2024-03-15", 21, 1, 2958465, 10, 25, 0.1, 0.01, true, null, null, "źdźbło", "4", 10, 40400],
    ];

    private static readonly object?[][] Db =
    [
        ["Drzewo", "Wysokość", "Wiek", "Plon", "Zysk", null, "Drzewo", "Wysokość", "Wysokość", "Wiek", "Test"],
        ["Jabłoń", 18, 20, 14, 105, null, "=Jabłoń", ">10", "<16", null, true],
        ["Grusza", 12, 12, 10, 96, null, "=Grusza", null, null, ">=12", null],
        ["Wiśnia", 13, 14, 9, 105, null, "J*", null, null, null, null],
        ["Jabłoń", 14, 15, 10, 75, null, null, null, null, null, null],
        ["Grusza", 9, 8, 8, 76.8, null, null, null, null, null, null],
        ["Jabłoń", 8, 9, 6, 45, null, null, null, null, null, null],
        ["jabłoń", 11, null, "brak", 60, null, null, null, null, null, null],
        ["Jabłonka", 7, 3, null, 12, null, null, null, null, null, null],
    ];

    private static readonly object?[][] Table = [["Produkt", "Ilość", "Cena [zł]", "Razem"], ["Śruba", 10, 1.5, 15], ["Nakrętka", 20, 0.75, 15], ["Podkładka", 100, 0.1, 10], ["Śruba", 5, 1.5, 7.5], ["Klucz", 1, 35, 35]];

    /// <summary>Invertible, singular, not square, with text.</summary>
    private static readonly object?[][] Matrices = [[4, -2, 1, null, 1, 2, 3], [3, 6, -4, null, 2, 4, 6], [2, 1, 8, null, 7, 8, 10], [null, null, null, null, 1, "x", 2]];

    public static Workbook Make()
    {
        var w = Workbook.New(SheetCulture.English);
        w.Editor.RenameSheet(w.Active, "Data");
        Fill(w, w.Active, 0, 0, Data);
        Fill(w, w.Active, 0, 18, Matrices);
        Fill(w, w.Editor.AddSheet(1, "Db"), 0, 0, Db);
        var tab = w.Editor.AddSheet(2, "Tab");
        Fill(w, tab, 0, 0, Table);
        var table = w.Editor.CreateTable(tab, CellRange.Parse("A1:D6")!.Value, true);
        w.Editor.RenameTable(tab, table, "Towar");
        w.Editor.SetTotalsRow(tab, tab.Tables[0], true);
        w.Editor.SetTotalsFunction(tab, tab.Tables[0], 3, TotalsFunction.Sum);
        var third = w.Editor.AddSheet(3, "Ark 3");
        Fill(w, third, 0, 0, [[100, "x"], [200, "y"], [300, "z"]]);
        w.Editor.SetFormula(third, 3, 0, "SUM(A1:A3)");
        w.Editor.SetFormula(third, 4, 0, "SUBTOTAL(9,A1:A4)");
        w.Editor.SetFormula(third, 5, 0, "_xlfn.SEQUENCE(3,2)");
        w.Editor.SetRowsHidden(third, 1, 1, true);
        var f = w.Editor.AddSheet(4, "F");
        foreach (var (name, text) in ((string, string)[])[("Stawka", "0.23"), ("Zakres", "Data!$A$1:$A$10"), ("Podwoj", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)"), ("Silnia", "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Silnia(_xlpm.n-1)))"),
            ("Tekst", "\"ala\""), ("Suma", "SUM(Data!$A$1:$A$10)"), ("Dwa", "Data!$A$1:$A$2,Data!$D$1:$D$2"), ("Zly", "Data!#REF!")]) w.Editor.SetName(new DefinedName(name, text));
        w.Editor.SetName(new DefinedName("Lokalna", "7", f));
        w.Editor.SetName(new DefinedName("Lokalna", "8"));
        return w;
    }

    private static void Fill(Workbook w, Worksheet s, int row, int column, object?[][] rows)
    {
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < rows[r].Length; c++)
                if (rows[r][c] is { } v) w.Editor.SetValue(s, row + r, column + c, FakeWorkbook.Of(v));
    }

    /// <summary>The workbook as our own reader gives it, in the settings of the Polish Excel that answered.</summary>
    public static Workbook Open()
    {
        using var made = Make();
        var w = Workbook.Open(OfficePackage.Open(made.ToBytes()), SheetCulture.Polish with { GroupSeparator = " " });
        foreach (var s in w.Sheets) w.LoadAsync(s).GetAwaiter().GetResult();
        return w;
    }
}
