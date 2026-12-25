using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Where errors come from and how they are put into words.</summary>
public class ErrorExplainerTests
{
    private static (FakeWorkbook Book, CalcEngine Engine, ErrorExplainer Explainer) Open(string cells)
    {
        var book = new FakeWorkbook("Sheet1", "Dane");
        foreach (var cell in cells.Split(" | ", StringSplitOptions.RemoveEmptyEntries))
        {
            var at = cell.IndexOf('=');
            var address = cell[..at].Trim();
            var text = cell[(at + 1)..];
            object? content = double.TryParse(text, System.Globalization.CultureInfo.InvariantCulture, out var d) ? d : text;
            book.Set(address.TrimEnd('#'), content, address.EndsWith('#') ? FormulaMode.Dynamic : FormulaMode.Normal);
        }
        book.Tables.Add(new TableInfo("Klienci", 1, CellRange.Parse("H1:I3")!.Value, ["Nazwa", "Kwota"], true, false));
        var engine = new CalcEngine(book, CaseRunner.Options);
        // Typed, not read from a file: there an unknown function would keep the result it came with.
        for (var s = 0; s < 2; s++) engine.RangeChanged(s, CellRange.Parse("A1:Z20")!.Value);
        engine.Recalculate();
        return (book, engine, new ErrorExplainer(book, CaseRunner.Options, engine));
    }

    private const string People = "A2=Nowak | B2=10 | A3=Kowalska  | B3=20 | A4=Wójcik | B4=#N/A | A5=007 | B5=5";

    [Theory]
    [InlineData("C1==1/B4", "Dzielenie przez zero: komórka B4 jest pusta.", "Division by zero: cell B4 is empty.")]
    [InlineData("B4=0 | C1==5+A1/(B4)", "Dzielenie przez zero: w komórce B4 jest 0.", "Division by zero: cell B4 is 0.")]
    [InlineData("A1=3 | B1=3 | C1==1/(A1-B1)", "Dzielenie przez zero: (A1-B1) daje 0.", "Division by zero: (A1-B1) gives 0.")]
    [InlineData("C1==AVERAGE(A1:A5)", "ŚREDNIA nie ma z czego policzyć średniej: w A1:A5 nie ma liczb.", "AVERAGE has nothing to average: there are no numbers in A1:A5.")]
    [InlineData("A1=1 | C1==AVERAGEIF(A1:A5,\">9\")", "ŚREDNIA.JEŻELI nie ma z czego policzyć średniej: żadna komórka z liczbą nie spełnia warunku.", null)]
    [InlineData(People + " | C1==VLOOKUP(\"Kowalski\",A2:B5,2,FALSE)", "WYSZUKAJ.PIONOWO nie znalazło wartości „Kowalski” w pierwszej kolumnie zakresu A2:B5.", "VLOOKUP did not find “Kowalski” in the first column of A2:B5.")]
    [InlineData(People + " | C1==VLOOKUP(\"Kowalska\",A2:B5,2,FALSE)", "WYSZUKAJ.PIONOWO nie znalazło wartości „Kowalska” w pierwszej kolumnie zakresu A2:B5; komórka A3 różni się tylko spacjami.", null)]
    [InlineData("A2=1 | A3=2 | D1=2x | C1==MATCH(\"2\",A2:A3,0)", "PODAJ.POZYCJĘ nie znalazło wartości „2” w zakresie A2:A3; w komórce A3 jest to liczba, a szukany jest tekst.", null)]
    [InlineData("A2=10 | A3=20 | C1==VLOOKUP(5,A2:B3,2)", "WYSZUKAJ.PIONOWO nie znalazło wartości 5 w pierwszej kolumnie zakresu A2:B3: bez dokładnego dopasowania wszystkie wartości są tam większe albo lista nie jest posortowana.", null)]
    [InlineData("A2=1 | C1==VLOOKUP(E1,A2:B3,2,FALSE)", "WYSZUKAJ.PIONOWO nie wie, czego szukać: E1 jest puste.", null)]
    [InlineData("C1==NA()", "Formuła celowo zgłasza brak wartości (funkcja BRAK).", null)]
    [InlineData("C1==SUMAA(A1:A3)", "Nie ma funkcji SUMAA; czy chodziło o SUMA?", "There is no function SUMAA; did you mean SUM?")]
    [InlineData("C1==VLOKUP(1,A1:A3,1)", "Nie ma funkcji VLOKUP; czy chodziło o WYSZUKAJ.PIONOWO?", "There is no function VLOKUP; did you mean VLOOKUP?")]
    [InlineData("C1==SREDNIA(A1:A3)", "Nie ma funkcji SREDNIA; czy chodziło o ŚREDNIA?", null)]
    [InlineData("C1==XYZZYPLUGH(1)", "Nie ma funkcji XYZZYPLUGH.", "There is no function XYZZYPLUGH.")]
    [InlineData("C1==IF(A1=tak,1,2)", "Nazwa tak nie jest znana; tekst musi być w cudzysłowie: \"tak\".", null)]
    [InlineData("C1==1+#REF!", "Formuła odwołuje się do komórek, których już nie ma (usunięto ich wiersz, kolumnę albo arkusz).", null)]
    [InlineData("C1==SUM(Brak!A1:A3)", "Nie ma arkusza Brak.", "There is no sheet Brak.")]
    [InlineData("A2=1 | C1==VLOOKUP(1,A2:B3,5,FALSE)", "WYSZUKAJ.PIONOWO ma podać kolumnę nr 5, a zakres A2:B3 ma ich tylko 2.", "VLOOKUP should give column 5, but A2:B3 has only 2.")]
    [InlineData("C1==INDEX(A1:B3,9,1)", "INDEKS wskazuje miejsce poza zakresem A1:B3, który ma 3 × 2 komórek (wiersze × kolumny).", null)]
    [InlineData("C1==INDIRECT(\"nic\")", "ADR.POŚR: „nic” nie jest adresem komórki.", null)]
    [InlineData("C1==SUM(Klienci[Suma])", "Tabela Klienci nie ma kolumny Suma.", null)]
    [InlineData("B2=abc | C1==A1*2+B2", "Potrzebna jest tu liczba, a komórka B2 zawiera tekst „abc”.", "A number is needed here, but cell B2 holds the text “abc”.")]
    [InlineData("B2=abc | C1==ROUND(B2,2)", "Potrzebna jest tu liczba, a komórka B2 zawiera tekst „abc”.", null)]
    [InlineData("C9==A1:A5*2", "Potrzebna jest tu jedna komórka, a A1:A5 to cały zakres.", null)]
    [InlineData("C1==FIND(\"x\",\"abc\")", "ZNAJDŹ nie znalazło „x” w „abc”.", null)]
    [InlineData("C1==SUMIFS(A1:A5,B1:B4,1)", "SUMA.WARUNKÓW wymaga zakresów tej samej wielkości, a A1:A5 i B1:B4 się różnią.", null)]
    [InlineData("A1=-4 | C1==SQRT(A1)", "Nie ma pierwiastka z liczby ujemnej (-4).", null)]
    [InlineData("C1==SUM(A1:A3 C1:C3)", "Zakresy A1:A3 i C1:C3 nie mają wspólnych komórek; może zamiast spacji miał być między nimi średnik?", null)]
    [InlineData("C3=x | C1#==SEQUENCE(4)", "Wynik potrzebuje komórek C1:C4, a C3 nie jest pusta.", "The result needs the cells C1:C4, but C3 is not empty.")]
    [InlineData("A1=1 | C1#==FILTER(A1:A3,A1:A3>5)", "FILTRUJ: żaden wiersz nie spełnia warunku; trzeci argument może określić, co wtedy pokazać.", null)]
    [InlineData("C1=#N/A", "C1 zawiera błąd #N/D wpisany jako wartość, a nie wynik formuły.", "C1 holds the error #N/A as a value, not as the result of a formula.")]
    public void OneSentenceSaysWhatIsWrong(string cells, string polish, string? english)
    {
        var (book, _, explainer) = Open(cells);
        var row = cells.Contains("C9=") ? 8 : 0;
        Assert.True(book.Value(0, row, 2).IsError, book.Value(0, row, 2).ToString());
        var e = explainer.Explain(0, row, 2)!;
        Assert.Equal(polish, e.Polish);
        if (english is not null) Assert.Equal(english, e.English);
        Assert.Equal(new CellAddress(0, row, 2), e.Origin);
    }

    [Fact]
    public void TheErrorIsFollowedToWhereItBegan()
    {
        var (_, _, explainer) = Open("Dane!B2==1/Dane!B3 | Dane!C2==Dane!B2*2 | A1=1 | A2==Dane!C2 | A3=5 | B1==SUM(A1:A3) | C1==ROUND(B1,2)+A1");
        var e = explainer.Explain(0, 0, 2)!;
        Assert.Equal(CellError.Div0, e.Error);
        Assert.Equal("Sheet1!C1 Sheet1!B1 Sheet1!A2 Dane!C2 Dane!B2", string.Join(' ', e.Path.Select(p => (p.Sheet == 0 ? "Sheet1!" : "Dane!") + new CellRef(p.Row, p.Column))));
        Assert.Equal(new CellAddress(1, 1, 1), e.Origin);
        Assert.Equal("1/Dane!B3", e.Part);
        Assert.Equal("Dzielenie przez zero: komórka Dane!B3 jest pusta.", e.Polish);
    }

    [Theory]
    [InlineData(People + " | C1==VLOOKUP(\"Wójcik\",A2:B5,2,FALSE)", "B4")]
    [InlineData(People + " | C1==INDEX(B2:B5,3)*2", "B4")]
    [InlineData(People + " | C1==SUMIF(A2:A5,\"Wójcik\",B2:B5)", "B4")]
    [InlineData(People + " | C1==IF(B2=10,B4,1/0)", "B4")]
    [InlineData(People + " | C1==IFERROR(1/0,B4)", "B4")]
    [InlineData(People + " | C1==LET(x,B4,x+1)", "B4")]
    [InlineData(People + " | C1==COUNT(B2:B5)+NA()", "C1")]
    [InlineData("E1#==1/SEQUENCE(3,1,-1) | C1==E2+1", "E1")]
    public void OnlyThePrecedentThatCountsIsFollowed(string cells, string origin)
    {
        var e = Open(cells).Explainer.Explain(0, 0, 2)!;
        Assert.Equal(origin, new CellRef(e.Origin.Row, e.Origin.Column).ToString());
    }

    [Fact]
    public void ACircleNamesItsCellsInOrder()
    {
        var (_, _, explainer) = Open("A1==B1+1 | B1==C1*2 | C1==A1 | D1==D1+1 | E1==A1+5");
        var e = explainer.Explain(0, 0, 1)!;
        Assert.True(e.IsCircle);
        Assert.Equal("Te komórki zależą od siebie w kółko: B1 → C1 → A1 → B1. Zmień jedną z formuł tak, żeby nie wracała do początku.", e.Polish);
        Assert.Equal(3, e.Path.Count);
        Assert.Equal("Formuła w D1 korzysta z własnego wyniku, więc nie da się jej policzyć.", explainer.Explain(0, 0, 3)!.Polish);
        Assert.Null(explainer.Explain(0, 0, 4));
    }

    [Fact]
    public void EveryErrorExcelRecordedGetsASentence()
    {
        // The formulas of the recorded results: whatever they are, the explanation is there, in both languages, and names no exception.
        var book = CaseRunner.Workbook();
        var engine = new CalcEngine(book, CaseRunner.Options);
        var explainer = new ErrorExplainer(book, CaseRunner.Options, engine);
        var explained = 0;
        var said = new List<string>();
        foreach (var c in TruthCases.Written())
        {
            if (c.Formula.Contains("1E+10")) continue;
            var value = engine.Evaluate(c.Formula, 0, 60, 20);
            if (!value.IsError) continue;
            book.Set("U61", "=" + c.Formula);
            book.At(0, 60, 20).Value = value;
            var e = explainer.Explain(0, 60, 20);
            Assert.True(e is { English.Length: > 10, Polish.Length: > 10 } && e.Polish.EndsWith('.') | e.Polish.EndsWith('?') && !e.Polish.Contains("{…}"), c.Formula + ": " + e?.Polish);
            explained++;
            said.Add($"{c.Formula}\t{value}\t{e.Polish}\t{e.English}");
        }
        if (Environment.GetEnvironmentVariable("FORMULA_TRUTH") is { } folder) File.WriteAllLines(Path.Combine(folder, "explanations.txt"), said);
        Assert.True(explained > 300, explained.ToString());
    }
}
