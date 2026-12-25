using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Filling a column by examples.</summary>
public class FlashFillTests
{
    private const string Names = "Jan Kowalski|Anna Nowak|Piotr Zieliński|Ewa Maria Wójcik|Łukasz Dąb";
    private const string Places = "ul. Długa 5, 20-001 Lublin|al. Racławickie 14, 20-037 Lublin|ul. Krótka 7, 00-950 Warszawa|pl. Wolny 1, 31-011 Kraków";
    private const string Codes = "AB-1234-X|CD-77-Y|EF-990011-ZZ|G-5-Q";
    private const string Things = "śruba (S12)|nakrętka (N7)|wkręt do drewna (W3)";

    [Theory]
    [InlineData(Names, "Jan", "Anna|Piotr|Ewa|Łukasz")]
    [InlineData(Names, "J. Kowalski|A. Nowak", "P. Zieliński|E. Wójcik|Ł. Dąb")]
    [InlineData(Names, "J.K.", "A.N.|P.Z.|E.W.|Ł.D.")]
    [InlineData(Names, "JAN KOWALSKI", "ANNA NOWAK|PIOTR ZIELIŃSKI|EWA MARIA WÓJCIK|ŁUKASZ DĄB")]
    [InlineData(Names, "jan.kowalski@example.com", "anna.nowak@example.com|piotr.zieliński@example.com|ewa.wójcik@example.com|łukasz.dąb@example.com")]
    [InlineData(Places, "Lublin", "Lublin|Warszawa|Kraków")]
    [InlineData(Places, "20-001", "20-037|00-950|31-011")]
    [InlineData(Codes, "1234", "77|990011|5")]
    [InlineData(Codes, "X", "Y|ZZ|Q")]
    [InlineData(Things, "S12", "N7|W3")]
    [InlineData(Things, "śruba", "nakrętka|wkręt do drewna")]
    [InlineData("raport.xlsx|zdjęcie.lato.jpg|notatka.txt", "xlsx", "jpg|txt")]
    [InlineData("2024-03-15|2023-12-01|2022-07-30", "15.03.2024", "01.12.2023|30.07.2022")]
    [InlineData("123456789|987654321|555444333", "123-456-789", "987-654-321|555-444-333")]
    [InlineData("jan kowalski|anna nowak|PIOTR ZIELIŃSKI", "Jan Kowalski", "Anna Nowak|Piotr Zieliński")]
    public void From_one_column(string sources, string examples, string rest)
    {
        string[][] rows = [.. sources.Split('|').Select(static t => new[] { t })];
        var known = examples.Split('|');
        var results = FlashFill.Run(rows, [.. known.Select(static (t, i) => (i, t))]);
        Assert.NotNull(results);
        Assert.Equal(rest, string.Join('|', results.Skip(known.Length)));
    }

    [Fact]
    public void From_two_columns_and_not_without_a_pattern()
    {
        string[][] rows = [["Jan", "Kowalski"], ["Anna", "Nowak"], ["Ewa", "Wójcik"]];
        Assert.Equal(["Nowak, Anna", "Wójcik, Ewa"], FlashFill.Run(rows, [(0, "Kowalski, Jan")])!.Skip(1));
        Assert.Equal(["a.nowak@example.com", "e.wójcik@example.com"], FlashFill.Run(rows, [(0, "j.kowalski@example.com")])!.Skip(1));
        Assert.Null(FlashFill.Run(rows, [(0, "qwerty")]));
        Assert.Null(FlashFill.Run(rows, [(0, "tak")]));
    }

    [Fact]
    public void In_a_sheet_only_empty_cells_are_filled()
    {
        using var w = Workbook.New(SheetCulture.English);
        var (e, s) = (w.Editor, w.Active);
        e.SetInputs(s, default, new[,] { { "Name", "First" }, { "Jan Kowalski", "Jan" }, { "Anna Nowak", null }, { "Ewa Maria Lis", "Ewa" }, { "Piotr Zych", null }, { "", null } });
        Assert.Equal(2, e.FillByExample(s, new CellRef(2, 1)).Count);
        Assert.Equal(["Jan", "Anna", "Ewa", "Piotr"], Enumerable.Range(1, 4).Select(r => s.Value(r, 1).Text));
        e.Undo();
        Assert.True(s.Value(2, 1).IsEmpty);
        Assert.Empty(e.FillByExample(s, new CellRef(20, 9)));
    }
}
