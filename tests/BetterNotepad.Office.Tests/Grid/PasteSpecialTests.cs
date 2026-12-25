using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Paste special beyond values and formats: computing with what is there, blanks, links; sorting by lists and colors.</summary>
public sealed class PasteSpecialTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    private static int Kind(PasteKind kind) => Array.IndexOf([PasteKind.All, PasteKind.Values, PasteKind.ValuesAndNumbers, PasteKind.ValuesAndFormats, PasteKind.Formulas, PasteKind.FormulasAndNumbers, PasteKind.Formats, PasteKind.NoBorders, PasteKind.Notes,
        PasteKind.Validation, PasteKind.ColumnWidths, PasteKind.Links], kind);

    private static void Paste(ViewHarness h, string from, string to, PasteKind kind, PasteOperation operation = PasteOperation.None, bool blanks = false, bool turned = false)
    {
        h.Select(from).View.Copy();
        h.Select(to);
        Assert.Null(h.Form("paste.dialog", ("kind", Kind(kind)), ("operation", (int)operation), ("blanks", blanks), ("turned", turned)));
        Assert.Empty(h.Messages);
    }

    [Fact]
    public void Prices_go_up_by_a_factor() => With(h =>
    {
        h.Fill("A1", [100, 1.1], [50], ["brak"], [null], [0.1]);
        h.Type("A6", "=A1+1");
        h.Select("A1:A6").View.SetNumberFormat("#,##0.00");
        Paste(h, "B1", "A1:A6", PasteKind.Values, PasteOperation.Multiply);
        Assert.Equal(["110,00", "55,00", "brak", "0,11"], new[] { "A1", "A2", "A3", "A5" }.Select(h.Text));
        Assert.Equal("(A1+1)*1.1", h.Formula("A6")); // a formula stays one
        h.View.Undo();
        Assert.Equal(["100,00", "50,00"], new[] { "A1", "A2" }.Select(h.Text));
    });

    [Theory]
    [InlineData(PasteOperation.Add, "15", "3", "10")]
    [InlineData(PasteOperation.Subtract, "5", "-3", "10")]
    [InlineData(PasteOperation.Multiply, "50", "0", "0")]
    [InlineData(PasteOperation.Divide, "2", "0", "#DZIEL/0!")]
    public void Each_operation(PasteOperation operation, string both, string onEmpty, string byEmpty) => With(h =>
    {
        h.Fill("A1", [10, 5], [null, 3], [10, null]);
        Paste(h, "B1:B3", "A1", PasteKind.Values, operation);
        Assert.Equal([both, onEmpty, byEmpty], new[] { "A1", "A2", "A3" }.Select(h.Text));
    });

    [Fact]
    public void Formulas_and_operations() => With(h =>
    {
        h.Fill("A1", [10, 5], [20, 6]);
        h.Type("C1", "=B1*2").Type("C2", "=B2*2");
        Paste(h, "C1:C2", "A1", PasteKind.Formulas, PasteOperation.Subtract);
        Assert.Equal("10-(#REF!*2)", h.Formula("A1")); // relative, as always when a formula is copied
        h.View.Undo();
        Paste(h, "C1:C2", "A1", PasteKind.Values, PasteOperation.Subtract);
        Assert.Equal(["0", "8"], new[] { "A1", "A2" }.Select(h.Text));
    });

    [Fact]
    public void Empty_cells_are_skipped() => With(h =>
    {
        h.Fill("A1", ["a", 1], ["b", null], ["c", 3]);
        h.Select("B1").View.SetFormat(static s => s with { Font = s.Font with { Bold = true } });
        Paste(h, "B1:B3", "A1", PasteKind.All, blanks: true);
        Assert.Equal(["1", "b", "3"], new[] { "A1", "A2", "A3" }.Select(h.Text));
        Assert.True(h.Sheet.Style(0, 0).Font.Bold);
        Paste(h, "B1:B3", "D1", PasteKind.Values, blanks: true, turned: true);
        Assert.Equal(["1", "", "3"], new[] { "D1", "E1", "F1" }.Select(h.Text));
    });

    [Fact]
    public void Links_follow_the_source() => With(h =>
    {
        h.Fill("A1", ["a", 1], ["b", 2]);
        Paste(h, "A1:B2", "D4", PasteKind.Links);
        Assert.Equal(["A1", "B1", "A2", "B2"], new[] { "D4", "E4", "D5", "E5" }.Select(h.Formula));
        h.Type("B2", "7");
        Assert.Equal("7", h.Text("E5"));
        var other = h.Book.Editor.AddSheet(1, "Drugi arkusz");
        h.View.ShowSheet(h.Book.Sheets[0]);
        h.Select("B2").View.Copy();
        h.View.ShowSheet(other);
        h.Select("A1").View.Paste(PasteKind.Links);
        Assert.Equal("Arkusz1!$B$2", h.Formula("A1"));
    });

    [Fact]
    public void Parts_of_formats() => With(h =>
    {
        h.Fill("A1", [0.5]);
        h.Select("A1").View.SetNumberFormat("0.0%");
        h.View.SetFormat(static s => s with { Fill = CellFill.Solid(SheetColor.Rgb(0xFFFF0000)) });
        h.View.SetBorders(BorderEdges.Outline, new BorderLine(LineKind.Thin, SheetColor.Auto));
        h.View.SetColumnWidth(30);
        Paste(h, "A1", "C1", PasteKind.ValuesAndNumbers);
        Assert.Equal(("50,0%", FillPattern.None), (h.Text("C1"), h.Sheet.Style(0, 2).Fill.Pattern));
        Paste(h, "A1", "D1", PasteKind.NoBorders);
        Assert.Equal((FillPattern.Solid, false), (h.Sheet.Style(0, 3).Fill.Pattern, h.Sheet.Style(0, 3).Border.Left.IsSet));
        Paste(h, "A1", "E1", PasteKind.ColumnWidths);
        Assert.Equal((h.Sheet.ColumnPixels(0), ""), (h.Sheet.ColumnPixels(4), h.Text("E1")));
        Paste(h, "A1", "F1", PasteKind.ValuesAndFormats);
        Assert.True(h.Sheet.Style(0, 5).Border.Left.IsSet);
    });

    [Fact]
    public void Sorting_by_months_colors_and_an_own_list() => With(h =>
    {
        h.Fill("A1", ["Miesiąc", "Rozmiar"], ["maj", "duży"], ["sty", "mały"], ["gru", "średni"], ["lut", "mały"]);
        h.Select("A4").View.SetFormat(static s => s with { Fill = CellFill.Solid(SheetColor.Rgb(0xFFFFFF00)) });
        h.Select("A2");
        Assert.Null(h.Form("sortDialog", ("level0", (0, 2)), ("header", true))); // sty, lut, mar…
        Assert.Equal(["sty", "lut", "maj", "gru"], new[] { "A2", "A3", "A4", "A5" }.Select(h.Text));
        Assert.Null(h.Form("sortDialog", ("level0", (0, 3)), ("level1", (2, 2)), ("own", "mały; średni; duży"), ("header", true))); // the yellow one, then by size
        Assert.Equal(["gru", "sty", "lut", "maj"], new[] { "A2", "A3", "A4", "A5" }.Select(h.Text));
        Assert.Equal(["średni", "mały", "mały", "duży"], new[] { "B2", "B3", "B4", "B5" }.Select(h.Text));
    });

    [Theory]
    [InlineData("aurora")]
    [InlineData("graphite")]
    [InlineData("daylight")]
    public void Pictures(string theme)
    {
        ViewHarness.FormPictures(theme, "paste.dialog", "paste-own", static h => h.Fill("A1", ["a", 1]).Select("A1").View.Copy());
        ViewHarness.FormPictures(theme, "sortDialog", "sort", static h =>
        {
            h.Fill("A1", ["Miesiąc", "Rozmiar"], ["maj", "duży"], ["sty", "mały"]);
            h.Select("A1");
        });
    }
}
