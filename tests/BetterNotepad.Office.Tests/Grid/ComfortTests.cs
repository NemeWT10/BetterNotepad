using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>What is friendlier than in Excel: conversions can be taken back, numbers in texts are found, errors explain themselves, merged cells come apart.</summary>
public sealed class ComfortTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    private static void Click(ViewHarness h, string action, BetterNotepad.Sheet.Wpf.Controls.Chip? chip = null) => (chip ?? h.View.CurrentChip!).Actions.Single(a => a.Label == action).Run();

    private static IEnumerable<Button> Buttons(DependencyObject d) => LogicalTreeHelper.GetChildren(d).OfType<DependencyObject>().SelectMany(c =>
        (c is Button b ? new[] { b } : []).Concat(Buttons(c)));

    private static DataObject Text(string text)
    {
        var d = new DataObject();
        d.SetData(DataFormats.UnicodeText, text);
        return d;
    }

    [Fact]
    public void AConversionSaysSoAndCanBeTakenBack() => With(h =>
    {
        h.Type("A1", "1.5.2026");
        Assert.Equal("1.05.2026", h.Text("A1"));
        Assert.Equal("Zamieniono na datę", h.View.CurrentChip!.Text);
        Click(h, "Przywróć");
        Assert.Equal(("1.5.2026", ValueKind.Text), (h.Text("A1"), h.Sheet.Value(0, 0).Kind));
        Assert.Null(h.View.CurrentChip);
        // what stays as it was typed needs no note, and the next input ends the last one's
        h.Type("A2", "1.5.2026");
        Assert.NotNull(h.View.CurrentChip);
        h.Type("A3", "tekst");
        Assert.Null(h.View.CurrentChip);
        h.Type("A4", "00123").Type("A5", "12345678901234567890");
        Assert.Equal(("00123", "12345678901234567890"), (h.Text("A4"), h.Text("A5")));
    });

    [Fact]
    public void WhatExcelWouldChangeIsKeptAndOffered() => With(h =>
    {
        h.Type("A1", "1-2");
        Assert.Equal("1-2", h.Text("A1"));
        var offer = Assert.Single(h.View.CurrentChip!.Actions);
        Assert.Equal("Zamień na datę", offer.Label);
        offer.Run();
        Assert.Equal(ValueKind.Number, h.Sheet.Value(0, 0).Kind);
        // and back once more
        Click(h, "Przywróć");
        Assert.Equal("1-2", h.Text("A1"));
        // the setting "as in Excel"
        h.View.ExcelLikeInput = true;
        h.Type("A2", "1-2").Type("A3", "00123");
        Assert.Equal((ValueKind.Number, "123"), (h.Sheet.Value(1, 0).Kind, h.Text("A3")));
    });

    [Fact]
    public void PastedTextIsCutAndCanBeCutDifferently() => With(h =>
    {
        h.Clipboard = Text("Miasto;Ile\r\nGdańsk;5,5\r\nKraków;7\r\n");
        h.Select("B2").Key(Key.V, ctrl: true);
        Assert.Equal(["Miasto", "Ile", "Gdańsk", "5,5"], new[] { "B2", "C2", "B3", "C3" }.Select(h.Text));
        Assert.Equal(("B2:C4", "Podzielono po: średnik"), (h.Selected, h.View.CurrentChip!.Text));
        Click(h, "Zmień");
        var entry = h.View.SeparatorMenu!.Items.OfType<MenuItem>().Single(i => (string)i.Header == "Nie dziel");
        entry.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Assert.Equal(("Gdańsk;5,5", ""), (h.Text("B3"), h.Text("C3")));
        Click(h, "Zmień");
        h.View.SeparatorMenu!.Items.OfType<MenuItem>().Single(i => (string)i.Header == "Przecinek").RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Assert.Equal(("Gdańsk;5", "5"), (h.Text("B3"), h.Text("C3")));
        h.Key(Key.Z, ctrl: true); // one step, not three
        Assert.Equal("", h.Text("B2"));
        // a sentence with commas stays one cell
        h.Clipboard = Text("Tak, nie, może");
        h.Select("E1").Key(Key.V, ctrl: true);
        Assert.Equal(("Tak, nie, może", ""), (h.Text("E1"), h.Text("F1")));
        // one value goes into all selected cells, as before
        h.Clipboard = Text("7");
        h.Select("G1:G3").Key(Key.V, ctrl: true);
        Assert.Equal("7", h.Text("G3"));
    });

    [Fact]
    public void NumbersStoredAsTextAreFoundAndConverted() => With(h =>
    {
        h.Fill("B1", ["Kwota"], ["1 234,50 zł"], ["99,00"], ["12"], ["uwaga"]).Select("A1");
        h.View.ShowSheet(h.Book.Editor.AddSheet(1));
        h.View.ShowSheet(h.Book.Sheets[0]);
        GridHarness.Pump(System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        Assert.Equal("3 liczby zapisane jako tekst", h.View.ColumnChip!.Text);
        Click(h, "Zamień na liczby", h.View.ColumnChip);
        Assert.Equal([1234.5, 99.0, 12.0], new[] { 1, 2, 3 }.Select(r => h.Sheet.Value(r, 1).Number));
        Assert.Equal("uwaga", h.Text("B5"));
        Assert.Null(h.View.ColumnChip);
        // a column with "1,5" and "1.5": what "1,234" means there is told, not guessed
        h.Fill("D1", ["1,5"], ["1.5"], ["1,234"]).Select("D1");
        h.View.ConvertToNumbers();
        Assert.Contains("1 komórka może znaczyć dwie różne liczby", h.Messages[^1]);
        Assert.Equal((ValueKind.Number, ValueKind.Text, "D3"), (h.Sheet.Value(0, 3).Kind, h.Sheet.Value(2, 3).Kind, h.Active));
    });

    [Fact]
    public void ErrorsExplainThemselvesAndLeadToTheirSource() => With(h =>
    {
        h.Fill("A1", [5, 0]).Type("C1", "=A1/B1").Type("D1", "=C1+1").Type("E5", "=D1*2");
        var card = h.View.CardOf(ViewHarness.C("E5"));
        Assert.NotNull(card);
        var button = Assert.Single(Buttons(card));
        button.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Assert.Equal("C1", h.Active);
        // at the source itself there is nowhere to go
        Assert.Empty(Buttons(h.View.CardOf(ViewHarness.C("C1"))!));
        h.Select("D1");
        Assert.Contains(h.View.CellMenu().OfType<MenuItem>(), i => (string)i.Header == "Pokaż źródło błędu");
        h.View.GoToErrorSource();
        Assert.Equal("C1", h.Active);
        Assert.Null(h.View.CardOf(ViewHarness.C("A1")));
    });

    [Fact]
    public void NumbersThatDoNotFitWidenTheColumnUnlessSetByHand() => With(h =>
    {
        h.Select("B1").Key(Key.D1, shift: true, ctrl: true); // 0.00 with separators
        var before = h.Sheet.ColumnPixels(1);
        h.Type("B1", "123456789012,5");
        Assert.True(h.Sheet.ColumnPixels(1) > before);
        h.Select("C1").Key(Key.D1, shift: true, ctrl: true);
        h.View.SetColumnWidth(4);
        h.Type("C1", "123456789,5");
        Assert.Equal(33, h.Sheet.ColumnPixels(2));
        var card = h.View.CardOf(ViewHarness.C("C1"))!;
        Buttons(card).Single().RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Assert.True(h.Sheet.ColumnPixels(2) > 80);
        Assert.Null(h.View.CardOf(ViewHarness.C("C1")));
    });

    [Fact]
    public void MergedCellsComeApartWhenSortingNeedsIt() => With(h =>
    {
        h.Fill("A1", ["Dział", "Ile"], ["B", 3], [null, 1], ["A", 2]).Select("A2:A3");
        h.View.Merge(center: false);
        h.Select("A2");
        Assert.Contains(h.View.CellMenu().OfType<MenuItem>(), i => (string)i.Header == "Rozłącz i wypełnij");
        h.Select("A1:B4");
        h.View.Selection!.Select([ViewHarness.R("A1:B4")], ViewHarness.C("A1"));
        h.View.Sort(descending: false);
        Assert.Equal("2", h.Text("B4")); // nothing happened yet
        Click(h, "Rozłącz i wypełnij");
        Assert.Equal(["A", "B", "B"], new[] { "A2", "A3", "A4" }.Select(h.Text));
        Assert.Equal(["2", "3", "1"], new[] { "B2", "B3", "B4" }.Select(h.Text));
        h.Key(Key.Z, ctrl: true);
        Assert.Single(h.Sheet.Merges); // one step back brings all of it back
    });

    [Fact]
    public void ATitleIsCenteredWithoutMerging() => With(h =>
    {
        h.Fill("A1", ["Raport", null, null], ["a", "b", "c"], [1, 2, 3]).Select("A1");
        h.View.CenterTitle();
        Assert.Equal(("A1:C1", HorizontalAlign.CenterContinuous), (h.Selected, h.Sheet.Style(0, 2).Alignment.Horizontal));
        Assert.Empty(h.Sheet.Merges);
    });

    [Fact]
    public void CopiedCellsSurviveTyping() => With(h =>
    {
        h.Fill("A1", ["wzór", 5]).Type("A2", "=B1*2").Select("A2").Key(Key.C, ctrl: true);
        h.Type("D1", "coś innego").Select("D5").Key(Key.V, ctrl: true);
        Assert.Equal("E4*2", h.Formula("D5")); // still the cell with its formula, not only its text
        h.Select("D6").Key(Key.V, ctrl: true);
        Assert.Equal("E5*2", h.Formula("D6"));
        h.Key(Key.Escape);
        Assert.Empty(h.View.Surface.Copied);
        // copied in another program meanwhile
        h.Select("A1").Key(Key.C, ctrl: true);
        h.Clipboard = Text("z innego programu");
        h.Select("D8").Key(Key.V, ctrl: true);
        Assert.Equal("z innego programu", h.Text("D8"));
        Assert.Empty(h.View.Surface.Copied);
    });

    [Fact]
    public void HeadersStayInView() => With(h =>
    {
        h.Fill("B2", ["Miasto", "Ile"]);
        for (var i = 0; i < 100; i++) h.Fill("B" + (i + 3), ["m" + i, i]);
        h.Select("B2");
        h.View.MakeTable();
        Assert.Null(h.View.Surface.HeaderOver(1));
        h.View.ScrollTo(ViewHarness.C("A40"));
        Assert.Equal(("Miasto", "Ile", null), (h.View.Surface.HeaderOver(1), h.View.Surface.HeaderOver(2), h.View.Surface.HeaderOver(3)));
        GridHarness.Save(GridHarness.Draw(h.View, 700, 300), "view-table-header");
        h.View.ScrollTo(ViewHarness.C("A150"));
        Assert.Null(h.View.Surface.HeaderOver(1)); // the table is over
        h.View.ScrollTo(ViewHarness.C("A1"));
        h.Select("C9");
        h.View.FreezeHeader();
        Assert.Equal(2, h.Sheet.View.Pane!.TopLeft.Row);
        h.View.ScrollTo(ViewHarness.C("A40"));
        Assert.Null(h.View.Surface.HeaderOver(1)); // the frozen rows show it already
        h.View.FreezeHeader();
        Assert.False(h.View.IsFrozen);
    });
}
