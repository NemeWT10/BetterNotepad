using System.Windows.Input;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>The list behind a filter arrow: dates as a tree, the keyboard, what is written; and the sort order on the buttons.</summary>
public sealed class FilterTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    private static FilterPopup Open(ViewHarness h, int column)
    {
        var p = h.View.FilterFor(column);
        for (var until = Environment.TickCount64 + 60000; !(p.Collecting.IsCompleted && p.Shown.Count > 0) && Environment.TickCount64 < until;) GridHarness.Pump();
        return p;
    }

    private static string[] Lines(FilterPopup p) => [.. p.Rows.Select(e => new string('.', e.Level) + e.Shown + (e.IsChecked is null ? " ~" : e.IsChecked == true ? "" : " -"))];

    private static ViewHarness Dates(ViewHarness h)
    {
        h.Type("A1", "Data").Type("A2", "2024-01-05").Type("A3", "2024-01-20").Type("A4", "2024-03-07").Type("A5", "2023-12-31").Type("A6", "2024-01-05").Type("A7", "brak");
        return h.Select("A1").Key(Key.L, shift: true, ctrl: true);
    }

    private static bool[] Hidden(ViewHarness h, int count) => [.. Enumerable.Range(1, count).Select(h.Sheet.IsRowHidden)];

    [Fact]
    public void DatesStandInATree() => With(h =>
    {
        Dates(h);
        var p = Open(h, 0);
        Assert.Equal(["2024", "2023", "brak"], Lines(p));
        Assert.Equal(["4", "1", "1"], p.Rows.Select(e => e.Count));
        p.Rows[0].IsOpen = true;
        p.Rows[1].IsOpen = true;
        Assert.Equal(["2024", ".styczeń", "..05", "..20", ".marzec", "2023", "brak"], Lines(p));
        p.Rows[3].IsChecked = false;
        Assert.Equal(["2024 ~", ".styczeń ~", "..05", "..20 -", ".marzec", "2023", "brak"], Lines(p));
        p.Rows[1].IsChecked = false; // some → all
        Assert.True(p.Rows[1].IsChecked);
        p.Rows[1].IsChecked = false;
        p.Rows[5].IsChecked = false;
        Assert.Equal(["2024 ~", ".styczeń -", "..05 -", "..20 -", ".marzec", "2023 -", "brak"], Lines(p));
        p.Rows[0].IsOpen = false;
        Assert.Equal(["2024 ~", "2023 -", "brak"], Lines(p));
        p.Accept();
        var f = Assert.IsType<ValueFilter>(h.Sheet.Filter!.Columns[0].Criteria);
        Assert.Equal([new DateGroup("month", 2024, 3)], f.Dates);
        Assert.Equal(["brak"], f.Values);
        Assert.Equal([true, true, false, true, true, false], Hidden(h, 6));
        // opened again it shows what is set
        p = Open(h, 0);
        Assert.Equal(["2024 ~", "2023 -", "brak"], Lines(p));
        h.Key(Key.Z, ctrl: true);
        Assert.DoesNotContain(true, Hidden(h, 6));
    });

    [Fact]
    public void ASearchFindsMonthsAndTakesOnlyWhatItFound() => With(h =>
    {
        Dates(h);
        var p = Open(h, 0);
        Assert.Equal(["2024", "2023", "brak"], Lines(p)); // dates are known as dates before anything is searched
        p.Find("stycz");
        Assert.Equal(["2024", ".styczeń", "..05", "..20"], Lines(p));
        p.Accept();
        // March was not found, so it is not the whole year
        Assert.Equal([new DateGroup("month", 2024, 1)], Assert.IsType<ValueFilter>(h.Sheet.Filter!.Columns[0].Criteria).Dates);
        Assert.Equal([false, false, true, true, false, true], Hidden(h, 6));
    });

    [Fact]
    public void DaysAreKeptApartWhateverTheFormatShows() => With(h =>
    {
        Dates(h);
        h.Book.Editor.SetNumberFormat(h.Sheet, new[] { ViewHarness.R("A2:A6") }, "mmm yyyy");
        var p = Open(h, 0);
        p.Rows[0].IsOpen = true;
        p.Rows[1].IsOpen = true;
        Assert.Equal(["..05", "..20"], Lines(p)[2..4]);
        // by the value of a cell: that day
        h.Select("A3");
        h.View.FilterBy(color: false);
        Assert.Equal([true, false, true, true, true, true], Hidden(h, 6));
    });

    [Fact]
    public void TheKeyboardWalksThroughTheList() => With(h =>
    {
        Dates(h);
        var p = Open(h, 0);
        Assert.False(p.WalkKey(Key.Space)); // still typing in the search field
        Assert.True(p.WalkKey(Key.Down));
        Assert.True(p.WalkKey(Key.Right));
        Assert.Equal(["2024", ".styczeń", ".marzec", "2023", "brak"], Lines(p));
        p.WalkKey(Key.Down);
        p.WalkKey(Key.Space);
        Assert.Equal(".styczeń -", Lines(p)[1]);
        p.WalkKey(Key.Left); // to its year, then folded
        p.WalkKey(Key.Left);
        Assert.Equal(["2024 ~", "2023", "brak"], Lines(p));
        p.WalkKey(Key.Up);
        Assert.False(p.WalkKey(Key.Space));
    });

    [Fact]
    public void TheButtonsShowTheOrder() => With(h =>
    {
        h.Fill("A1", ["Miasto", "Kwota"], ["Kraków", 5], ["Gdańsk", 7], ["Łódź", 9]).Select("A1").Key(Key.L, shift: true, ctrl: true);
        byte Button(string cell) => h.View.Surface.Content!.Look(ViewHarness.C(cell).Row, ViewHarness.C(cell).Column)!.FilterButton;
        Assert.Equal((1, 1), (Button("A1"), Button("B1")));
        h.View.SortRange(ViewHarness.R("A1:B4"), new SortKey(1, Descending: true));
        Assert.Equal((1, 4), (Button("A1"), Button("B1")));
        h.Book.Editor.SetFilterCriteria(h.Sheet, null, 1, new CustomFilter(CompareOp.Greater, "6"));
        Assert.Equal((1, 6), (Button("A1"), Button("B1")));
        GridHarness.Save(GridHarness.Draw(h.View, 420, 240), "view-sorted");
        h.Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true);
        Assert.Equal((1, 1), (Button("A1"), Button("B1")));
    });
}
