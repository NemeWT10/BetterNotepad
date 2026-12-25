using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>What only the mouse could reach before: the tabs, the notes over the sheet, the cards of cells, the menu.</summary>
public sealed class KeyboardTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    [Fact]
    public void WalkingAlongTheTabs() => With(h =>
    {
        h.View.AddSheet();
        h.View.AddSheet();
        var tabs = h.View.Tabs;
        h.Key(Key.F6);
        Assert.Equal("Arkusz3", tabs.KeyboardTab);
        tabs.Press(Key.Left);
        tabs.Press(Key.Left);
        Assert.Equal(("Arkusz1", "Arkusz3"), (tabs.KeyboardTab, h.Sheet.Name)); // looking is not choosing
        GridHarness.Save(GridHarness.Draw(h.View, 500, 200), "view-tabs-keyboard");
        tabs.Press(Key.Enter);
        Assert.Equal("Arkusz1", h.Sheet.Name);
        h.Key(Key.F6);
        tabs.Press(Key.Apps);
        Assert.Contains(h.View.CurrentMenu!.Items.OfType<MenuItem>(), i => (string)i.Header == h.View.Labels["tab.rename"]);
        tabs.Press(Key.End);
        tabs.Press(Key.Right);
        Assert.Equal("+", tabs.KeyboardTab);
        tabs.Press(Key.Right);
        tabs.Press(Key.Enter);
        Assert.Equal(4, h.Book.Sheets.Count);
        // nothing can be added to what is only read
        h.View.IsReadOnly = true;
        h.Key(Key.F6);
        tabs.Press(Key.End);
        tabs.Press(Key.Right);
        Assert.NotEqual("+", tabs.KeyboardTab);
    });

    [Fact]
    public void TheNoteAboutAnInputIsReached() => With(h =>
    {
        h.View.ExcelLikeInput = true;
        h.Type("B2", "1-2");
        Assert.NotNull(h.View.CurrentChip);
        h.Key(Key.F6);
        var visit = h.View.Visit!;
        visit.Press(Key.Right);
        Assert.Equal(1, visit.At); // the cross
        visit.Press(Key.Right);
        Assert.Equal(0, visit.At);
        visit.Press(Key.Enter);
        Assert.Equal("1-2", h.Text("B2"));
        Assert.Null(h.View.CurrentChip);
        // without anything to click F6 goes to the tabs at once
        h.Key(Key.F6);
        Assert.Null(h.View.Visit);
        Assert.NotNull(h.View.Tabs.KeyboardTab);
    });

    [Fact]
    public void TheCardOfACellOpensForTheKeyboard() => With(h =>
    {
        h.Fill("A1", [5, 0]).Type("C1", "=A1/B1").Type("D1", "=C1+1").Select("D1");
        h.Key(Key.F10, shift: true, alt: true);
        h.View.Visit!.Press(Key.Enter); // "show the cell it comes from"
        Assert.Equal("C1", h.Active);
        h.Select("A9").Key(Key.F10, shift: true, alt: true);
        Assert.Null(h.View.Visit); // nothing to tell about an empty cell
    });

    [Fact]
    public void TheMenuKey() => With(h =>
    {
        h.Select("B2").Key(Key.Apps);
        Assert.Contains(h.View.CurrentMenu!.Items.OfType<MenuItem>(), i => (string)i.Header == h.View.Labels["paste.special"]);
        h.View.InsertShape("rect");
        h.Key(Key.F10, shift: true);
        Assert.Contains(h.View.CurrentMenu!.Items.OfType<MenuItem>(), i => (string)i.Header == h.View.Labels["object.alt"]);
    });
}
