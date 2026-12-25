using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>The pane with the fields against a host that only remembers: check marks, search, boxes, dragging, menus, deferred updates.</summary>
public sealed class FieldPaneTests
{
    private sealed class Host(bool polish = true) : IFieldPaneHost
    {
        public FieldPane Pane = null!;
        public PivotTable Table = PivotSales.Table();
        public List<string> Asked = [];
        public string? Refuses;
        public SheetLabels Labels { get; } = SheetLabels.In(polish);
        public PivotMemory Memory { get; } = new();

        public string? Apply(PivotTable changed, string action)
        {
            Asked.Add(action);
            if (Refuses is not null) return Refuses;
            Table = changed;
            Pane.Show(Table, false, false);
            return null;
        }

        public string Explain(PivotException refusal) => Labels["pivot.no." + refusal.Reason];
        public string? PlaceDates(int field, PivotAxis area, int position) => Apply(Table.Place(field, area, position), "dates");
        public void FieldSettings(int field) => Asked.Add("field " + field);
        public void ValueSettings(int index) => Asked.Add("value " + index);
        public void OpenFilter(int field, FrameworkElement anchor) => Asked.Add("filter " + field);
        public void AddSlicer(int field, bool timeline) => Asked.Add((timeline ? "timeline " : "slicer ") + field);
        public void Refresh() => Asked.Add("refresh");
        public void ClosePane() => Asked.Add("close");
        public void FocusSheet() => Asked.Add("sheet");
        public void Open(ContextMenu menu) => Asked.Add("menu " + menu.Items.Count);
    }

    private static void With(Action<Host, FieldPane> test) => GridHarness.OnUi(() =>
    {
        var host = new Host();
        var pane = host.Pane = new FieldPane(host);
        pane.Resources.MergedDictionaries.Add(TestTheme.Daylight());
        pane.Show(host.Table, false, false);
        GridHarness.Arrange(pane, 288, 640);
        test(host, pane);
    });

    [Fact]
    public void CheckMarksPutFieldsWhereExcelDoes() => With((host, pane) =>
    {
        Assert.Equal(PivotSales.Header, pane.Rows.Select(r => r.Name));
        pane.Rows[PivotSales.Region].IsChecked = true;
        pane.Rows[PivotSales.Amount].IsChecked = true;
        Assert.Equal(["Region"], pane.NamesIn(PivotAxis.Row));
        Assert.Equal(["Suma z Kwota"], pane.NamesIn(PivotAxis.Value));
        Assert.Equal("#,##0.00\\ \"zł\"", host.Table.ValueFields[0].NumberFormat); // money stays money
        pane.Rows[PivotSales.Pieces].IsChecked = true;
        Assert.Equal(["Wartości"], pane.NamesIn(PivotAxis.Column));
        pane.Rows[PivotSales.Amount].IsChecked = false;
        Assert.Empty(pane.NamesIn(PivotAxis.Column));
        Assert.Equal(["Suma z Sztuki"], pane.NamesIn(PivotAxis.Value));
    });

    [Fact]
    public void FieldsAreDraggedIntoBetweenAndOutOfTheBoxes() => With((host, pane) =>
    {
        Point Middle(PivotAxis a, double part = 0.9) => pane.Area(a).List.TranslatePoint(new Point(40, pane.Area(a).List.ActualHeight * part), pane);
        void Drag(PivotPart part, Point to)
        {
            pane.StartDrag(part, "x");
            pane.DragTo(to);
            pane.EndDrag(true);
            pane.UpdateLayout();
        }
        Drag(new(PivotAxis.None, PivotSales.Region), Middle(PivotAxis.Row));
        Drag(new(PivotAxis.None, PivotSales.City), Middle(PivotAxis.Row));
        Assert.Equal(["Region", "Miasto"], pane.NamesIn(PivotAxis.Row));
        Drag(new(PivotAxis.Row, PivotSales.City), pane.Area(PivotAxis.Row).List.TranslatePoint(new Point(40, 2), pane));
        Assert.Equal(["Miasto", "Region"], pane.NamesIn(PivotAxis.Row));
        Drag(new(PivotAxis.Row, PivotSales.City), Middle(PivotAxis.Column));
        Assert.Equal(["Miasto"], pane.NamesIn(PivotAxis.Column));
        Drag(new(PivotAxis.Column, PivotSales.City), Middle(PivotAxis.Value));
        Assert.Equal(["Liczba z Miasto"], pane.NamesIn(PivotAxis.Value));
        Assert.Empty(pane.NamesIn(PivotAxis.Column));
        // beside the boxes: out of the report
        Drag(new(PivotAxis.Value, PivotSales.City, 0), new Point(40, 100));
        Assert.Empty(pane.NamesIn(PivotAxis.Value));
        // given up: nothing happens
        pane.StartDrag(new(PivotAxis.Row, PivotSales.Region), "Region");
        pane.DragTo(new Point(40, 100));
        pane.Press(Key.Escape, ModifierKeys.None);
        Assert.False(pane.IsDragging);
        Assert.Equal(["Region"], pane.NamesIn(PivotAxis.Row));
    });

    [Fact]
    public void DeferredChangesWaitAndBecomeOneStep() => With((host, pane) =>
    {
        pane.Defers = true;
        pane.Rows[PivotSales.Region].IsChecked = true;
        pane.Rows[PivotSales.Amount].IsChecked = true;
        Assert.True(pane.HasPending);
        Assert.Empty(host.Asked);
        Assert.Equal(["Region"], pane.NamesIn(PivotAxis.Row));
        Assert.Equal(0, host.Table.RowFields.Count);
        pane.Take();
        Assert.Equal(["Edit.PivotFields"], host.Asked);
        Assert.False(pane.HasPending);
        Assert.Equal(1, host.Table.RowFields.Count);
    });

    [Fact]
    public void ARefusalIsSaidAndTheOldStateStays() => With((host, pane) =>
    {
        host.Refuses = "Nie da się";
        pane.Rows[PivotSales.Region].IsChecked = true;
        Assert.Equal("Nie da się", pane.Note);
        Assert.False(pane.Rows[PivotSales.Region].IsChecked);
        host.Refuses = null;
        pane.Rows[PivotSales.Region].IsChecked = true;
        Assert.Null(pane.Note);
    });

    [Fact]
    public void MenusOfferWhatIsPossible() => With((host, pane) =>
    {
        pane.Rows[PivotSales.Region].IsChecked = true;
        pane.Rows[PivotSales.City].IsChecked = true;
        var m = pane.ChipMenu(new(PivotAxis.Row, PivotSales.City)).Items.OfType<MenuItem>().ToDictionary(i => (string)i.Header, i => i);
        Assert.False(m["Przenieś w dół"].IsEnabled);
        m["Przenieś w górę"].RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Assert.Equal(["Miasto", "Region"], pane.NamesIn(PivotAxis.Row));
        m = pane.ChipMenu(new(PivotAxis.Row, PivotSales.City)).Items.OfType<MenuItem>().ToDictionary(i => (string)i.Header, i => i);
        m["Przenieś na koniec"].RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Assert.Equal(["Region", "Miasto"], pane.NamesIn(PivotAxis.Row));
        m["Ustawienia pola…"].RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Assert.Equal("field 2", host.Asked[^1]);
        var f = pane.FieldMenu(PivotSales.Date).Items.OfType<MenuItem>().ToDictionary(i => (string)i.Header, i => i);
        Assert.True(f["Dodaj jako oś czasu"].IsEnabled);
        Assert.False(pane.FieldMenu(PivotSales.Region).Items.OfType<MenuItem>().Single(i => (string)i.Header == "Dodaj jako oś czasu").IsEnabled);
    });

    [Theory]
    [InlineData("Daylight")]
    [InlineData("Graphite")]
    [InlineData("Aurora")]
    public void Pictures(string theme) => GridHarness.OnUi(() =>
    {
        foreach (var layout in Enum.GetValues<PivotPaneLayout>())
        {
            var host = new Host(polish: theme != "Graphite");
            var pane = host.Pane = new FieldPane(host);
            pane.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
            pane.Show(host.Table, false, stale: layout == PivotPaneLayout.Stacked);
            foreach (var f in new[] { PivotSales.Region, PivotSales.City, PivotSales.Pieces, PivotSales.Amount }) pane.Rows[f].IsChecked = true;
            pane.Change(t => t.Move(new(PivotAxis.None, PivotSales.Seller), PivotAxis.Page).ShowItems(PivotSales.Region, new HashSet<int> { 0, 1 }));
            pane.Arrange(layout);
            GridHarness.Arrange(pane, layout == PivotPaneLayout.SideBySide ? 380 : 288, 640);
            if (layout == PivotPaneLayout.Stacked)
            {
                pane.StartDrag(new(PivotAxis.None, PivotSales.Product), "Produkt");
                pane.DragTo(pane.Area(PivotAxis.Row).List.TranslatePoint(new Point(30, 30), pane));
            }
            GridHarness.Save(GridHarness.Draw(pane, layout == PivotPaneLayout.SideBySide ? 380 : 288, 640, 144), $"pivot-pane-{theme}-{layout}");
        }
    });
}
