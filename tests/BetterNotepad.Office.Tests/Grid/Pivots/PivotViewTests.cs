using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Reports in the sheet view: pane, arrows, "+" and "-", double clicks, dragging, menus, forms, typing, refreshing.</summary>
public sealed class PivotViewTests
{
    private static void With(Action<PivotHarness> test, Func<PivotTable, PivotTable>? arrange = null, bool polish = true) => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: arrange ?? PivotHarness.Usual, polish: polish);
        test(h);
        Assert.Empty(h.View.Messages);
    });

    // ───────────── the pane ─────────────

    [Fact]
    public void ThePaneComesWithTheReportAndChangesIt() => With(h =>
    {
        h.Sheet.Selection!.Select(new CellRef(60, 20));
        Assert.Null(h.Sheet.Pane);
        h.AtValue();
        var pane = h.Sheet.Pane!;
        Assert.Equal(["Region", "Miasto"], pane.NamesIn(PivotAxis.Row));
        pane.Rows[PivotSales.Pieces].IsChecked = true;
        Assert.Equal(2, h.Table.ValueFields.Count);
        Assert.Equal(["Produkt", "Wartości"], pane.NamesIn(PivotAxis.Column));
        h.Sheet.Undo();
        Assert.Equal(["Produkt"], h.Sheet.Pane!.NamesIn(PivotAxis.Column));
        h.AtValue().Run("sheet.pivot.list");
        Assert.Null(h.Sheet.Pane);
        h.Run("sheet.pivot.list");
        Assert.NotNull(h.Sheet.Pane);
        h.Sheet.ShowSheet(h.Data);
        Assert.Null(h.Sheet.Pane);
    });

    [Fact]
    public void AnEmptyReportSaysWhatToDoAndIsFilledFromThePane() => With(h =>
    {
        h.Sheet.Selection!.Select(h.Book.Pivot(h.Key)!.Range.TopLeft);
        Assert.Single(h.Sheet.Surface.EmptyReports);
        h.Sheet.Pane!.Rows[PivotSales.Region].IsChecked = true;
        h.Sheet.Pane!.Rows[PivotSales.Amount].IsChecked = true;
        Assert.Empty(h.Sheet.Surface.EmptyReports);
        Assert.NotNull(h.Sheet.Pane); // the active cell stays in the report although it became smaller
        Assert.EndsWith("zł", h.TextAt(h.Lines.Body.TopLeft).Trim());
    }, static t => t);

    // ───────────── mouse ─────────────

    [Fact]
    public void TheButtonsFoldAndUnfold() => With(h =>
    {
        var cell = h.Find(static c => c is { Expanded: true });
        var rows = h.Lines.Rows.Count;
        void Click()
        {
            var look = h.Sheet.Surface.Content!.Look(cell.Row, cell.Column)!;
            Assert.NotEqual(0, look.FoldButton);
            h.Sheet.Click(PivotHarness.Middle(CellMarks.FoldButtonRect(h.Pixels(cell), look.Style.Alignment, CellMetrics.IndentStep(h.Book.Styles.NormalFont), h.Sheet.Surface.Scale)));
        }
        Click();
        Assert.Equal(rows - 2, h.Lines.Rows.Count);
        Click();
        Assert.Equal(rows, h.Lines.Rows.Count);
        // a double click on the label does the same
        h.Sheet.Click(new Point(h.Pixels(cell).Right - 12, PivotHarness.Middle(h.Pixels(cell)).Y), clicks: 2);
        Assert.Equal(rows - 2, h.Lines.Rows.Count);
        Assert.False(h.Sheet.IsEditing);
    });

    [Fact]
    public void ADoubleClickOnAValueShowsItsRows() => With(h =>
    {
        var cell = h.Find(static c => c is { Kind: PivotCellKind.Value, IsTotal: false });
        var sheets = h.Book.Sheets.Count;
        h.Sheet.Click(PivotHarness.Middle(h.Pixels(cell)), clicks: 2);
        Assert.Equal(sheets + 1, h.Book.Sheets.Count);
        Assert.NotSame(h.Report, h.Sheet.Sheet);
        Assert.Single(h.Sheet.Sheet!.Tables);
    });

    [Fact]
    public void AnItemIsDraggedToAnotherPlace() => With(h =>
    {
        string[] Order() => [.. h.Table.Fields[PivotSales.Region].Items.Select(i => h.Table.ItemText(PivotSales.Region, i.Item))];
        Assert.Equal("Zachód", Order()[^1]);
        var to = h.AtItem(PivotSales.Region, Order()[0]).Sheet.Selection!.Active;
        var from = h.AtItem(PivotSales.Region, "Zachód").Sheet.Selection!.Active;
        var edge = h.Pixels(from);
        h.Sheet.DragMouse(new Point(edge.X + 40, edge.Y), new Point(edge.X + 40, h.Pixels(to).Y + 3));
        Assert.Equal("Zachód", Order()[0]);
        Assert.Equal(PivotSortOrder.Manual, h.Table.Fields[PivotSales.Region].Sort);
        Assert.Equal("Zachód", h.TextAt(h.Sheet.Selection.Active));
    });

    // ───────────── filters ─────────────

    [Fact]
    public void TheArrowOpensTheItemsAndTheyFilter() => With(h =>
    {
        var cell = h.Find(static c => c is { HasFilterButton: true, Axis: PivotAxis.Row });
        h.Sheet.Click(PivotHarness.Middle(CellMarks.FilterButtonRect(h.Pixels(cell), h.Sheet.Surface.Scale)));
        var popup = h.Sheet.PivotFilterWindow!;
        Assert.Equal(PivotSales.Region, popup.Field);
        Assert.Equal(4, popup.Shown.Count);
        foreach (var e in popup.Shown.Where(static e => e.Text != "Wschód")) e.IsChecked = false;
        popup.Accept();
        Assert.Equal(["Białystok", "Lublin"], h.Lines.Rows.Where(static r => r.Kind == PivotLineKind.Item).Select(r => h.Table.ItemText(PivotSales.City, r.Items[1].Item)).Order());
        Assert.True(h.Table.IsFiltered(PivotSales.Region));
        // searching chooses what it finds
        h.Sheet.OpenPivotFilter([PivotSales.Product], h.Sheet, default);
        h.Sheet.PivotFilterWindow!.Find("śl");
        h.Sheet.PivotFilterWindow!.Accept();
        Assert.Equal("Śliwki", h.Table.ItemText(PivotSales.Product, h.Lines.Columns[0].Items[0].Item));
        h.AtValue().Run("sheet.pivot.clear.filters");
        Assert.False(h.Table.IsFiltered(PivotSales.Region));
        Assert.False(h.Table.IsFiltered(PivotSales.Product));
    });

    [Fact]
    public void APageFilterChoosesOneOrAll() => With(h =>
    {
        h.At(static c => c.Kind == PivotCellKind.PageValue);
        Assert.True(h.Sheet.HandleKey(Key.Down, false, false, alt: true));
        h.Sheet.PivotFilterWindow!.Pick("Anna");
        h.Sheet.PivotFilterWindow!.Accept();
        Assert.Equal("Anna", h.TextAt(h.Find(static c => c.Kind == PivotCellKind.PageValue)));
        h.Sheet.OpenPivotFilter([PivotSales.Seller], h.Sheet, default);
        h.Sheet.PivotFilterWindow!.Pick(null);
        h.Sheet.PivotFilterWindow!.Accept();
        Assert.Equal("(Wszystko)", h.TextAt(h.Find(static c => c.Kind == PivotCellKind.PageValue)));
    }, static t => PivotHarness.Usual(t).Place(PivotSales.Seller, PivotAxis.Page));

    [Fact]
    public void ConditionsAreAskedFor() => With(h =>
    {
        h.AtItem(PivotSales.Region, "Wschód");
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.CaptionContains);
        Assert.Null(h.Form(("one", "n")));
        Assert.All(h.Lines.Rows.Where(static r => r.Kind == PivotLineKind.Item), r => Assert.Contains("n", h.Table.ItemText(PivotSales.City, r.Items[1].Item)));
        h.AtValue();
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.ValueGreaterThan);
        Assert.Equal("Podaj liczbę", h.Form(("one", "dużo")));
        Assert.Null(h.Form(("one", "1,5")));
        Assert.Equal("1.5", h.Table.Filters[h.Table.Filters.Count - 1].Value1);
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.Count);
        Assert.Null(h.Form(("count", 3.0)));
        Assert.Equal(PivotFilterKind.Count, h.Table.Filters[h.Table.Filters.Count - 1].Kind);
    });

    // ───────────── menus and ribbon ─────────────

    [Fact]
    public void TheMenuDoesWhatItSays() => With(h =>
    {
        h.AtItem(PivotSales.Region, "Wschód").Menu("Zwiń");
        Assert.True(h.Table.Fields[PivotSales.Region].Items.Single(i => h.Table.ItemText(PivotSales.Region, i.Item) == "Wschód").Collapsed);
        h.AtItem(PivotSales.Region, "Wschód").Menu("Rozwiń całe pole");
        h.AtItem(PivotSales.Region, "Wschód").Menu("Przenieś „Wschód” na początek");
        Assert.Equal("Wschód", h.Table.ItemText(PivotSales.Region, h.Table.Fields[PivotSales.Region].Items[0].Item));
        h.AtItem(PivotSales.Region, "Wschód").Menu("Ukryj zaznaczone elementy");
        Assert.DoesNotContain(h.Lines.Rows, r => r.Items.Count > 0 && h.Table.ItemText(PivotSales.Region, r.Items[0].Item) == "Wschód");
        h.AtValue().Menu("Średnia");
        Assert.Equal((PivotFunction.Average, "Średnia z Kwota"), (h.Table.ValueFields[0].Function, h.Table.ValueFields[0].Name));
        h.AtValue().Menu("% sumy końcowej");
        Assert.Equal(PivotShowAs.PercentOfGrandTotal, h.Table.ValueFields[0].ShowAs);
        h.AtValue().Menu("Sortuj od największych do najmniejszych");
        Assert.Equal((PivotSortOrder.Descending, 0), (h.Table.Fields[PivotSales.City].Sort, h.Table.Fields[PivotSales.City].SortValue));
        h.AtItem(PivotSales.City, "Gdańsk").Menu("Usuń „Miasto”");
        Assert.Equal(1, h.Table.RowFields.Count);
    });

    [Fact]
    public void TheRibbonChangesTheLayout() => With(h =>
    {
        h.AtItem(PivotSales.Region, "Wschód").Run("sheet.pivot.form.set", "tabular");
        Assert.Equal(PivotForm.Tabular, h.Table.Fields[PivotSales.Region].Form);
        Assert.Equal("tabular", h.Commands.State("sheet.pivot.form.set").Value);
        h.Run("sheet.pivot.subtotals.set", "none");
        Assert.DoesNotContain(h.Lines.Rows, static r => r.Kind == PivotLineKind.Subtotal);
        h.Run("sheet.pivot.totals.set", "rows");
        Assert.Equal((true, false), (h.Table.Options.RowGrandTotals, h.Table.Options.ColumnGrandTotals));
        h.Run("sheet.pivot.style", "PivotStyleMedium9");
        h.Run("sheet.pivot.rowbands");
        Assert.Equal(("PivotStyleMedium9", true), (h.Table.Style.Name, h.Table.Style.RowStripes));
        h.Run("sheet.pivot.name", "Sprzedaż");
        Assert.Equal("Sprzedaż", h.Table.Name);
        h.AtItem(PivotSales.Region, "Wschód").Run("sheet.pivot.field", "Strona kraju");
        Assert.Equal("Strona kraju", h.Table.NameOf(PivotSales.Region));
        h.Run("sheet.pivot.select.set", "values");
        Assert.Equal(h.Lines.Body, h.Sheet.Selection!.Current);
        h.Run("sheet.pivot.select.set", "all");
        Assert.True(h.Sheet.HandleKey(Key.Delete, false, false, false));
        Assert.Null(h.Book.Pivot(h.Key));
        h.Sheet.Undo();
        Assert.NotNull(h.Book.Pivot(h.Key));
    });

    [Fact]
    public void TheGalleryShowsEveryStyle() => With(h =>
    {
        h.AtValue();
        var styles = h.Commands.Choices("sheet.pivot.style");
        Assert.Equal(84, styles.Count);
        Assert.All(styles, static s => Assert.IsType<PivotLook>(s.Look));
    });

    // ───────────── forms ─────────────

    private static T Control<T>(PivotHarness h, string key) where T : FrameworkElement => (T)h.Sheet.LastForm!.AllFields.OfType<FormCustom>().First(f => f.Key == key).Element;

    [Fact]
    public void FieldAndValueSettings() => With(h =>
    {
        h.AtItem(PivotSales.Region, "Wschód").Run("sheet.pivot.field.settings");
        Assert.Null(h.Form(("name", "Obszar"), ("subtotals", 1), ("form", (int)PivotForm.Outline), ("repeat", true)));
        var f = h.Table.Fields[PivotSales.Region];
        Assert.Equal(("Obszar", PivotSubtotals.None, PivotForm.Outline, true), (f.Caption, f.Subtotals, f.Form, f.RepeatLabels));
        h.AtValue().Run("sheet.pivot.field.settings");
        Assert.Null(h.Form(("function", (int)PivotFunction.Max), ("name", "Największa"), ("format", "0.0")));
        Assert.Equal(("Największa", PivotFunction.Max, "0.0"), (h.Table.ValueFields[0].Name, h.Table.ValueFields[0].Function, h.Table.ValueFields[0].NumberFormat));
        h.AtValue();
        h.Sheet.OpenPivotValue(0, 1, PivotShowAs.Difference);
        Assert.Null(h.Form(("baseField", 0), ("baseItem", 0)));
        Assert.Equal((PivotShowAs.Difference, PivotSales.Region, PivotValueField.Previous), (h.Table.ValueFields[0].ShowAs, h.Table.ValueFields[0].BaseField, h.Table.ValueFields[0].BaseItem));
    });

    [Fact]
    public void OptionsAreOneStep() => With(h =>
    {
        h.AtValue().Run("sheet.pivot.options");
        Assert.Null(h.Form(("name", "Raport roczny"), ("emptyText", "–"), ("fit", false), ("refreshOnOpen", true), ("missing", 1)));
        Assert.Equal(("Raport roczny", "–", false, true, 0), (h.Table.Name, h.Table.Options.EmptyText, h.Table.Options.FitColumns, h.Table.Cache.RefreshOnOpen, h.Table.Cache.KeepMissingItems));
        h.Sheet.Undo();
        Assert.NotEqual("Raport roczny", h.Table.Name);
        Assert.False(h.Table.Cache.RefreshOnOpen);
    });

    [Fact]
    public void DatesAreGroupedAndUngrouped() => With(h =>
    {
        h.At(static c => c is { Kind: PivotCellKind.RowItem, Field: PivotSales.Date, IsTotal: false }).Run("sheet.pivot.group");
        Assert.Equal("Zaznacz co najmniej jedną jednostkę", h.Form(("units", PivotDateUnits.None)));
        Assert.Null(h.Form(("units", PivotDateUnits.Months | PivotDateUnits.Years)));
        Assert.Equal(2, h.Table.RowFields.Count);
        h.At(static c => c is { Kind: PivotCellKind.RowItem, IsTotal: false }).Run("sheet.pivot.ungroup");
        Assert.Equal(1, h.Table.RowFields.Count);
    }, static t => t.Place(PivotSales.Date, PivotAxis.Row).AddValue(PivotSales.Amount));

    [Fact]
    public void SelectedItemsBecomeAGroup() => With(h =>
    {
        var a = h.AtItem(PivotSales.Product, "Jabłka").Sheet.Selection!.Active;
        h.AtItem(PivotSales.Product, "Gruszki");
        h.Sheet.Selection.Add(new CellRange(a), toggle: false);
        Assert.True(h.Sheet.HandleKey(Key.Right, shift: true, ctrl: false, alt: true));
        Assert.Equal(2, h.Table.RowFields.Count);
        Assert.IsType<PivotItemGrouping>(h.Table.Cache.Fields[h.Table.RowFields[0]].Group);
    }, static t => t.Place(PivotSales.Product, PivotAxis.Row).AddValue(PivotSales.Amount));

    [Fact]
    public void ACalculatedFieldIsMadeChangedAndRefused() => With(h =>
    {
        h.AtValue().Run("sheet.pivot.calc.field");
        Assert.NotNull(h.Form(("name", "Podatek"), ("formula", "=Nieznane*2")));
        Assert.Null(h.Form(("name", "Podatek"), ("formula", "=Kwota*0,23")));
        Assert.Contains(h.Table.Cache.Fields, static f => f is { Name: "Podatek", IsCalculated: true });
        h.AtValue().Run("sheet.pivot.calc.field");
        Control<ComboBox>(h, "which").SelectedIndex = 1;
        Assert.Contains("0,23", Control<TextBox>(h, "formula").Text);
    });

    [Fact]
    public void AReportIsMadeFromTheDataAndPicksItsPlaceOnTheSheet() => With(h =>
    {
        h.Sheet.ShowSheet(h.Data);
        h.Sheet.Selection!.Select(new CellRef(4, 2));
        h.Run("sheet.pivot.new");
        Assert.Contains("Dane", (string)h.Sheet.LastForm!.AllFields.OfType<FormCustom>().First(f => f.Key == "source").Read());
        Assert.NotNull(h.Form(("source", "Dane!nic")));
        // the button beside the place: the sheet is selected on, Enter brings the form back
        ((Button)Control<StackPanel>(h, "place").Children[1]).RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Assert.True(h.Sheet.IsPicking);
        h.Sheet.Selection.Select(new CellRef(2, 10));
        Assert.True(h.Sheet.HandleKey(Key.Enter, false, false, false));
        Assert.False(h.Sheet.IsPicking);
        Assert.Equal(new CellRef(4, 2), h.Sheet.Selection.Active);
        Assert.Null(h.Form());
        Assert.Equal(new CellRef(2, 10), h.Book.Pivot(h.Sheet.ActivePivot!.Key)!.Range.TopLeft);
        Assert.Same(h.Data, h.Sheet.Sheet);
        // the suggestions make one on a new sheet
        h.Sheet.Selection.Select(new CellRef(4, 2));
        h.Run("sheet.pivot.recommended");
        Assert.Null(h.Form(("idea", 0)));
        Assert.True(h.Sheet.ActivePivot!.ValueFields.Count > 0);
    });

    // ───────────── typing, formulas, refreshing ─────────────

    [Fact]
    public void TypingRenamesLabelsButNotNumbers() => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: PivotHarness.Usual);
        h.AtItem(PivotSales.Region, "Wschód");
        Assert.True(h.Sheet.BeginEdit("Ściana wschodnia"));
        Assert.True(h.Sheet.CommitEdit());
        Assert.Equal("Ściana wschodnia", h.TextAt(h.Sheet.Selection!.Active));
        Assert.Empty(h.View.Messages);
        h.AtValue();
        Assert.False(h.Sheet.BeginEdit("5"));
        Assert.Contains("raportu", h.View.Messages.Single());
    });

    [Fact]
    public void AClickIntoAReportWritesGetPivotData() => With(h =>
    {
        var value = h.Find(static c => c is { Kind: PivotCellKind.Value, IsTotal: false });
        h.Sheet.Selection!.Select(new CellRef(40, 12));
        Assert.True(h.Sheet.BeginEdit("="));
        Assert.True(h.Sheet.PointAt(value));
        Assert.StartsWith("=WEŹDANETABELI(", h.Sheet.EditorBox.Text);
        Assert.True(h.Sheet.CommitEdit());
        Assert.Equal(h.Report.Value(value.Row, value.Column).Number, h.Report.Value(40, 12).Number);
    });

    [Fact]
    public void AChangedSourceIsNoticedAndRefreshed() => With(h =>
    {
        h.AtValue();
        h.Book.Editor.SetValue(h.Data, 1, PivotSales.Amount, CellValue.Of(1_000_000));
        Assert.True(h.Sheet.IsStale(h.Table));
        var widths = Enumerable.Range(0, 6).Select(c => h.Report.ColumnPixels(c)).ToArray();
        h.Sheet.RefreshPivot();
        Assert.False(h.Sheet.IsStale(h.Table));
        Assert.True(h.Report.Value(h.Lines.Table.Bottom, h.Lines.Table.Right).Number > 1_000_000);
        Assert.All(Enumerable.Range(0, 6), c => Assert.True(h.Report.ColumnPixels(c) >= widths[c]));
    });

    [Fact]
    public void AReportAsksBeforeItCoversCells() => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: PivotHarness.Usual);
        var below = h.Book.Pivot(h.Key)!.Range.Bottom + 1;
        h.Book.Editor.SetValue(h.Report, below, 0, CellValue.Of("ważne"));
        h.AtValue();
        h.View.Answer = false;
        h.Sheet.Pane!.Rows[PivotSales.Seller].IsChecked = true;
        Assert.Single(h.View.Questions);
        Assert.False(h.Sheet.Pane!.Rows[PivotSales.Seller].IsChecked);
        Assert.Equal("ważne", h.Report.Text(below, 0).Text);
        h.View.Answer = true;
        h.Sheet.Pane!.Rows[PivotSales.Seller].IsChecked = true;
        Assert.True(h.Sheet.Pane!.Rows[PivotSales.Seller].IsChecked);
        Assert.False(h.Book.Editor.PivotsMayCover);
    });
}
