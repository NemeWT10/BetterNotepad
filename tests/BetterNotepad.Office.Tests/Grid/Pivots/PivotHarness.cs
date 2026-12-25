using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>A workbook with invented sales on the sheet "Dane" and a report beside it on "Raport", in a view.</summary>
internal sealed class PivotHarness : IDisposable
{
    public PivotHarness(int rows = 200, Func<PivotTable, PivotTable>? arrange = null, bool polish = true, bool dark = false, string? theme = null, double width = 1200)
    {
        var book = Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English);
        Data = book.Sheets[0];
        book.Editor.RenameSheet(Data, "Dane");
        var values = new CellValue[rows + 1, PivotSales.Header.Length];
        for (var c = 0; c < PivotSales.Header.Length; c++) values[0, c] = CellValue.Of(PivotSales.Header[c]);
        for (var r = 0; r < rows; r++)
        {
            var row = PivotSales.Row(r);
            for (var c = 0; c < row.Length; c++) values[r + 1, c] = row[c] is double d ? CellValue.Of(d) : CellValue.Of((string)row[c]);
        }
        book.Editor.SetValues(Data, new CellRef(0, 0), values);
        book.Editor.SetNumberFormat(Data, new[] { new CellRange(1, 0, rows, 0) }, "yyyy\\-mm\\-dd");
        book.Editor.SetNumberFormat(Data, new[] { new CellRange(1, 6, rows, 6) }, "#,##0.00\\ \"zł\"");
        book.DigitWidth = CellMetrics.DigitWidth(book.Styles.NormalFont);
        book.Measurer = new SheetMeasurer();
        Source = new CellRange(0, 0, rows, PivotSales.Header.Length - 1);
        var made = book.Editor.CreatePivotOnNewSheet(book.Editor.PivotSourceFor(Data, new CellRange(3, 3, 3, 3)), Data, arrange);
        Key = made.Key;
        Report = book.Pivot(Key)!.Sheet;
        book.Editor.RenameSheet(Report, "Raport");
        View = new ViewHarness(book, polish, dark);
        if (theme is not null)
        {
            View.View.Resources.MergedDictionaries.Clear();
            View.View.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
        }
        View.View.ShowSheet(Report);
        GridHarness.Arrange(View.View, width, 640);
        Commands = SheetCommands.Connect(View.View);
    }

    public ViewHarness View { get; }
    public Workbook Book => View.Book;
    public WorkbookView Sheet => View.View;
    public Worksheet Data { get; }
    public Worksheet Report { get; }
    public CellRange Source { get; }
    public int Key { get; }
    public IRibbonCommands Commands { get; }

    public PivotTable Table => Book.Pivot(Key)!.Table;

    public PivotReport Lines => Book.PivotReport(Key)!;

    /// <summary>Regions and cities by products, amounts.</summary>
    public static PivotTable Usual(PivotTable t) => t.Place(PivotSales.Region, PivotAxis.Row).Place(PivotSales.City, PivotAxis.Row).Place(PivotSales.Product, PivotAxis.Column).AddValue(PivotSales.Amount);

    /// <summary>The first cell of the report that is what is asked for.</summary>
    public CellRef Find(Func<PivotCell, bool> what)
    {
        var r = Book.Pivot(Key)!.Range;
        for (var row = r.Top; row <= r.Bottom; row++)
            for (var column = r.Left; column <= r.Right; column++)
                if (Report.PivotCellAt(row, column) is { } c && what(c)) return new CellRef(row, column);
        throw new InvalidOperationException("No such cell in the report.");
    }

    public PivotHarness At(Func<PivotCell, bool> what)
    {
        Sheet.Selection!.Select(Find(what));
        return this;
    }

    public PivotHarness AtItem(int field, string text) => At(c => c.Kind is PivotCellKind.RowItem or PivotCellKind.ColumnItem && c.Field == field && !c.IsTotal && c.Item >= 0 && Table.ItemText(field, c.Item) == text);

    public PivotHarness AtValue() => At(static c => c is { Kind: PivotCellKind.Value, IsTotal: false, Row.Kind: PivotLineKind.Item });

    public string TextAt(CellRef c) => Report.Text(c.Row, c.Column).Text;

    public void Run(string command, object? value = null)
    {
        Assert.True(Commands.State(command).Enabled, command + " is off");
        Commands.Execute(command, value);
        GridHarness.Pump();
    }

    public static IEnumerable<MenuItem> Items(IEnumerable<object> menu) => menu.OfType<MenuItem>().SelectMany(static i => Items(i.Items.Cast<object>()).Prepend(i));

    public static string Header(MenuItem i) => i.Header as string ?? ((TextBlock)i.Header).Text;

    /// <summary>Chooses an entry of the context menu by its text.</summary>
    public void Menu(string text)
    {
        var item = Items(Sheet.PivotMenu()!).FirstOrDefault(i => Header(i) == text) ?? throw new InvalidOperationException($"no \"{text}\" in: " + string.Join(", ", Items(Sheet.PivotMenu()!).Select(Header)));
        Assert.True(item.IsEnabled, text + " is off");
        item.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        GridHarness.Pump();
    }

    public Rect Pixels(CellRef c) => Sheet.Surface.CellRect(new CellRange(c));

    public static Point Middle(Rect r) => new(r.X + r.Width / 2, r.Y + r.Height / 2);

    public string? Form(params (string Key, object Value)[] values)
    {
        var form = Sheet.LastForm ?? throw new InvalidOperationException("No form was opened.");
        var all = form.AllFields.Where(static f => f.Key.Length > 0).ToDictionary(static f => f.Key, static f => f switch
        {
            BetterNotepad.Office.Wpf.Controls.FormText t => (object)t.Value, BetterNotepad.Office.Wpf.Controls.FormNumber n => n.Value, BetterNotepad.Office.Wpf.Controls.FormCheck c => c.Value,
            BetterNotepad.Office.Wpf.Controls.FormChoice c => c.Value, BetterNotepad.Office.Wpf.Controls.FormCustom c => c.Read(), _ => "",
        });
        foreach (var (key, value) in values)
        {
            Assert.True(all.ContainsKey(key), $"no field {key}");
            all[key] = value;
        }
        if (form.Check?.Invoke(all) is { } problem) return problem;
        form.Done(all);
        GridHarness.Pump();
        return null;
    }

    public void Dispose() => View.Dispose();
}
