using System.Diagnostics;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Where the time of a large report goes: 100,000 rows of source.</summary>
public sealed class PivotSpeed(ITestOutputHelper output)
{
    [Fact]
    public void TheStagesOfALargeReport() => GridHarness.OnUi(() =>
    {
        const int rows = 100_000;
        var w = Stopwatch.StartNew();
        void Lap(string what)
        {
            output.WriteLine($"{what}: {w.ElapsedMilliseconds} ms");
            w.Restart();
        }
        using var book = Workbook.New(SheetCulture.Polish);
        var data = book.Sheets[0];
        var values = new CellValue[rows + 1, 7];
        for (var c = 0; c < 7; c++) values[0, c] = CellValue.Of(PivotSales.Header[c]);
        for (var r = 0; r < rows; r++)
        {
            var row = PivotSales.Row(r);
            for (var c = 0; c < 7; c++) values[r + 1, c] = row[c] is double d ? CellValue.Of(d) : CellValue.Of((string)row[c]);
        }
        Lap("made up");
        book.Editor.SetValues(data, new CellRef(0, 0), values);
        Lap("typed");
        book.Editor.SetNumberFormat(data, new[] { new CellRange(1, 0, rows, 0) }, "yyyy\\-mm\\-dd");
        Lap("formats");
        book.DigitWidth = CellMetrics.DigitWidth(book.Styles.NormalFont);
        var source = book.Editor.PivotSourceFor(data, new CellRange(3, 3, 3, 3));
        Lap("the block around a cell");
        book.Editor.CheckPivotSource(source);
        Lap("checked");
        var t = book.Editor.CreatePivotOnNewSheet(source, data);
        Lap("an empty report");
        t = book.Editor.SetPivot(t.Place(PivotSales.Region, PivotAxis.Row));
        Lap("one field");
        t = book.Editor.SetPivot(((Func<PivotTable, PivotTable>)(static t => t.Place(PivotSales.Date, PivotAxis.Row).Place(PivotSales.City, PivotAxis.Row).Place(PivotSales.Product, PivotAxis.Column).AddValue(PivotSales.Amount)))(t));
        Lap("report without widths");
        var place = book.Pivot(t.Key)!;
        output.WriteLine($"{book.PivotReport(t.Key)!.Rows.Count} lines");
        for (var row = place.Range.Top; row <= place.Range.Bottom; row++) _ = place.Sheet.PivotCellAt(row, 0);
        Lap("what the cells of a column are");
        for (var row = place.Range.Top; row <= place.Range.Bottom; row++) _ = place.Sheet.Look(row, 0);
        Lap("how the cells of a column look");
        _ = new SheetMeasurer().ColumnWidth(place.Sheet, 0, place.Range.Top, place.Range.Bottom);
        Lap("width of a column");
        book.Measurer = new SheetMeasurer();
        book.Editor.SetPivot(place.Table.AddValue(PivotSales.Pieces));
        Lap("another value field, with widths");
    });
}
