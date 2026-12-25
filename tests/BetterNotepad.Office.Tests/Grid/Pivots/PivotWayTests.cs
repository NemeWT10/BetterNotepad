using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>The whole way: a report from a range, fields by dragging, a filter, groups, a slicer, a chart, saved, opened again, and back step by step.</summary>
public sealed class PivotWayTests
{
    [Fact]
    public void FromTheDataToTheFileAndBack() => GridHarness.OnUi(() =>
    {
        byte[] saved;
        string[] texts;
        int steps;
        using (var h = new PivotHarness(arrange: static t => t))
        {
            // the harness has made an empty one; this one is made by hand
            h.Sheet.ShowSheet(h.Data);
            h.Sheet.Selection!.Select(new CellRef(5, 1));
            h.Run("sheet.pivot.new");
            Assert.Null(h.Form(("where", 0), ("place", "")));
            var key = h.Sheet.ActivePivot!.Key;
            var pane = h.Sheet.Pane!;
            GridHarness.Arrange(h.Sheet, 1200, 640);
            void Drag(int field, PivotAxis to)
            {
                pane.StartDrag(new PivotPart(PivotAxis.None, field), "");
                var list = pane.Area(to).List;
                pane.DragTo(list.TranslatePoint(new Point(20, Math.Max(4, list.ActualHeight - 4)), pane));
                pane.EndDrag(true);
                GridHarness.Arrange(h.Sheet, 1200, 640);
            }
            steps = 0;
            Drag(PivotSales.Date, PivotAxis.Column); // two years: grouped by itself
            Drag(PivotSales.Region, PivotAxis.Row);
            Drag(PivotSales.City, PivotAxis.Row);
            Drag(PivotSales.Amount, PivotAxis.Value);
            Drag(PivotSales.Seller, PivotAxis.Page);
            steps += 5;
            PivotTable Now() => h.Book.Pivot(key)!.Table;
            Assert.Equal(3, Now().ColumnFields.Count);
            h.Sheet.OpenPivotFilter([PivotSales.Region], h.Sheet, default);
            h.Sheet.PivotFilterWindow!.Shown[0].IsChecked = false;
            h.Sheet.PivotFilterWindow!.Accept();
            steps++;
            h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
            steps++;
            h.Sheet.Selection!.Select(h.Book.Pivot(key)!.Range.TopLeft);
            h.Run("sheet.pivot.chart");
            steps++;
            Assert.True(h.Sheet.ShowsChartButtons);
            Assert.Empty(h.View.Messages);
            var place = h.Book.Pivot(key)!;
            texts = Texts(place.Sheet, place.Range);
            using var ms = new MemoryStream();
            h.Book.ForkUpdatedAsync().GetAwaiter().GetResult().SaveTo(ms);
            saved = ms.ToArray();
            // back to the empty report, one step for each thing that was done
            for (var i = 0; i < steps; i++) h.Sheet.Undo();
            Assert.Equal((0, 0, 0), (Now().RowFields.Count, Now().ValueFields.Count, place.Sheet.Drawings.Count));
            for (var i = 0; i < steps; i++) h.Sheet.Redo();
            Assert.Equal(texts, Texts(h.Book.Pivot(key)!.Sheet, h.Book.Pivot(key)!.Range));
        }
        var book = Workbook.Open(OfficePackage.Open(saved), SheetCulture.Polish);
        using var again = new ViewHarness(book);
        var report = book.PivotTables.Single(static p => p.Table.RowFields.Count == 2);
        Assert.Equal(texts, Texts(report.Sheet, report.Range));
        Assert.Equal((1, 2), (report.Sheet.Slicers.Count, report.Sheet.Drawings.Count));
        again.View.ShowSheet(report.Sheet);
        again.View.Selection!.Select(report.Range.TopLeft);
        Assert.Equal(["Region", "Miasto"], again.View.Pane!.NamesIn(PivotAxis.Row));
        again.View.SelectDrawing(((IEnumerable<SheetDrawing>)report.Sheet.Drawings).Single(static d => d.Kind == DrawingKind.Chart));
        Assert.Equal(report.Table.Key, again.View.ActivePivot!.Key);
        // and it goes on working
        again.View.Selection!.Select(report.Range.TopLeft);
        again.View.Pane!.Rows[PivotSales.Pieces].IsChecked = true;
        Assert.Equal(2, book.Pivot(report.Table.Key)!.Table.ValueFields.Count);
        Assert.Empty(again.Messages);
    });

    private static string[] Texts(Worksheet s, CellRange r) => [.. Enumerable.Range(r.Top, r.Rows).Select(row => string.Join('|', Enumerable.Range(r.Left, r.Columns).Select(c => s.Text(row, c).Text)))];

    /// <summary>A workbook without reports makes none of this: no pane, no questions to the core at every step.</summary>
    [Fact]
    public void AnOrdinaryWorkbookHasNothingOfIt() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        h.Fill("A1", ["a", 1], ["b", 2]);
        h.Select("A2").Select("B2");
        Assert.Null(h.View.ActivePivot);
        Assert.Null(h.View.Pane);
        Assert.Null(h.View.PivotMenu());
    });

    [Fact]
    public void AClosedWorkbookIsLetGoOf() => GridHarness.OnUi(() =>
    {
        var (view, book) = Use();
        for (var i = 0; i < 5; i++)
        {
            GridHarness.Pump();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        Assert.False(book.IsAlive, "the workbook is held");
        Assert.False(view.IsAlive, "the view is held");

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static (WeakReference View, WeakReference Book) Use()
        {
            using var h = new PivotHarness(arrange: PivotHarness.Usual);
            h.AtValue();
            h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
            h.AtValue();
            h.Sheet.OpenPivotFilter([PivotSales.Region], h.Sheet, default);
            GridHarness.Draw(h.Sheet, 1200, 640);
            return (new WeakReference(h.Sheet), new WeakReference(h.Book));
        }
    });
}
