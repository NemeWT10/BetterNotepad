using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Slicers, timelines and pivot charts on the sheet: made from the ribbon, clicked, dragged, driven with the keyboard, connected, deleted.</summary>
public sealed class SlicerViewTests
{
    private static void With(Action<PivotHarness> test, Func<PivotTable, PivotTable>? arrange = null) => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: arrange ?? PivotHarness.Usual);
        h.AtValue();
        test(h);
        Assert.Empty(h.View.Messages);
    });

    private static SheetDrawing Drawing(PivotHarness h, DrawingKind kind) => ((IEnumerable<SheetDrawing>)h.Report.Drawings).Last(d => d.Kind == kind);

    /// <summary>A place in a slicer (points) in pixels of the surface.</summary>
    private static Point On(PivotHarness h, SheetDrawing d, Point p)
    {
        GridHarness.Arrange(h.Sheet, 1500, 640); // a slicer moves with the columns under it when the report gets wider
        var box = h.Sheet.Surface.OnView(h.Sheet.Surface.PlaceOf(d.Anchor));
        var k = h.Sheet.Surface.Scale * 96 / 72;
        return new Point(box.X + p.X * k, box.Y + p.Y * k);
    }

    private static SlicerPiece Slicer(PivotHarness h) => (SlicerPiece)SlicerArt.Make(h.Report, Drawing(h, DrawingKind.Slicer), Size(h, DrawingKind.Slicer))!;

    private static TimelinePiece Line(PivotHarness h) => (TimelinePiece)SlicerArt.Make(h.Report, Drawing(h, DrawingKind.Timeline), Size(h, DrawingKind.Timeline))!;

    private static Size Size(PivotHarness h, DrawingKind kind)
    {
        var r = h.Sheet.Surface.PlaceOf(Drawing(h, kind).Anchor);
        var k = h.Sheet.Surface.Scale * 96 / 72;
        return new Size(Math.Round(r.Width / k, 1), Math.Round(r.Height / k, 1));
    }

    private static string[] Chosen(PivotHarness h) => [.. Slicer(h).Buttons.Where(static b => b.Selected).Select(static b => b.Text).Order(StringComparer.Ordinal)];

    private static void Click(PivotHarness h, string button, ModifierKeys mods = ModifierKeys.None)
    {
        var s = Slicer(h);
        h.Sheet.Click(On(h, Drawing(h, DrawingKind.Slicer), PivotHarness.Middle(s.RectOf(s.Buttons.ToList().FindIndex(b => b.Text == button)))), mods: mods);
    }

    [Fact]
    public void AClickFiltersAndTheKeysAddAndExtend() => With(h =>
    {
        h.Run("sheet.pivot.slicer");
        Assert.NotNull(h.Form(("fields", Array.Empty<int>())));
        Assert.Null(h.Form(("fields", new[] { PivotSales.Product })));
        Assert.NotNull(h.Sheet.SelectedSlicer);
        Assert.Equal(5, Chosen(h).Length);
        Click(h, "Jabłka");
        Assert.Equal(["Jabłka"], Chosen(h));
        Assert.Single(h.Lines.Columns, static c => c.Kind == PivotLineKind.Item);
        Assert.NotNull(h.Sheet.SelectedSlicer); // it stays selected
        Click(h, "Śliwki", ModifierKeys.Control);
        Assert.Equal(["Jabłka", "Śliwki"], Chosen(h));
        Click(h, "Jabłka", ModifierKeys.Control);
        Assert.Equal(["Śliwki"], Chosen(h));
        var names = Slicer(h).Buttons.Select(static b => b.Text).ToArray();
        Click(h, names[0]);
        Click(h, names[2], ModifierKeys.Shift);
        Assert.Equal(names[..3].Order(StringComparer.Ordinal), Chosen(h));
        // "clear filter" in the corner
        var s = Slicer(h);
        var corner = On(h, Drawing(h, DrawingKind.Slicer), new Point(s.Width - 11, 11));
        h.Sheet.Click(corner);
        Assert.Equal(5, Chosen(h).Length);
        h.Sheet.Undo();
        Assert.Equal(3, Chosen(h).Length);
    });

    [Fact]
    public void DraggingOverButtonsChoosesThemAndTheHeadMovesTheSlicer() => With(h =>
    {
        h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
        var s = Slicer(h);
        var d = Drawing(h, DrawingKind.Slicer);
        h.Sheet.DragMouse(On(h, d, PivotHarness.Middle(s.RectOf(1))), On(h, d, PivotHarness.Middle(s.RectOf(3))));
        Assert.Equal(3, Chosen(h).Length);
        var before = h.Sheet.Surface.PlaceOf(Drawing(h, DrawingKind.Slicer).Anchor);
        d = Drawing(h, DrawingKind.Slicer);
        var head = On(h, d, new Point(20, 11));
        h.Sheet.DragMouse(head, head + new Vector(30, 40));
        var after = h.Sheet.Surface.PlaceOf(Drawing(h, DrawingKind.Slicer).Anchor);
        Assert.Equal((before.X + 30, before.Y + 40), (after.X, after.Y));
        Assert.Equal(3, Chosen(h).Length);
    });

    [Fact]
    public void AChartIsMadeOfTheReportASelectedSlicerFilters() => With(h =>
    {
        h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
        Assert.NotNull(h.Sheet.SelectedSlicer);
        h.Run("sheet.pivot.chart");
        Assert.Equal(DrawingKind.Chart, h.Sheet.Info!.Drawing?.Kind);
        Assert.True(h.Sheet.IsPivotChart);
    });

    [Fact]
    public void TheKeyboardGoesIn() => With(h =>
    {
        h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
        var names = Slicer(h).Buttons.Select(static b => b.Text).ToArray();
        h.View.Key(Key.Enter).Key(Key.Down).Key(Key.Space);
        Assert.Equal([names[1]], Chosen(h));
        Assert.Contains(names[1] + ", zaznaczony", h.Sheet.SpokenSlicer);
        h.View.Key(Key.Down).Key(Key.Space, ctrl: true);
        Assert.Equal(new[] { names[1], names[2] }.Order(StringComparer.Ordinal), Chosen(h));
        h.View.Key(Key.C, alt: true);
        Assert.Equal(5, Chosen(h).Length);
        h.View.Key(Key.Escape);
        Assert.NotNull(h.Sheet.SelectedSlicer);
        h.View.Key(Key.Escape);
        Assert.Null(h.Sheet.SelectedSlicer);
    });

    [Fact]
    public void ItsTabChangesTheLookAndDeleteTakesItAway() => With(h =>
    {
        h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
        h.Run("sheet.slicer.columns", 2.0);
        h.Run("sheet.slicer.caption", "Co sprzedano");
        h.Run("sheet.slicer.style", "SlicerStyleDark2");
        Assert.Equal((2, "Co sprzedano", "SlicerStyleDark2"), (h.Sheet.SelectedSlicer!.Columns, h.Sheet.SelectedSlicer.Caption, h.Sheet.SelectedSlicer.StyleName));
        h.Run("sheet.slicer.settings");
        Assert.Null(h.Form(("order", 1), ("showCaption", false)));
        Assert.True(h.Book.SlicerFilters[0].Descending);
        Assert.False(h.Sheet.SelectedSlicer!.ShowCaption);
        h.View.Key(Key.Delete);
        Assert.Equal(0, h.Report.Slicers.Count);
        Assert.Equal(0, h.Report.Drawings.Count);
        h.Sheet.Undo();
        Assert.Equal(1, h.Report.Slicers.Count);
    });

    [Fact]
    public void ASlicerIsConnectedWithASecondReport() => With(h =>
    {
        h.Sheet.AddSlicers([PivotSales.Product], timeline: false);
        var second = h.Book.Editor.CopyPivot(h.Table, h.Data, new CellRef(2, 12));
        h.Run("sheet.slicer.connections");
        Assert.Null(h.Form(("tables", new[] { 0, 1 })));
        Click(h, "Jabłka");
        Assert.True(h.Book.Pivot(second.Key)!.Table.IsFiltered(PivotSales.Product));
    });

    [Fact]
    public void ATimelineChoosesAStretch() => With(h =>
    {
        h.Run("sheet.pivot.timeline");
        Assert.Null(h.Form(("fields", new[] { 0 })));
        Assert.Equal("Timeline", $"{h.Sheet.Info!.Drawing?.Kind}");
        Assert.NotNull(h.Sheet.SelectedTimeline);
        h.Run("sheet.timeline.level.set", "quarters");
        var t = Line(h);
        var d = Drawing(h, DrawingKind.Timeline);
        h.Sheet.DragMouse(On(h, d, PivotHarness.Middle(t.RectOf(0))), On(h, d, PivotHarness.Middle(t.RectOf(1))));
        Assert.Equal((new DateTime(2024, 1, 1), new DateTime(2024, 6, 30)), (h.Book.TimelineFilters[0].From, h.Book.TimelineFilters[0].To));
        Assert.Equal("K1 – K2 2024", Line(h).Selection);
        h.View.Key(Key.C, alt: true);
        Assert.Null(h.Book.TimelineFilters[0].From);
    });

    [Fact]
    public void APivotChartFollowsAndItsButtonsFilter() => With(h =>
    {
        h.Run("sheet.pivot.chart");
        Assert.True(h.Sheet.IsPivotChart);
        Assert.Equal(h.Key, h.Sheet.ActivePivot!.Key);
        if (!h.Sheet.ShowsChartButtons) h.Run("sheet.pivot.chartbuttons");
        Assert.True(h.Sheet.ShowsChartButtons);
        var d = Drawing(h, DrawingKind.Chart);
        var size = Size(h, DrawingKind.Chart);
        var strips = h.Sheet.Surface.ChartStrips!(d)!;
        var region = Enumerable.Range(0, (int)size.Width).Select(x => strips.At(new Point(x, size.Height - 5), size)).First(static b => b?.Button.Field == PivotSales.Region)!.Value;
        h.Sheet.Click(On(h, d, PivotHarness.Middle(region.Place)));
        Assert.Equal(PivotSales.Region, h.Sheet.PivotFilterWindow!.Field);
        h.Run("sheet.pivot.chartbuttons");
        Assert.False(h.Sheet.ShowsChartButtons);
    });
}
