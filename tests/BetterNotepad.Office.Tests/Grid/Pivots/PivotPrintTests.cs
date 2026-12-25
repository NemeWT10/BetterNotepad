using BetterNotepad.Office.Tests.Printing;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Reports, slicers, timelines and pivot charts on paper.</summary>
public sealed class PivotPrintTests
{
    [Fact]
    public void EverythingButTheButtonsIsPrinted() => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: PivotHarness.Usual);
        h.AtValue();
        h.Sheet.AddSlicers([PivotSales.Region], timeline: false);
        h.AtValue();
        h.Sheet.AddSlicers([PivotSales.Date], timeline: true);
        h.AtValue().Run("sheet.pivot.chart");
        h.Book.Editor.SetPageSetup(h.Report, h.Report.Page with { Landscape = true, FitToPage = true, FitWidth = 1, FitHeight = 1 });
        var page = Assert.Single(SheetPrinting.Pages(h.Book));
        var with = PdfCheck.Draw(page);
        GridHarness.Save(with, "pivot-print");
        // without the drawings the paper is emptier
        foreach (var d in ((IEnumerable<SheetDrawing>)h.Report.Drawings).ToArray()) h.Sheet.DeleteObject(d);
        Assert.Equal(0, h.Report.Slicers.Count + h.Report.Timelines.Count);
        var without = PdfCheck.Draw(SheetPrinting.Pages(h.Book)[0]);
        Assert.NotEqual(PdfCheck.Pixels(with).Data, PdfCheck.Pixels(without).Data);
    });
}
