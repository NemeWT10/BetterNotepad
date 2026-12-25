using BetterNotepad.Core.Localization;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Modules.Office;

/// <summary>Texts pictures and charts need, in the interface language: placeholders, and the names new charts begin with.</summary>
internal static class OfficeDrawings
{
    /// <summary>Fonts loaded for Word and Excel; a view that comes back loads what it needs again.</summary>
    public static void TrimFonts()
    {
        FontLibrary.Trim();
        FontList.Trim();
    }

    public static DrawingLabels Labels() => new()
    {
        LinkedPicture = Loc.T("office.drawing.linked"), PictureMissing = Loc.T("office.drawing.missing"), PictureFailed = Loc.T("office.drawing.failed"), Unsupported = Loc.T("office.drawing.unsupported"),
        Chart = Loc.T("office.drawing.chart"), ChartTitle = Loc.T("office.drawing.chartTitle"), AxisTitle = Loc.T("office.drawing.axisTitle"), Series = Loc.T("office.drawing.series"),
        LinearTrend = Loc.T("office.drawing.trend.linear"), ExponentialTrend = Loc.T("office.drawing.trend.exp"), LogarithmicTrend = Loc.T("office.drawing.trend.log"),
        PowerTrend = Loc.T("office.drawing.trend.power"), PolynomialTrend = Loc.T("office.drawing.trend.poly"), MovingAverage = Loc.T("office.drawing.trend.average"),
        Increase = Loc.T("office.drawing.increase"), Decrease = Loc.T("office.drawing.decrease"), Total = Loc.T("office.drawing.total"),
    };
}
