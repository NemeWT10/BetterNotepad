using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Slicers and timelines as drawings: where their parts are, how they scroll, how they look in their styles.</summary>
public sealed class SlicerPieceTests
{
    private static readonly string[] Names = ["Gdańsk", "Kraków", "Lublin", "Olsztyn", "Poznań", "Rzeszów", "Szczecin", "Białystok", "Bardzo długa nazwa miejscowości", "Łódź"];

    private static SlicerPiece Slicer(string style = "SlicerStyleLight1", int columns = 1, int count = 6, Size? size = null, SlicerState? state = null) => new(new SheetSlicer("Miasto", "Fragmentator_Miasto") { Columns = columns },
        [.. Names.Take(count).Select((n, i) => new SlicerButton(i, n, i is 0 or 2 or 3, i != 3 && i != 5))], "Miasto", SlicerColors.Of(style, new Palette(Office.Drawing.Theme.Default)), "Calibri", size ?? new Size(144, 187.5), state ?? new SlicerState());

    private static TimelinePiece Line(TimelineLevel level, string style = "TimeSlicerStyleLight1", SlicerState? state = null, bool chosen = true) => new(new SheetTimeline("Data", "Data") { Level = level, StyleName = style },
        new TimelineFilter("Data", "Data") { First = new DateTime(2023, 1, 1), Last = new DateTime(2025, 12, 31), From = chosen ? new DateTime(2024, 2, 1) : null, To = chosen ? new DateTime(2024, 6, 30) : null }, "Data", SlicerColors.Of(style, new Palette(Office.Drawing.Theme.Default)), "Calibri",
        SlicerArt.Words(SheetLabels.In(true)), new Size(262.5, 108.75), state ?? new SlicerState());

    [Fact]
    public void EveryButtonIsFoundWhereItIsDrawn() => GridHarness.OnUi(() =>
    {
        foreach (var columns in new[] { 1, 3 })
        {
            var s = Slicer(columns: columns, count: 10, size: new Size(300, 120));
            for (var i = s.FirstRow * columns; i < Math.Min(10, (s.FirstRow + s.RowsInView) * columns); i++)
            {
                var r = s.RectOf(i);
                Assert.Equal((SlicerPart.Button, i), s.At(new Point(r.X + r.Width / 2, r.Y + r.Height / 2)));
            }
        }
        var one = Slicer();
        Assert.Equal(SlicerPart.Clear, one.At(new Point(one.Width - 10, 11)).Part);
        Assert.Equal(SlicerPart.Several, one.At(new Point(one.Width - 31, 11)).Part);
        Assert.Equal(SlicerPart.Head, one.At(new Point(20, 11)).Part);
        Assert.Equal(SlicerPart.None, one.At(new Point(-4, 11)).Part);
    });

    [Fact]
    public void MoreButtonsThanRoomScroll() => GridHarness.OnUi(() =>
    {
        var s = Slicer(count: 10, size: new Size(144, 100));
        Assert.True(s.MaxScroll > 0);
        Assert.Equal(SlicerPart.Track, s.At(new Point(s.Width - 7, 60)).Part);
        Assert.Equal(s.MaxScroll, s.ScrollAt(1000));
        var end = Slicer(count: 10, size: new Size(144, 100), state: new SlicerState { Scroll = 99 });
        Assert.Equal(end.MaxScroll, end.FirstRow);
        Assert.False(end.RectOf(9).IsEmpty);
        Assert.True(end.RectOf(0).IsEmpty);
    });

    [Fact]
    public void PeriodsOfATimeline() => GridHarness.OnUi(() =>
    {
        var months = Line(TimelineLevel.Months);
        Assert.Equal(36, months.Count);
        Assert.Equal((13, 17), months.Chosen);
        Assert.Equal((new DateTime(2024, 2, 1), new DateTime(2024, 2, 29)), (months.StartOf(13), months.EndOf(13)));
        Assert.Equal("lut – cze 2024", months.Selection);
        var quarters = Line(TimelineLevel.Quarters);
        Assert.Equal((4, 5), quarters.Chosen);
        Assert.Equal("K1 – K2 2024", quarters.Selection);
        Assert.Equal("2024", Line(TimelineLevel.Years).Selection);
        Assert.Equal(1096, Line(TimelineLevel.Days).Count);
        Assert.Equal("Wszystkie okresy", Line(TimelineLevel.Months, chosen: false).Selection);
        // the chosen stretch is in view, and its ends can be taken
        var r = months.RectOf(13);
        Assert.InRange(r.X, 0, months.Width - r.Width);
        Assert.Equal(SlicerPart.HandleFrom, months.At(new Point(r.X + 1, r.Y + 5)).Part);
        Assert.Equal((SlicerPart.Button, 14), months.At(new Point(months.RectOf(14).X + 18, r.Y + 5)));
    });

    [Fact]
    public void Pictures() => GridHarness.OnUi(() =>
    {
        Draw("slicers-light", [.. Enumerable.Range(1, 6).Select(i => Slicer("SlicerStyleLight" + i))]);
        Draw("slicers-dark", [.. Enumerable.Range(1, 6).Select(i => Slicer("SlicerStyleDark" + i))]);
        Draw("slicers-states", [Slicer("SlicerStyleOther1"), Slicer("SlicerStyleOther2"), Slicer(columns: 2, count: 10, size: new Size(230, 130)), Slicer(count: 10, size: new Size(144, 100), state: new SlicerState { Over = SlicerPart.Button, OverIndex = 1, Focus = 2, Several = true })]);
        Draw("timelines-light", [Line(TimelineLevel.Years), Line(TimelineLevel.Quarters), Line(TimelineLevel.Months), Line(TimelineLevel.Days, chosen: false)]);
        Draw("timelines-dark", [Line(TimelineLevel.Months, "TimeSlicerStyleDark1"), Line(TimelineLevel.Months, "TimeSlicerStyleDark2", new SlicerState { Over = SlicerPart.Button, OverIndex = 15 }), Line(TimelineLevel.Months, "TimeSlicerStyleLight3", chosen: false)]);
    });

    private static void Draw(string name, params IPiece[] pieces)
    {
        const double k = 2;
        var v = new DrawingVisual();
        double x = 10, h = pieces.Max(static p => p.Height);
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, 10 + pieces.Sum(static p => p.Width + 10) * k, h * k + 20));
            foreach (var p in pieces)
            {
                dc.PushTransform(new MatrixTransform(k, 0, 0, k, x, 10));
                p.Draw(dc);
                dc.Pop();
                x += (p.Width + 10) * k;
            }
        }
        var b = new RenderTargetBitmap((int)x, (int)(h * k + 20), 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        GridHarness.Save(b, "pivot-" + name);
    }
}
