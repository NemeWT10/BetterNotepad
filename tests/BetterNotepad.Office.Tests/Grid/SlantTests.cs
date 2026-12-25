using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Cells with a turned text and borders: their sides lean with the text.</summary>
public sealed class SlantTests
{
    /// <summary>Turned cells in all their variants: angle by angle, then alignments, then only a fill, only a border.</summary>
    internal static Workbook Turned()
    {
        var book = Workbook.New(SheetCulture.Polish);
        var s = book.Sheets[0];
        var e = book.Editor;
        var thin = new BorderLine(LineKind.Thin, SheetColor.Rgb(0xFF000000));
        var box = CellBorder.None with { Left = thin, Right = thin, Top = thin, Bottom = thin };
        var fill = new CellFill { Pattern = FillPattern.Solid, Foreground = SheetColor.Rgb(0xFFBDD7EE) };

        void Cell(int row, int column, string text, int angle, bool border = true, bool filled = true, HorizontalAlign h = HorizontalAlign.General, VerticalAlign v = VerticalAlign.Bottom)
        {
            e.SetValue(s, row, column, CellValue.Of(text));
            e.SetFormat(s, new[] { new CellRange(row, column, row, column) }, x => x with
            {
                Border = border ? box : CellBorder.None, Fill = filled ? fill : x.Fill, Alignment = x.Alignment with { Rotation = angle, Horizontal = h, Vertical = v },
            }, "Edit.Format");
        }

        int[] angles = [45, 45, 45, -45, -45, 30, 60, -60, 90];
        for (var i = 0; i < angles.Length; i++) Cell(1, 1 + i, "Styczeń " + angles[i], angles[i]);
        HorizontalAlign[] across = [HorizontalAlign.Left, HorizontalAlign.Center, HorizontalAlign.Right];
        VerticalAlign[] down = [VerticalAlign.Top, VerticalAlign.Center, VerticalAlign.Bottom];
        for (var i = 0; i < 9; i++) Cell(3, 1 + i, "abc", 45, h: across[i % 3], v: down[i / 3]);
        for (var i = 0; i < 9; i++) Cell(5, 1 + i, "abc", -45, h: across[i % 3], v: down[i / 3]);
        Cell(7, 1, "tylko tło", 45, border: false);
        Cell(7, 2, "tylko tło", 45, border: false);
        Cell(7, 5, "tylko tło", -45, border: false);
        Cell(7, 8, "tylko ramka", 45, filled: false);
        Cell(7, 9, "tylko ramka", 45, filled: false);
        // what stands beside and below
        for (var c = 1; c < 10; c++)
        {
            e.SetValue(s, 2, c, CellValue.Of((double)c));
            e.SetFormat(s, new[] { new CellRange(2, c, 2, c) }, x => x with { Border = box }, "Edit.Format");
        }
        foreach (var row in new[] { 1, 3, 5, 7 }) e.SetRowHeight(s, row, row, 75);
        return book;
    }

    [Fact]
    public void TheWorkbookForComparingWithExcel()
    {
        using var book = Turned();
        using var ms = new MemoryStream();
        book.SaveTo(ms);
        Directory.CreateDirectory(GridHarness.Output);
        File.WriteAllBytes(Path.Combine(GridHarness.Output, "turned-cells.xlsx"), ms.ToArray());
    }

    [Fact]
    public void TheSidesLeanWithTheText() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness(Turned());
        h.Select("A20");
        h.View.UpdateLayout();
        var picture = GridHarness.Draw(h.View.Surface, 1000, 560);
        GridHarness.Save(picture, "slant");
        var s = h.View.Surface;
        uint Color(string cell, double x, double up)
        {
            // measured from the lower left corner of a cell
            var r = s.CellRect(new CellRange(ViewHarness.C(cell)));
            return GridHarness.Pixel(picture, (int)(r.X + GridHarness.Px(x)), (int)(r.Bottom - 1 - GridHarness.Px(up)));
        }
        const uint fill = 0xFFBDD7EE, paper = 0xFFFFFFFF;
        // 45 degrees: at the height of 60 the cell stands 60 further right
        Assert.Equal(paper, Color("B2", 6, 60));
        Assert.Equal(fill, Color("D2", 66 + 8, 60));
        Assert.Equal(fill, Color("B2", 4, 1));
        // the other way
        Assert.Equal(fill, Color("E2", 58 - 60, 60));
        // as Excel does it: the side two leaning cells share leans with the right one, and the space up to it is filled
        Assert.Equal(fill, Color("F2", 64 + 70, 90));
        // the lower line of the cell above goes along with the upper edge
        Assert.NotEqual(0xFF000000, Color("B3", 30, 0));
        Assert.Equal(0xFF000000, Color("D3", 30, 0));
        // without borders it stays as it is
        Assert.Equal(fill, Color("B8", 4, 90));
    });

    [Fact]
    public void LeaningCellsAreWholeAcrossTiles() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness(Turned());
        h.Select("A20");
        h.View.UpdateLayout();
        var content = h.View.Surface.Content!;
        var l = h.View.Surface.Layout;
        uint[] Bands(params (int First, int Last)[] parts)
        {
            var v = new System.Windows.Media.DrawingVisual();
            using (var dc = v.RenderOpen())
                foreach (var (first, last) in parts)
                {
                    dc.PushTransform(new System.Windows.Media.TranslateTransform(l.Columns.Offset(first), 0));
                    dc.PushClip(new System.Windows.Media.RectangleGeometry(new System.Windows.Rect(0, 0, l.Columns.Span(first, last), 700)));
                    new BetterNotepad.Sheet.Wpf.Drawing.BandPainter(content, l.Rows, l.Columns, h.View.Surface.Paper).Paint(dc, 0, 8, first, last);
                    dc.Pop();
                    dc.Pop();
                }
            var b = new System.Windows.Media.Imaging.RenderTargetBitmap(800, 600, 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
            b.Render(v);
            var pixels = new uint[800 * 600];
            b.CopyPixels(pixels, 800 * 4, 0);
            return pixels;
        }
        uint[] whole = Bands((0, 11)), parts = Bands((0, 2), (3, 3), (4, 7), (8, 11));
        // a corner pixel where a lower border begins at the edge of a tile is only half as dark
        var different = Enumerable.Range(0, whole.Length).Where(i => Far(whole[i], parts[i])).Select(i => (X: i % 800, Y: i / 800, A: whole[i], B: parts[i])).ToArray();
        Assert.True(different.Length <= 4, $"{different.Length} pixels differ, first: {string.Join(' ', different.Take(12).Select(d => $"{d.X},{d.Y}:{d.A & 0xFFFFFF:X6}/{d.B & 0xFFFFFF:X6}"))}");

        // smoothed edges may be rounded another way
        static bool Far(uint a, uint b) => Enumerable.Range(0, 3).Any(i => Math.Abs((int)(a >> (8 * i) & 0xFF) - (int)(b >> (8 * i) & 0xFF)) > 8);
    });

    [Fact]
    public void LinePatterns() => GridHarness.OnUi(() =>
    {
        var v = new System.Windows.Media.DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(System.Windows.Media.Brushes.White, null, new System.Windows.Rect(0, 0, 320, 330));
            var y = 14;
            foreach (var kind in Enum.GetValues<LineKind>())
            {
                if (kind == LineKind.None) continue;
                BetterNotepad.Sheet.Wpf.Drawing.LinePainter.Draw(dc, kind, Rgba.Black, true, y, 10, 90, 1, 0);
                BetterNotepad.Sheet.Wpf.Drawing.LinePainter.Draw(dc, kind, Rgba.Black, true, y + 2, 110, 300, 4, 0, paper: true);
                y += 24;
            }
            BetterNotepad.Sheet.Wpf.Drawing.LinePainter.Draw(dc, LineKind.SlantDashDot, Rgba.Black, false, 314, 10, 320, 2, 0);
        }
        var b = new System.Windows.Media.Imaging.RenderTargetBitmap(320, 330, 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
        b.Render(v);
        GridHarness.Save(b, "line-kinds");
    });

    [Fact]
    public void OfTwoEqualLinesTheDarkerOneShows() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        void Line(string cell, uint color, bool right) => h.Book.Editor.SetFormat(h.Sheet, new[] { ViewHarness.R(cell) },
            s => s with { Border = right ? s.Border with { Right = new BorderLine(LineKind.Thin, SheetColor.Rgb(color)) } : s.Border with { Left = new BorderLine(LineKind.Thin, SheetColor.Rgb(color)) } });
        // white against orange, both ways round
        Line("B2", 0xFFFFFFFF, true);
        Line("C2", 0xFFE97132, false);
        Line("B4", 0xFFE97132, true);
        Line("C4", 0xFFFFFFFF, false);
        h.Select("A9");
        h.View.UpdateLayout();
        var picture = GridHarness.Draw(h.View.Surface, 400, 200);
        foreach (var cell in new[] { "B2", "B4" })
        {
            var r = h.View.Surface.CellRect(ViewHarness.R(cell));
            Assert.Equal(0xFFE97132, GridHarness.Pixel(picture, (int)r.Right - 1, (int)(r.Y + GridHarness.Px(9))));
        }
    });
}
