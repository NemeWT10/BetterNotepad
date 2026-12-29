using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Merged blocks show their text wherever they stand: also with other merged blocks above and to the left.</summary>
public sealed class MergedTextTests
{
    private static CellRange R(string a1) => CellRange.Parse(a1) ?? throw new ArgumentException(a1);

    private static Workbook Book(IEnumerable<CellRange> merges)
    {
        var book = Workbook.New(SheetCulture.Polish);
        var s = book.Sheets[0];
        foreach (var m in merges)
        {
            book.Editor.SetValue(s, m.Top, m.Left, CellValue.Of("X"));
            if (!m.IsSingle) book.Editor.Merge(s, m);
        }
        return book;
    }

    private static int Texts(SheetContent content, CellRange band)
    {
        var painter = new BandPainter(content, content.Rows, content.Columns, SheetInk.Light);
        using (var dc = new DrawingVisual().RenderOpen()) painter.Paint(dc, band.Top, band.Bottom, band.Left, band.Right);
        return painter.CellsDrawn;
    }

    /// <summary>The heading of a table: two rows, blocks across and blocks down side by side.</summary>
    [Fact]
    public void AHeadingOfMergedBlocksShowsAllItsTexts() => GridHarness.OnUi(() =>
    {
        string[] blocks = ["A1:A3", "B1:C1", "D1", "E1:H1", "B2:B3", "C2:C3", "D2:D3", "E2:E3", "F2:H2", "F3", "G3", "H3", "A4:C4", "D4", "E4:H4", "A5:A7", "B5:B7", "C5:C7", "D5:H7"];
        using var book = Book(blocks.Select(R));
        using var h = new ViewHarness(book);
        h.Select("K20");
        h.View.UpdateLayout();
        var picture = GridHarness.Draw(h.View.Surface, 900, 400);
        GridHarness.Save(picture, "merged-heading");
        foreach (var block in blocks)
        {
            var r = h.View.Surface.CellRect(R(block));
            var dark = 0;
            for (var x = (int)r.X + 2; x < r.Right - 2; x++)
                for (var y = (int)r.Y + 2; y < r.Bottom - 2; y++)
                    if ((GridHarness.Pixel(picture, x, y) & 0xFF) < 0x80) dark++;
            Assert.True(dark > 5, $"{block} shows nothing");
        }
    });

    /// <summary>Any arrangement, drawn at once and in pieces: a block is drawn once in every piece it reaches into.</summary>
    [Fact]
    public void EveryBlockIsDrawnOncePerBand() => GridHarness.OnUi(() =>
    {
        var random = new Random(84);
        for (var round = 0; round < 60; round++)
        {
            const int rows = 12, columns = 10;
            var taken = new bool[rows, columns];
            List<CellRange> blocks = [];
            for (var r = 0; r < rows; r++)
                for (var c = 0; c < columns; c++)
                {
                    if (taken[r, c]) continue;
                    int bottom = Math.Min(rows - 1, r + random.Next(3)), right = c;
                    for (var want = random.Next(4); want > 0 && right + 1 < columns && !taken[r, right + 1]; want--) right++;
                    for (var y = r; y <= bottom; y++)
                        for (var x = c; x <= right; x++) taken[y, x] = true;
                    blocks.Add(new CellRange(r, c, bottom, right));
                }
            using var book = Book(blocks);
            var sheet = book.Sheets[0];
            HashSet<int> hiddenRows = [], hiddenColumns = [];
            if (round % 3 == 1)
            {
                hiddenRows = [random.Next(rows), random.Next(rows)];
                hiddenColumns = [random.Next(columns)];
                foreach (var r in hiddenRows) book.Editor.SetRowsHidden(sheet, r, r, true);
                foreach (var c in hiddenColumns) book.Editor.SetColumnsHidden(sheet, c, c, true);
            }
            book.DigitWidth = CellMetrics.DigitWidth(book.Styles.NormalFont);
            var content = new SheetContent(sheet, 1);
            foreach (var band in new[] { new CellRange(0, 0, rows - 1, columns - 1), new CellRange(0, 0, 4, 5), new CellRange(5, 0, rows - 1, 5), new CellRange(0, 6, 4, columns - 1), new CellRange(5, 6, rows - 1, columns - 1) })
            {
                var expected = blocks.Count(b => Enumerable.Range(b.Top, b.Bottom - b.Top + 1).Any(r => r >= band.Top && r <= band.Bottom && !hiddenRows.Contains(r))
                    && Enumerable.Range(b.Left, b.Right - b.Left + 1).Any(c => c >= band.Left && c <= band.Right && !hiddenColumns.Contains(c)));
                Assert.True(expected == Texts(content, band), $"round {round}, {band}: {Texts(content, band)} of {expected} texts, blocks {string.Join(' ', blocks)}");
            }
        }
    });
}
