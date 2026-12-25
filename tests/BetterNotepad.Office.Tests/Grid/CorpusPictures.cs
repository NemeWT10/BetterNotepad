using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Draws every sheet of the generated workbooks into a picture to look at beside Excel's own pages.</summary>
public sealed class CorpusPictures
{
    public static TheoryData<string> Files()
    {
        var d = new TheoryData<string>();
        if (GridHarness.Corpus is { } c) foreach (var f in Directory.GetFiles(Path.Combine(c, "xlsx"), "*.xlsx")) d.Add(Path.GetFileName(f));
        else d.Add("");
        return d;
    }

    [Theory]
    [MemberData(nameof(Files))]
    public void EverySheetDraws(string file)
    {
        if (file.Length == 0) return; // no corpus on this computer
        GridHarness.OnUi(() =>
        {
            using var book = GridHarness.Open(Path.Combine(GridHarness.Corpus!, "xlsx", file));
            book.DigitWidth = CellMetrics.DigitWidth(book.Styles.NormalFont);
            var drawings = BetterNotepad.Sheet.Wpf.WorkbookView.MakeDrawings(book);
            drawings.DecodeInPlace = true;
            foreach (var sheet in book.Sheets)
            {
                if (sheet.Kind == SheetKind.Other) continue;
                var s = new SheetSurface { WaitsForObjects = true, DrawingFactory = drawings, Content = new SheetContent(sheet, 1) };
                s.Selection = new(s.Content, s.Content.Rows, s.Content.Columns);
                var used = sheet.FormattedRange ?? new CellRange(0, 0, 20, 8);
                foreach (var d in sheet.Drawings) used = used.Union(new CellRange(0, 0, Math.Max(d.Anchor.From.Row, d.Anchor.To.Row), Math.Max(d.Anchor.From.Column, d.Anchor.To.Column)));
                double w = Math.Clamp(sheet.ColumnLeft(Math.Min(used.Right + 2, 200)) + 40, 400, 1500), h = Math.Clamp(sheet.RowTop(used.Bottom + 2) + 30, 200, 1200);
                var image = GridHarness.Draw(s, w, h);
                GridHarness.Save(image, Path.GetFileNameWithoutExtension(file) + "-" + string.Concat(sheet.Name.Split(Path.GetInvalidFileNameChars())));
                Assert.True(s.TilesDrawn > 0);
            }
        });
    }
}
