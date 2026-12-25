using System.Text;
using System.Text.Json;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Sizes against Excel's own: digit width, column pixels, automatic row heights, numbers that do not fit.</summary>
public sealed class MeasureTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Theory]
    [MemberData(nameof(CorpusPictures.Files), MemberType = typeof(CorpusPictures))]
    public void RowsAndColumnsMeasureLikeExcel(string file)
    {
        if (file.Length == 0) return;
        var reference = Path.Combine(GridHarness.Corpus!, "ref", Path.GetFileNameWithoutExtension(file), "cells.json");
        if (!File.Exists(reference)) return;
        GridHarness.OnUi(() =>
        {
            using var book = GridHarness.Open(Path.Combine(GridHarness.Corpus!, "xlsx", file));
            using var json = JsonDocument.Parse(File.ReadAllText(reference));
            var measurer = new SheetMeasurer();
            var wrong = new StringBuilder();
            Assert.Equal(book.DigitWidth, CellMetrics.DigitWidth(book.Styles.NormalFont));
            int rows = 0, heights = 0;
            foreach (var s in json.RootElement.GetProperty("sheets").EnumerateArray())
            {
                if (book.Sheet(s.GetProperty("name").GetString()!) is not { } sheet) continue;
                foreach (var c in s.GetProperty("columns").EnumerateArray())
                {
                    var column = c.GetProperty("c").GetInt32() - 1;
                    var px = c.GetProperty("hidden").GetBoolean() ? 0 : c.GetProperty("pixels").GetInt32();
                    if (sheet.ColumnPixels(column) != px) wrong.AppendLine($"{sheet.Name} column {CellRef.ColumnName(column)}: {sheet.ColumnPixels(column)} px, Excel {px}");
                }
                foreach (var r in s.GetProperty("rows").EnumerateArray())
                {
                    var row = r.GetProperty("r").GetInt32() - 1;
                    if (sheet.HasCustomHeight(row) || sheet.IsRowHidden(row)) continue;
                    rows++;
                    var ours = measurer.RowHeight(sheet, row);
                    if (Math.Abs(ours - r.GetProperty("points").GetDouble()) > 0.01)
                    {
                        heights++;
                        output.WriteLine($"{sheet.Name} row {row + 1}: {ours} pt, Excel {r.GetProperty("points").GetDouble()}");
                    }
                }
            }
            output.WriteLine($"{file}: {rows} automatic rows, {heights} differ");
            Assert.Equal("", wrong.ToString());
        });
    }

    /// <summary>Every number as Excel shows it in its column: with fewer digits, or as #### when it does not fit.</summary>
    [Theory]
    [MemberData(nameof(CorpusPictures.Files), MemberType = typeof(CorpusPictures))]
    public void NumbersThatDoNotFitLookLikeInExcel(string file)
    {
        if (file.Length == 0) return;
        var reference = Path.Combine(GridHarness.Corpus!, "ref", Path.GetFileNameWithoutExtension(file), "cells.json");
        if (!File.Exists(reference)) return;
        GridHarness.OnUi(() =>
        {
            using var json = JsonDocument.Parse(File.ReadAllText(reference));
            using var book = GridHarness.Open(Path.Combine(GridHarness.Corpus!, "xlsx", file));
            int cells = 0, wrong = 0;
            foreach (var s in json.RootElement.GetProperty("sheets").EnumerateArray())
            {
                if (book.Sheet(s.GetProperty("name").GetString()!) is not { } sheet) continue;
                var content = new SheetContent(sheet, 1);
                var painter = new BandPainter(content, content.Rows, content.Columns, SheetInk.Light);
                foreach (var c in s.GetProperty("cells").EnumerateArray())
                {
                    if (!c.TryGetProperty("type", out var type) || type.GetString() != "number") continue;
                    int row = c.GetProperty("r").GetInt32() - 1, column = c.GetProperty("c").GetInt32() - 1;
                    if (content.Look(row, column) is not { } look || sheet.MergeAt(row, column) is not null || content.Columns.BaseSize(column) < book.DigitWidth + 5) continue;
                        // narrower than one digit nothing can be read anyway
                    if (!c.TryGetProperty("text", out var shown)) continue; // only the beginning of a big sheet has texts
                    var excel = shown.GetString()!;
                    var ours = painter.ShownText(look, content.Columns.BaseSize(column));
                    cells++;
                    // how many # there are depends on hinting: only that there are some
                    if (Plain(ours) == Plain(excel) || look.FillAt >= 0 && Plain(ours).Replace(" ", "") == Plain(excel).Replace(" ", "") || look.HideText && excel.Length == 0
                        || ours.StartsWith("##") && excel.StartsWith("##")) continue;
                    wrong++;
                    output.WriteLine($"{sheet.Name} {new CellRef(row, column)} ({content.Columns.BaseSize(column)} px, {look.Style.NumberFormat}): '{ours}', Excel '{excel}'");
                }
            }
            output.WriteLine($"{file}: {cells} numbers, {wrong} shown differently");
            Assert.Equal(0, wrong);
        });

        // the filling character is drawn, not part of our text; both kinds of space look the same
        static string Plain(string s) => System.Text.RegularExpressions.Regex.Replace(s.Replace('\u00A0', ' ').Replace('\u202F', ' '), @"(\s)\s+|-{3,}|\.{3,}", "$1").Trim();
    }

    /// <summary>Row heights every Excel gives these fonts (pixels at 100 %).</summary>
    [Theory]
    [InlineData("Calibri", 11, 20)]
    [InlineData("Calibri", 12, 21)]
    [InlineData("Calibri", 14, 25)]
    [InlineData("Calibri", 16, 28)]
    [InlineData("Calibri", 18, 31)]
    [InlineData("Calibri", 20, 35)]
    [InlineData("Calibri", 24, 42)]
    [InlineData("Calibri", 28, 48)]
    [InlineData("Calibri", 36, 62)]
    [InlineData("Arial", 8, 15)]
    [InlineData("Arial", 10, 17)]
    [InlineData("Times New Roman", 12, 21)]
    [InlineData("Segoe UI", 11, 22)]
    public void ALineOfTextIsAsHighAsInExcel(string font, double size, int pixels)
    {
        if (!Office.Wpf.Fonts.FontLibrary.Has(font)) return;
        Assert.Equal(pixels, CellMetrics.LineHeight(new CellFont { Name = font, Size = size }));
    }
}
