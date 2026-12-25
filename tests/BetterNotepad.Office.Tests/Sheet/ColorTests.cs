using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Colors as Excel draws them: read from its own pages of the test workbooks.</summary>
public class ColorTests
{
    private const double Most = 0.79998168889431442, More = 0.59999389629810485, Some = 0.39997558519241921, Darker = -0.249977111117893;

    [Theory]
    [InlineData("156082", Most, 192, 230, 245)]
    [InlineData("156082", Some, 68, 179, 225)]
    [InlineData("E97132", Darker, 190, 80, 20)]
    [InlineData("000000", More, 153, 153, 153)]
    [InlineData("FFFFFF", More, 255, 255, 255)]
    [InlineData("0E2841", More, 112, 168, 224)]
    [InlineData("E8E8E8", More, 245, 245, 245)]
    [InlineData("156082", More, 131, 204, 235)]
    [InlineData("E97132", More, 247, 199, 172)]
    [InlineData("196B24", More, 131, 226, 142)]
    [InlineData("0F9ED5", More, 148, 220, 248)]
    [InlineData("A02B93", More, 228, 158, 221)]
    [InlineData("4EA72E", More, 181, 230, 162)]
    public void Tints_are_exactly_Excels(string color, double tint, int r, int g, int b)
    {
        var c = ColorMath.ExcelTint(Rgba.Parse(color)!.Value, tint);
        Assert.Equal((r, g, b), ((int)c.R, (int)c.G, (int)c.B));
    }

    [Fact]
    public void Of_two_lines_on_an_edge_the_heavier_shows_then_the_darker()
    {
        Rgba white = Rgba.Parse("FFFFFF")!.Value, blue = Rgba.Parse("156082")!.Value, pale = Rgba.Parse("C0E6F5")!.Value;
        Assert.True(CellBorder.Stronger(LineKind.Thick, white, LineKind.Thin, blue) && !CellBorder.Stronger(LineKind.Thin, blue, LineKind.Double, white));
        Assert.True(CellBorder.Stronger(LineKind.Thin, pale, LineKind.Thin, white) && !CellBorder.Stronger(LineKind.Thin, pale, LineKind.Thin, blue));
        Assert.True(CellBorder.Stronger(LineKind.Hair, white, LineKind.None, default));
    }

    /// <summary>Read from Excel's own pages of the workbook: colors, lines, bold and indents of its two pivot tables.</summary>
    [Fact]
    public void Pivot_tables_are_drawn_with_their_style()
    {
        if (SheetCorpus.Files.FirstOrDefault(f => f.EndsWith("16-pivot.xlsx", StringComparison.Ordinal)) is not { } file) return;
        using var w = SheetCorpus.Open(file);
        var (medium, light) = (w.Sheets[1], w.Sheets[2]);
        medium.EnsureLoaded();
        light.EnsureLoaded();
        string Of(Worksheet s, string cell)
        {
            var c = CellRef.Parse(cell)!.Value;
            var x = s.Look(c.Row, c.Column).Style;
            string Color(SheetColor k) => w.Palette.Resolve(k) is { } v ? $"{v.R},{v.G},{v.B}" : "-";
            string Line(string name, BorderLine l) => l.IsSet ? $" {name} {l.Kind} {Color(l.Color)}" : "";
            return $"{(x.Fill.IsNone ? "none" : Color(x.Fill.Foreground))}{(x.Font.Bold ? " bold" : "")}{(x.Font.Color == SheetColor.Theme(0) ? " white" : "")}{(x.Alignment.Indent > 0 ? " in " + x.Alignment.Indent : "")}{Line("top", x.Border.Top)}{Line("bottom", x.Border.Bottom)}";
        }
        Assert.Equal(["192,230,245", "192,230,245", "none", "none"], ((string[])["A1", "B1", "C1", "A2"]).Select(c => Of(medium, c)));
        Assert.Equal("21,96,130 bold white top Medium 16,72,97", Of(medium, "A3"));
        Assert.Equal("21,96,130 bold white", Of(medium, "F4"));
        Assert.Equal("192,230,245 bold in 1", Of(medium, "A5"));
        Assert.Equal("192,230,245 bold", Of(medium, "F5"));
        Assert.Equal(["none in 2", "none", "none"], ((string[])["A6", "B6", "F6"]).Select(c => Of(medium, c)));
        Assert.Equal("none bold top Thin 16,72,97 bottom Medium 16,72,97", Of(medium, "A21"));
        Assert.Equal(["none", "none"], ((string[])["G5", "A22"]).Select(c => Of(medium, c)));

        Assert.Equal("192,230,245 bold bottom Thin 68,179,225", Of(light, "B2"));
        Assert.Equal(["none", "none"], ((string[])["B3", "D7"]).Select(c => Of(light, c)));
        Assert.Equal("192,230,245 bold top Thin 68,179,225", Of(light, "D8"));

        // it goes along with its cells
        w.Editor.InsertRows(medium, 0, 2);
        Assert.Equal("192,230,245 bold in 1", Of(medium, "A7"));
        w.Editor.Undo();
        Assert.Equal("192,230,245 bold in 1", Of(medium, "A5"));
        for (var i = 1; i <= 28; i++) Assert.True(BuiltInPivotStyles.Get($"PivotStyleLight{i}") is not null && BuiltInPivotStyles.Get($"PivotStyleMedium{i}") is not null && BuiltInPivotStyles.Get($"PivotStyleDark{i}") is not null);
    }

    [Fact]
    public void Table_styles_give_their_parts_the_right_colors()
    {
        using var w = Workbook.New(SheetCulture.English);
        var s = w.Active;
        for (var r = 0; r < 4; r++)
            for (var c = 0; c < 3; c++) w.Editor.SetInput(s, r, c, r == 0 ? "H" + c : "1");
        var t = w.Editor.CreateTable(s, new CellRange(0, 0, 3, 2), hasHeader: true, "TableStyleMedium2");
        CellStyle At(int row, int column) => s.Look(row, column).Style;
        Assert.Equal((SheetColor.Theme(4), SheetColor.Theme(0), true), (At(0, 1).Fill.Foreground, At(0, 1).Font.Color, At(0, 1).Font.Bold));
        Assert.Equal(SheetColor.Theme(4, Most), At(1, 1).Fill.Foreground);
        Assert.True(At(2, 1).Fill.IsNone);
        Assert.Equal((LineKind.Thin, LineKind.None, LineKind.Thin), (At(1, 0).Border.Left.Kind, At(1, 1).Border.Left.Kind, At(2, 1).Border.Top.Kind));
        w.Editor.SetTableLook(s, t, "TableStyleDark3", rowStripes: true, columnStripes: true, firstColumn: true, lastColumn: false);
        Assert.Equal((SheetColor.Theme(1), LineKind.Medium), (At(0, 0).Fill.Foreground, At(0, 0).Border.Bottom.Kind));
        Assert.Equal((SheetColor.Theme(5, Darker), LineKind.Medium, true), (At(2, 0).Fill.Foreground, At(2, 0).Border.Right.Kind, At(2, 0).Font.Bold));
        Assert.Equal(SheetColor.Theme(5), At(2, 1).Fill.Foreground);
        Assert.Equal(60, BuiltInTableStyles.Names.Count(n => BuiltInTableStyles.Get(n) is { Parts.Count: > 4 }));
    }
}
