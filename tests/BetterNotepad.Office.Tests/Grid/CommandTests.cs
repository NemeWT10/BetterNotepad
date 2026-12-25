using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>The ribbon's commands reach the sheet and tell their state.</summary>
public sealed class CommandTests(Xunit.Abstractions.ITestOutputHelper output)
{
    private static void With(Action<ViewHarness, IRibbonCommands> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h, SheetCommands.Connect(h.View));
    });

    /// <summary>Left to the app: files, spelling, charts and shapes, picture editing, things not offered.</summary>
    private static readonly string[] AppsOwn = ["sheet.picture.edit"];

    [Fact]
    public void EveryCommandOfTheRibbonIsConnectedOrTheApps() => With((h, _) =>
    {
        var missing = SheetCommands.Connect(h.View).Missing(SheetRibbon.Definition).Where(id => !AppsOwn.Any(a => id == a || id.StartsWith(a + ".", StringComparison.Ordinal))).ToArray();
        output.WriteLine(string.Join(", ", missing));
        Assert.Empty(missing);
    });

    [Fact]
    public void AskingForEveryStateWorksWithAndWithoutAWorkbook() => With((h, r) =>
    {
        foreach (var c in SheetRibbon.Definition.Commands())
        {
            _ = r.State(c.Id);
            _ = r.Choices(c.Id);
        }
        h.View.Book = null;
        foreach (var c in SheetRibbon.Definition.Commands()) Assert.False(r.State(c.Id) is { Enabled: true } && c.Id is "sheet.bold" or "sheet.cut");
    });

    [Fact]
    public void FontsColorsAndBorders() => With((h, r) =>
    {
        h.Fill("B2", [1]).Select("B2:C3");
        r.Execute("sheet.font", "Arial");
        r.Execute("sheet.font.size", 14.0);
        r.Execute("sheet.font.grow", null);
        r.Execute("sheet.fill", new RibbonColor(null, "accent1", 0.4));
        r.Execute("sheet.font.color", new RibbonColor(new Rgba(0xFFFF0000)));
        r.Execute("sheet.borders.set", "all");
        r.Execute("sheet.align.center", null);
        r.Execute("sheet.rotate.set", "up45");
        r.Execute("sheet.numfmt", "currency");
        var s = h.Sheet.Style(2, 2);
        Assert.Equal(("Arial", 16.0), (s.Font.Name, s.Font.Size));
        Assert.Equal(SheetColor.Theme(4, 0.4), s.Fill.Foreground);
        Assert.Equal(SheetColor.Rgb(0xFF0000), s.Font.Color);
        Assert.Equal((LineKind.Thin, LineKind.Thin), (s.Border.Left.Kind, s.Border.Bottom.Kind));
        Assert.Equal((HorizontalAlign.Center, 45), (s.Alignment.Horizontal, s.Alignment.Rotation));
        Assert.Equal("1,00 zł", h.Text("B2").Replace('\u00A0', ' '));
        Assert.Equal("Arial", r.State("sheet.font").Value);
        Assert.Equal("currency", r.State("sheet.numfmt").Value);
        Assert.Equal("accent1", ((RibbonColor)r.State("sheet.fill").Value!).ThemeSlot);
        Assert.True(r.State("sheet.align.center").Checked);
    });

    [Fact]
    public void TablesRulesAndPage() => With((h, r) =>
    {
        h.Fill("A1", ["Miasto", "Kwota"], ["Kraków", 5], ["Gdańsk", 7]).Select("A1");
        r.Execute("sheet.table.format.set", "TableStyleMedium9");
        Assert.Equal(("TableStyleMedium9", "A1:B3"), (h.Sheet.Tables[0].StyleName, h.Sheet.Tables[0].Range.ToString()));
        r.Execute("sheet.table.total", null);
        Assert.True(h.Sheet.Tables[0].HasTotals);
        r.Execute("sheet.table.banded", null);
        Assert.False(h.Sheet.Tables[0].RowStripes);
        h.Select("B2:B3");
        r.Execute("sheet.cf.scales", "green-yellow-red");
        Assert.Equal(SheetColor.Rgb(0xF8696B), h.Sheet.Rules[0].ColorScale!.Colors[0]);
        Assert.NotNull(h.Sheet.Look(2, 1).Scale);
        r.Execute("sheet.cf.icons", "3Arrows");
        Assert.NotNull(h.Sheet.Look(1, 1).Icon);
        r.Execute("sheet.cf.bars", "blue");
        Assert.NotNull(h.Sheet.Look(1, 1).Bar);
        r.Execute("sheet.cf.clear.sheet", null);
        Assert.Equal(0, h.Sheet.Rules.Count);
        r.Execute("sheet.orientation.set", "landscape");
        r.Execute("sheet.scale.width", "1");
        Assert.True(h.Sheet.Page is { Landscape: true, FitToPage: true, FitWidth: 1, FitHeight: 0 });
        r.Execute("sheet.printarea.set", null);
        Assert.Contains(h.Book.Names, n => n.Name == DefinedName.PrintArea);
        Assert.True(r.Choices("sheet.table.style").Count >= 60);
    });

    [Fact]
    public void FunctionsAndSpecialCells() => With((h, r) =>
    {
        h.Fill("A1", [1, 2], [null, 4]).Type("C1", "=A1/0").Select("A3");
        r.Execute("sheet.fn.math.insert", "ROUND");
        Assert.Equal("=ZAOKR()", h.Editor.Text);
        Assert.Equal(7, h.Editor.SelectionStart);
        h.View.CancelEdit();
        r.Execute("sheet.errors.next", null);
        Assert.Equal("C1", h.Active);
        h.Select("A1:B2");
        r.Execute("sheet.select.blanks", null);
        Assert.Equal("A2", h.Selected);
        h.Select("A1");
        r.Execute("sheet.select.formulas", null);
        Assert.Equal("C1", h.Selected);
        r.Execute("sheet.format.cells", null);
        Assert.NotNull(h.View.LastForm);
        r.Execute("sheet.picture", null);
        Assert.Equal(["picture"], h.Dialogs); // choosing a file is up to the app
    });

    [Fact]
    public void ANewPictureShowsAndIsSelected() => With((h, r) =>
    {
        var image = GridHarness.Draw(new System.Windows.Controls.Border { Background = System.Windows.Media.Brushes.Red }, 40, 20);
        var enc = new System.Windows.Media.Imaging.PngBitmapEncoder();
        enc.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
        using var ms = new MemoryStream();
        enc.Save(ms);
        h.Select("B2");
        h.View.InsertPicture(ms.ToArray(), "png", 40, 20);
        Assert.NotNull(h.View.Info!.Drawing);
        r.Execute("sheet.object.width", 2.0 * 72 / 2.54); // points, whatever the field shows
        Assert.Equal(1.0, h.View.ObjectSize!.Value.Height, 1);
        // made and decoded in the background, as in the app: drawn again when it is there
        var place = h.View.Surface.CellRect(ViewHarness.R("B2"));
        var color = 0u;
        for (var until = Environment.TickCount64 + 60000; color != 0xFFFF0000 && Environment.TickCount64 < until;)
        {
            GridHarness.Pump();
            color = GridHarness.Pixel(GridHarness.Draw(h.View.Surface, 600, 400), (int)(place.X + GridHarness.Px(20)), (int)(place.Y + GridHarness.Px(15)));
        }
        Assert.Equal(0xFFFF0000, color);
        h.Key(System.Windows.Input.Key.Delete);
        Assert.Equal(0, h.Sheet.Drawings.Count);
    });

    [Fact]
    public void ChartsAndShapesAreMadeAndChanged() => With((h, r) =>
    {
        h.Fill("A1", ["Miesiąc", "Sklep"], ["sty", 5], ["lut", 7], ["mar", 6]).Select("A2");
        r.Execute("sheet.chart.insert", "column.clustered");
        var chart = h.View.Info!.Drawing!;
        Assert.Equal(DrawingKind.Chart, chart.Kind);
        Assert.Equal("Arkusz1!$B$2:$B$4", h.View.SelectedChart!.Groups[0].Series[0].Values!.Formula);
        r.Execute("sheet.chart.type.set", "line");
        Assert.Equal(Charts.ChartKind.Line, h.View.SelectedChart!.Groups[0].Kind);
        r.Execute("sheet.chart.legend.set", "none");
        Assert.Null(h.View.SelectedChart!.Legend);
        r.Execute("sheet.chart.labels", null);
        Assert.True(r.State("sheet.chart.labels").Checked);
        Assert.Equal(1, h.Sheet.Drawings.Count);
        r.Execute("sheet.shape.insert", "star5");
        r.Execute("sheet.textbox", null);
        Assert.Equal(3, h.Sheet.Drawings.Count);
        h.View.Surface.WaitsForObjects = true;
        GridHarness.Save(GridHarness.Draw(h.View, 900, 560), "view-new-objects");
        h.Select("A20");
        for (var i = 0; i < 6; i++) h.View.Undo();
        Assert.Equal(0, h.Sheet.Drawings.Count);
        h.Select("H20");
        r.Execute("sheet.chart.insert", "pie.plain");
        Assert.Single(h.Messages); // nothing to draw there
    });

    [Fact]
    public void TheStateOfTheViewCanBeKept() => With((h, _) =>
    {
        h.View.AddSheet();
        h.Select("C5:D9");
        h.View.ScrollTo(ViewHarness.C("B3"));
        h.View.Zoom = 1.25;
        var state = h.View.CaptureState()!;
        h.View.ShowSheet(h.Book.Sheets[0]);
        h.View.RestoreState(state);
        Assert.Equal(("Arkusz2", "C5:D9", 1.25, "B3"), (h.Sheet.Name, h.Selected, h.View.Zoom, h.View.TopLeft.ToString()));
        h.View.RestoreState("nonsense");
        h.View.RestoreState("Nie ma|A1|A1|A1|1");
        Assert.Equal("Arkusz2", h.Sheet.Name);
        h.View.RememberView();
        Assert.Equal(125, h.Sheet.View.Zoom);
    });
}
