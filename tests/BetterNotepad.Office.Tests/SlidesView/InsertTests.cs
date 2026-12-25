using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Tables, pictures and charts through the commands of the ribbon and the pointer.</summary>
public sealed class InsertTests
{
    private const long Pt = 12700;

    private static T Made<T>(SlidesHarness h) where T : Shape => Assert.IsType<T>(h.Shape(Assert.Single(h.Selected)));

    internal static byte[] Png(int width, int height)
    {
        // noise, so that a smaller picture is really a smaller file
        var pixels = new byte[width * height * 4];
        new Random(5).NextBytes(pixels);
        for (var i = 3; i < pixels.Length; i += 4) pixels[i] = 255;
        return PictureFile.Png(BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, pixels, width * 4));
    }

    [Fact]
    public void A_table_is_made_filled_and_changed() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.View.RunCommand("slides.table.insert", new TableSize(3, 4));
        var id = Made<TableShape>(h).Id;
        Table T() => ((TableShape)h.Shape(id)).Table;
        Assert.Equal((3, 4), (T().Rows.Length, T().Columns.Length));
        Assert.True(h.View.Contexts.HasFlag(SlidesContexts.Table));

        // click into the second cell of the second row, type, Tab on
        var frame = h.Editor.BoxOnPage(id);
        double x = frame.X / (double)Pt, y = frame.Y / (double)Pt, w = T().Columns[0].Width / (double)Pt, r = T().Rows[0].Height / (double)Pt;
        h.Click(x + w * 1.5, y + r * 1.5);
        h.Type("raz");
        h.Key(Key.Tab);
        h.Type("dwa");
        Assert.Equal(("raz", "dwa"), (T()[1, 1].Text.PlainText, T()[1, 2].Text.PlainText));

        h.View.RunCommand("slides.table.row.below");
        h.View.RunCommand("slides.table.col.left");
        Assert.Equal((4, 5), (T().Rows.Length, T().Columns.Length));
        h.View.RunCommand("slides.table.banded", false);
        Assert.False(T().Options.BandedRows);
        Assert.Equal(false, h.View.Commands.State("slides.table.banded").Checked);

        // drag over cells, merge them, color them
        h.DragMouse(new Point(x + w * 0.3, y + r * 0.5), new Point(x + w * 0.9, y + r * 1.5));
        Assert.NotNull(h.Editor.Selection.Cells);
        h.View.RunCommand("slides.table.merge");
        Assert.True(T()[0, 0].RowSpan > 1);
        h.View.RunCommand("slides.table.shading", new RibbonColor(null, "accent2"));
        Assert.Contains("accent2", T()[0, 0].Xml, StringComparison.Ordinal);
        h.View.RunCommand("slides.table.margins.set", "wide");
        Assert.Equal("wide", h.View.Commands.State("slides.table.margins.set").Value);
        h.View.RunCommand("slides.table.borders.width", 3.0);
        Assert.Contains("w=\"38100\"", T()[0, 0].Xml, StringComparison.Ordinal);

        h.View.RunCommand("slides.table.style.clear");
        Assert.Equal("{2D5ABB26-0587-4C30-8999-92F81FD0307C}", T().StyleId);
        h.View.RunCommand("slides.table.delete.table");
        Assert.Null(h.Editor.Page!.Find(id));
    });

    [Fact]
    public void Lines_of_a_table_are_dragged() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.View.RunCommand("slides.table.insert", new TableSize(2, 3));
        var id = Made<TableShape>(h).Id;
        Table T() => ((TableShape)h.Shape(id)).Table;
        var frame = h.Editor.BoxOnPage(id);
        double x = frame.X / (double)Pt, y = frame.Y / (double)Pt, w = T().Columns[0].Width / (double)Pt, r = T().Rows[0].Height / (double)Pt;
        var all = T().Columns.Sum(static c => c.Width);
        h.DragMouse(new Point(x + w, y + r * 0.5), new Point(x + w + 40, y + r * 0.5));
        Assert.InRange(T().Columns[0].Width / (double)Pt, w + 39, w + 41);
        // the neighbor gave the room
        Assert.Equal(all, T().Columns.Sum(static c => c.Width), 2.0);
        h.DragMouse(new Point(x + 20, y + r), new Point(x + 20, y + r + 30));
        Assert.InRange(T().Rows[0].Height / (double)Pt, r + 29, r + 31);
    });

    [Fact]
    public void A_picture_is_put_in_changed_and_cropped() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Picked = [new PickedFile("Zdjęcie.png", Png(400, 200))];
        h.View.RunCommand("slides.picture");
        var id = Made<PictureShape>(h).Id;
        PictureShape P() => (PictureShape)h.Shape(id);
        var box = P().OwnBox!.Value;
        Assert.Equal(2, box.Width / (double)box.Height, 2);

        h.View.RunCommand("slides.picture.brightness", 20.0);
        Assert.Equal(20.0, h.View.Commands.State("slides.picture.brightness").Value);
        h.View.RunCommand("slides.picture.recolor", "accent3");
        Assert.Equal("accent3", h.View.Commands.State("slides.picture.recolor").Value);
        h.View.RunCommand("slides.picture.transparency", 40.0);
        Assert.Equal(40.0, h.View.Commands.State("slides.picture.transparency").Value);
        h.View.RunCommand("slides.picture.style", "oval.black");
        Assert.Contains("prst=\"ellipse\"", P().Xml, StringComparison.Ordinal);
        // the frame is one step
        h.Editor.Undo();
        Assert.Contains("prst=\"rect\"", P().Xml, StringComparison.Ordinal);

        h.View.RunCommand("slides.picture.crop.ratio", "1:1");
        Assert.Equal(P().OwnBox!.Value.Width, P().OwnBox!.Value.Height);
        Assert.Equal(0.25, P().Crop.Left, 3);
        Assert.Equal(0.25, P().Crop.Right, 3);

        // with the crop frame: the right edge inwards
        h.View.RunCommand("slides.picture.crop");
        Assert.True(h.View.IsCropping);
        var now = P().OwnBox!.Value;
        double right = (now.X + now.Width) / (double)Pt, middle = (now.Y + now.Height / 2) / (double)Pt;
        h.DragMouse(new Point(right, middle), new Point(right - 40, middle), ModifierKeys.Alt);
        h.Key(Key.Enter);
        Assert.False(h.View.IsCropping);
        Assert.InRange(P().OwnBox!.Value.Width / (double)Pt, now.Width / (double)Pt - 41, now.Width / (double)Pt - 39);
        Assert.True(P().Crop.Right > 0.25);
        h.View.RunCommand("slides.picture.reset");
        Assert.Equal((0, 0, 0, 0), P().Crop);
    });

    [Fact]
    public void Pictures_that_are_too_large_are_stored_smaller() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Picked = [new PickedFile("large.png", Png(2400, 1600))];
        h.View.RunCommand("slides.picture");
        h.Editor.SetBoxes(new Dictionary<int, ShapeBox> { [h.Selected[0]] = new ShapeBox { X = 0, Y = 0, Width = 150 * Pt, Height = 100 * Pt } });
        var smaller = BetterNotepad.Slides.Wpf.View.SlidesView.SmallerPictures(h.Document, h.Package);
        var (image, gain) = Assert.Single(smaller).Value;
        Assert.True(gain > 0);
        // still sharp at the size it is shown
        var pixels = PictureFile.Decode(image.Bytes)!.PixelWidth;
        Assert.InRange(pixels, 300, 900);
        var before = h.Package.SizeOf(smaller.Keys.Single());
        h.Editor.StoreSmaller(smaller.ToDictionary(static x => x.Key, static x => x.Value.Image));
        Assert.True(PresentationEditor.Pictures(h.Document, h.Package).Single().Bytes < before);
        Assert.Empty(BetterNotepad.Slides.Wpf.View.SlidesView.SmallerPictures(h.Document, h.Package));
    });

    [Fact]
    public void A_chart_is_made_and_its_data_are_typed() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.View.RunCommand("slides.chart.insert", "column");
        var id = Made<ChartShape>(h).Id;
        ChartModel M() => new ChartEditor(h.Package.ReadText(h.Editor.ChartPart(id)!)).Read();
        Assert.Equal("column", h.View.Commands.State("slides.chart.type.set").Value);
        h.View.RunCommand("slides.chart.type.set", "bar");
        Assert.Equal(ChartKind.Bar, M().Groups[0].Kind);
        foreach (var where in new[] { "overlay", "above", "none" })
        {
            h.View.RunCommand("slides.chart.title.set", where);
            Assert.Equal(where, h.View.Commands.State("slides.chart.title.set").Value);
        }
        foreach (var where in new[] { "right", "top", "none", "left", "bottom" })
        {
            h.View.RunCommand("slides.chart.legend.set", where);
            Assert.Equal(where, h.View.Commands.State("slides.chart.legend.set").Value);
        }
        foreach (var part in new[] { "labels", "grid", "axes" })
            foreach (var on in new[] { false, true })
            {
                h.View.RunCommand("slides.chart." + part, on);
                Assert.Equal(on, h.View.Commands.State("slides.chart." + part).Checked);
            }

        var (series, points) = (M().Groups[0].Series.Count, M().Groups[0].Series[0].Values.Count);
        h.View.RunCommand("slides.chart.switch");
        Assert.Equal((points, series), (M().Groups[0].Series.Count, M().Groups[0].Series[0].Values.Count));
        h.View.RunCommand("slides.chart.data");
        Assert.NotNull(h.View.ChartData);
        h.Key(Key.Escape);
        Assert.Null(h.View.ChartData);
    });

    [Fact]
    public void Text_a_picture_and_cells_are_pasted_into_a_slide() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 300, 100, text: "Tekst")]);
        // into the text at the caret
        h.View.WriteIn(2);
        h.Key(Key.End);
        h.Clipboard = new DataObject(DataFormats.UnicodeText, " dalej");
        h.View.RunCommand("slides.paste.text");
        Assert.Equal("Tekst dalej", h.TextOf(2));
        // without a caret: a box of its own
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        h.Clipboard = new DataObject(DataFormats.UnicodeText, "raz\r\ndwa");
        h.View.RunCommand("slides.paste");
        var box = Assert.Single(h.Editor.Page!.Shapes.OfType<AutoShape>(), static s => s.Id != 2);
        Assert.Equal("raz\ndwa", box.Text!.PlainText);
        // one step to undo
        h.Editor.Undo();
        Assert.Single(h.Editor.Page!.Shapes);

        // cells of Excel come as lines with tabs and as HTML
        h.View.SelectShapes([]);
        h.Clipboard = new DataObject(DataFormats.UnicodeText, "Miasto\tKwota\r\nŁódź\t12,50\r\n");
        h.View.RunCommand("slides.paste");
        var table = Assert.Single(h.Editor.Page!.Shapes.OfType<TableShape>()).Table;
        Assert.Equal(("Łódź", "12,50"), (table[1, 0].Text.PlainText, table[1, 1].Text.PlainText));
        h.Editor.Undo();
        var html = new DataObject(DataFormats.Html, "<html><body><!--StartFragment--><table><tr><td><b>A</b></td><td><b>B</b></td></tr><tr><td>1</td><td>2</td></tr></table><!--EndFragment--></body></html>");
        h.Clipboard = html;
        h.View.RunCommand("slides.paste");
        Assert.Equal("2", Assert.Single(h.Editor.Page!.Shapes.OfType<TableShape>()).Table[1, 1].Text.PlainText);

        h.View.SelectShapes([]);
        h.Clipboard = new DataObject("PNG", new MemoryStream(Png(300, 150)));
        h.View.RunCommand("slides.paste");
        var picture = Assert.Single(h.Editor.Page!.Shapes.OfType<PictureShape>()).OwnBox!.Value;
        Assert.Equal(2, picture.Width / (double)picture.Height, 2);
        Assert.Empty(h.Notices);
        // nothing that can be used: it is said
        h.Clipboard = new DataObject("Something else", "x");
        h.View.RunCommand("slides.paste");
        Assert.Single(h.Notices);
    });

    [Fact]
    public void Looks_of_shapes() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 200, 100, "<a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill>")]);
        h.Click(200, 150);
        string X() => h.Shape(2).Xml;
        h.View.RunCommand("slides.object.fill.gradient", "light.corner");
        Assert.Contains("a:gradFill", X(), StringComparison.Ordinal);
        // made of the color of the theme, not of what it happens to look like
        Assert.Contains("<a:schemeClr val=\"accent2\"><a:lumMod val=\"40000\"/><a:lumOff val=\"60000\"/>", X(), StringComparison.Ordinal);
        h.View.RunCommand("slides.object.shadow", "bottomRight");
        Assert.Contains("dir=\"2700000\"", X(), StringComparison.Ordinal);
        h.View.RunCommand("slides.object.glow", "accent1.11");
        h.View.RunCommand("slides.object.softedge", 5.0);
        h.View.RunCommand("slides.object.reflection", "half");
        Assert.Contains("a:glow", X(), StringComparison.Ordinal);
        Assert.Contains("a:softEdge", X(), StringComparison.Ordinal);
        Assert.Contains("a:reflection", X(), StringComparison.Ordinal);
        Assert.Contains("a:outerShdw", X(), StringComparison.Ordinal);
        h.View.RunCommand("slides.object.shadow", "none");
        Assert.DoesNotContain("a:outerShdw", X(), StringComparison.Ordinal);
        // the galleries have the colors of this slide
        Assert.NotEmpty(h.View.Commands.Choices("slides.shape.style"));
    });
}
