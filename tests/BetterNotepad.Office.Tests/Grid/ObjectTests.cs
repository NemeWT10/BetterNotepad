using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Pictures and shapes in the view: turning, mirroring, sizing when turned, cropping in place, another file, order. Every action is one step for undo.</summary>
public sealed class ObjectTests
{
    private static void With(Action<ViewHarness, IRibbonCommands> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h, SheetCommands.Connect(h.View));
    });

    /// <summary>A picture whose four quarters are red, green, blue and yellow.</summary>
    private static byte[] Quarters(int width = 80, int height = 40)
    {
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            var brushes = new[] { Brushes.Red, Brushes.Lime, Brushes.Blue, Brushes.Yellow };
            for (var i = 0; i < 4; i++) dc.DrawRectangle(brushes[i], null, new Rect(i % 2 * width / 2.0, i / 2 * height / 2.0, width / 2.0, height / 2.0));
        }
        var b = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        var enc = new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create(b));
        using var ms = new MemoryStream();
        enc.Save(ms);
        return ms.ToArray();
    }

    private static ObjectFrame Frame(ViewHarness h) => h.View.Surface.FrameOf(h.View.Info!.Drawing!);

    /// <summary>A place in the upright view of the selected object (0…1 across and down) on the surface.</summary>
    private static Point At(ViewHarness h, double x, double y, double above = 0)
    {
        h.View.UpdateLayout();
        var f = Frame(h);
        var p = new Point(f.Box.X + f.Box.Width * x, f.Box.Y + f.Box.Height * y - GridHarness.Px(above));
        p = new RotateTransform(f.Angle, f.Center.X, f.Center.Y).Transform(p);
        var l = h.View.Surface.Layout;
        return new Point(p.X + l.MainColumns.Start - l.MainColumns.Scroll, p.Y + l.MainRows.Start - l.MainRows.Scroll);
    }

    /// <summary>The color of the selected object at a place in its upright view.</summary>
    private static uint Color(ViewHarness h, double x, double y)
    {
        var at = At(h, x, y);
        for (var until = Environment.TickCount64 + 30000; ;)
        {
            GridHarness.Pump();
            var c = GridHarness.Pixel(GridHarness.Draw(h.View.Surface, 1000, 600), (int)at.X, (int)at.Y);
            if (c is 0xFFFF0000 or 0xFF00FF00 or 0xFF0000FF or 0xFFFFFF00 || Environment.TickCount64 > until) return c;
        }
    }

    private const uint Red = 0xFFFF0000, Green = 0xFF00FF00, Blue = 0xFF0000FF, Yellow = 0xFFFFFF00;

    [Fact]
    public void AQuarterTurnKeepsMiddleAndSize() => With((h, r) =>
    {
        h.Select("D8");
        h.View.InsertPicture(Quarters(160, 80), "png", 160, 80);
        var before = Frame(h);
        r.Execute("sheet.object.rotate.right", null);
        var turned = Frame(h);
        Assert.Equal((90.0, before.Center, before.Box.Size), (turned.Angle, turned.Center, turned.Box.Size));
        // the cells it is anchored to are those the lying box covers, as Excel does it
        var place = h.View.Surface.PlaceOf(h.View.Info!.Drawing!.Anchor);
        Assert.Equal((GridHarness.Px(80), GridHarness.Px(160)), (place.Width, place.Height));
        Assert.Equal((Red, Green, Blue), (Color(h, 0.2, 0.2), Color(h, 0.8, 0.2), Color(h, 0.2, 0.8)));
        r.Execute("sheet.object.rotate.left", null);
        Assert.Equal(before, Frame(h));
        h.Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true);
        Assert.Equal(before, h.View.Surface.FrameOf(h.Sheet.Drawings[0]));
        // three turns more near the corner of the sheet: it is moved in, not squeezed
        h.View.SelectDrawing(h.Sheet.Drawings[0]);
        h.View.AlignObject("left");
        h.View.AlignObject("top");
        for (var i = 0; i < 4; i++) r.Execute("sheet.object.rotate.right", null);
        Assert.Equal(before.Box.Size, Frame(h).Box.Size);
    });

    [Fact]
    public void MirroringShowsTheOtherSide() => With((h, r) =>
    {
        h.Select("C4");
        h.View.InsertPicture(Quarters(), "png", 80, 40);
        r.Execute("sheet.object.flip.h", null);
        Assert.Equal((Green, Red), (Color(h, 0.2, 0.2), Color(h, 0.8, 0.2)));
        r.Execute("sheet.object.flip.v", null);
        Assert.Equal(Yellow, Color(h, 0.2, 0.2));
        h.Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true);
        Assert.False(SheetSurface.StateOf(h.Sheet.Drawings[0]).FlipH);
    });

    [Fact]
    public void TheRoundHandleTurns() => With((h, _) =>
    {
        h.View.InsertShape("rect");
        var handle = At(h, 0.5, 0, above: 24);
        Assert.Same(Cursors.Hand, h.View.CursorAt(handle));
        // pulled to the right of the middle: a quarter, held by Shift in steps of 15 degrees
        var f = Frame(h);
        var middle = At(h, 0.5, 0.5);
        h.View.DragMouse(handle, middle + new Vector(GridHarness.Px(100), GridHarness.Px(3)));
        Assert.Equal((90.0, f.Center), (Frame(h).Angle, Frame(h).Center)); // three degrees beside straight is straight
        h.View.DragMouse(At(h, 0.5, 0, above: 24), At(h, 0.5, 0.5) + new Vector(GridHarness.Px(50), GridHarness.Px(-45)), mods: ModifierKeys.Shift);
        Assert.Equal(45, Frame(h).Angle);
        // no room above at the edge of the sheet: it hangs below, and pulls the same way
        h.View.RotateObject(-45);
        h.View.AlignObject("top");
        handle = At(h, 0.5, 1, above: -24);
        Assert.Same(Cursors.Hand, h.View.CursorAt(handle));
        h.View.DragMouse(handle, At(h, 0.5, 0.5) + new Vector(GridHarness.Px(-100), 0));
        Assert.Equal(90, Frame(h).Angle);
    });

    [Fact]
    public void ATurnedObjectIsSizedInItsOwnDirections() => With((h, r) =>
    {
        h.Select("E10");
        h.View.InsertShape("rect");
        r.Execute("sheet.object.rotate.right", null);
        var f = Frame(h);
        Point TopLeft() => At(h, 0, 0);
        var fixedCorner = TopLeft();
        // its right side points down on the screen now
        h.View.DragMouse(At(h, 1, 0.5), At(h, 1, 0.5) + new Vector(0, GridHarness.Px(40)));
        var n = Frame(h);
        Assert.Equal((f.Box.Width + GridHarness.Px(40), f.Box.Height, 90.0), (n.Box.Width, n.Box.Height, n.Angle));
        Assert.True((TopLeft() - fixedCorner).Length < 1.5, "the other side has to stay where it is");
        h.Key(Key.Z, ctrl: true);
        Assert.Equal(f, h.View.Surface.FrameOf(h.Sheet.Drawings[0]));
    });

    [Fact]
    public void ProportionsAreKeptWhenLocked() => With((h, r) =>
    {
        h.Select("C4");
        h.View.InsertPicture(Quarters(), "png", 80, 40);
        Assert.True(r.State("sheet.object.lock").Checked);
        r.Execute("sheet.object.width", 4.0 * 72 / 2.54);
        Assert.Equal(2.0, h.View.ObjectSize!.Value.Height, 1);
        r.Execute("sheet.object.lock", null);
        Assert.False(r.State("sheet.object.lock").Checked);
        r.Execute("sheet.object.width", 2.0 * 72 / 2.54);
        Assert.Equal((2.0, 2.0), (Math.Round(h.View.ObjectSize!.Value.Width, 1), Math.Round(h.View.ObjectSize!.Value.Height, 1)));
    });

    [Fact]
    public void CroppingInPlace() => With((h, r) =>
    {
        h.Select("C4");
        h.View.InsertPicture(Quarters(160, 80), "png", 160, 80);
        var f = Frame(h);
        r.Execute("sheet.picture.crop", null);
        Assert.True(r.State("sheet.picture.crop").Checked);
        // the left half goes, only the clear part gets smaller
        h.View.DragMouse(At(h, 0, 0.5), At(h, 0.5, 0.5));
        Color(h, 0.8, 0.2);
        GridHarness.Save(GridHarness.Draw(h.View, 700, 360), "view-crop");
        Assert.Equal(f, h.View.Surface.FrameOf(h.Sheet.Drawings[0])); // nothing is changed yet
        h.Key(Key.Enter);
        Assert.False(h.View.IsCropping);
        var cut = Frame(h);
        Assert.Equal((new Rect(f.Box.X + GridHarness.Px(80), f.Box.Y, GridHarness.Px(80), GridHarness.Px(80)), 0.5), (cut.Box, Math.Round(SheetSurface.StateOf(h.View.Info!.Drawing!).Crop.Left, 3)));
        Assert.Equal((Green, Yellow), (Color(h, 0.5, 0.2), Color(h, 0.5, 0.8)));
        // the whole picture is still there: opened wider again
        r.Execute("sheet.picture.crop", null);
        h.View.DragMouse(At(h, 0, 0.5), At(h, 0, 0.5) + new Vector(GridHarness.Px(-80), 0));
        h.Key(Key.Enter);
        Assert.Equal((f, 0.0), (Frame(h), SheetSurface.StateOf(h.View.Info!.Drawing!).Crop.Left));
        // Esc gives up, and each cropping was one step
        r.Execute("sheet.picture.crop", null);
        h.View.DragMouse(At(h, 1, 0.5), At(h, 0.5, 0.5));
        h.Key(Key.Escape);
        Assert.Equal((f, false), (Frame(h), h.View.IsCropping));
        h.Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true);
        Assert.Equal(f, h.View.Surface.FrameOf(h.Sheet.Drawings[0]));
    });

    [Fact]
    public void AMirroredPictureIsCutWhereItIsSeen() => With((h, r) =>
    {
        h.Select("C4");
        h.View.InsertPicture(Quarters(160, 80), "png", 160, 80);
        r.Execute("sheet.object.flip.h", null);
        r.Execute("sheet.picture.crop", null);
        h.View.DragMouse(At(h, 0, 0.5), At(h, 0.5, 0.5)); // green is at the left now, and goes
        h.Key(Key.Enter);
        Assert.Equal((Red, Blue), (Color(h, 0.5, 0.2), Color(h, 0.5, 0.8)));
    });

    [Fact]
    public void AnotherFileAndTheOriginal() => With((h, r) =>
    {
        h.Select("C4");
        h.View.InsertPicture(Quarters(160, 80), "png", 160, 80);
        var f = Frame(h);
        r.Execute("sheet.picture.replace", null);
        Assert.Equal(["replacePicture"], h.Dialogs);
        // same proportions: the same frame. Others: inside of it, undistorted, around the same middle
        h.View.ReplacePicture(Quarters(40, 20), "png");
        Assert.Equal(f, Frame(h));
        h.View.ReplacePicture(Quarters(50, 50), "png");
        Assert.Equal((new Size(GridHarness.Px(80), GridHarness.Px(80)), f.Center), (Frame(h).Box.Size, Frame(h).Center));
        Assert.Equal(Red, Color(h, 0.2, 0.2));
        r.Execute("sheet.object.outline", new RibbonColor(new Rgba(0xFF00B050)));
        r.Execute("sheet.object.outline.width", 3.0);
        r.Execute("sheet.object.rotate.right", null);
        Assert.Equal(3.0, r.State("sheet.object.outline.width").Value);
        r.Execute("sheet.picture.reset", null);
        Assert.Equal((new Size(50 * ScreenScale.Value, 50 * ScreenScale.Value), 0.0, null), (Frame(h).Box.Size, Frame(h).Angle, h.View.SelectedObjectState!.LineWidth));
    });

    [Fact]
    public void LooksOrderAndMenu() => With((h, r) =>
    {
        h.View.InsertShape("ellipse");
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFFFF0000), "accent2", 0.4));
        r.Execute("sheet.object.outline.dash", "dash");
        var xml = h.View.Info!.Drawing!.OriginXml!;
        Assert.Contains("<a:schemeClr val=\"accent2\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:schemeClr>", xml);
        Assert.Equal("dash", r.State("sheet.object.outline.dash").Value);
        r.Execute("sheet.object.fill", RibbonColor.None);
        Assert.Equal(RibbonColor.None, r.State("sheet.object.fill").Value);

        h.View.InsertShape("rect");
        var top = h.View.Info!.Drawing!.Id;
        r.Execute("sheet.object.back", null);
        Assert.Equal(top, h.Sheet.Drawings[0].Id);
        r.Execute("sheet.object.front.all", null);
        Assert.Equal(top, h.Sheet.Drawings[1].Id);
        var names = h.View.ObjectMenuOf(h.View.Info.Drawing).OfType<System.Windows.Controls.MenuItem>().Select(i => (string)i.Header).ToArray();
        Assert.Contains("Obróć w prawo o 90°", names);
        Assert.DoesNotContain("Przytnij", names); // a shape has nothing to crop
    });

    [Fact]
    public void ChartsHaveAGroundAnOutlineAndAxes() => With((h, r) =>
    {
        h.Fill("A1", ["Miesiąc", "Sklep"], ["sty", 5], ["lut", 7]).Select("A2");
        r.Execute("sheet.chart.insert", "column.clustered");
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFFFFF2CC)));
        r.Execute("sheet.object.outline.width", 2.25);
        string Xml() => h.Book.ChartXml(h.View.Info!.Drawing!.Target!);
        Assert.Matches("</c:chart><c:spPr>.*<a:srgbClr val=\"FFF2CC\"/>.*<a:ln w=\"28575\"", Xml());
        Assert.True(r.State("sheet.chart.axes").Checked);
        r.Execute("sheet.chart.axes", null);
        Assert.False(r.State("sheet.chart.axes").Checked);
        Assert.All(h.View.SelectedChart!.Axes, a => Assert.True(a.Deleted));
        r.Execute("sheet.chart.axes", null);
        Assert.True(r.State("sheet.chart.axes").Checked);
        Assert.False(r.State("sheet.object.rotate.right").Enabled); // as in Excel
        for (var i = 0; i < 5; i++) h.View.Undo();
        Assert.Empty(h.Sheet.Drawings);
    });

    [Fact]
    public void TheFormOfAChart() => With((h, r) =>
    {
        h.Fill("A1", ["Miesiąc", "Sklep", "Internet"], ["sty", 5, 3], ["lut", 7, 4], ["mar", 6, 9]).Select("A2");
        r.Execute("sheet.chart.insert", "column.clustered");
        Assert.NotNull(h.Form("chartData", ("min", "10"), ("max", "5")));
        Assert.NotNull(h.Form("chartData", ("min", "dużo")));
        Assert.Null(h.Form("chartData", ("title", "Sprzedaż"), ("y", "tys. zł"), ("min", "0"), ("max", "12,5"), ("step", "2,5"), ("grid", false)));
        var c = h.View.SelectedChart!;
        var y = c.Axes.Single(a => a.Kind == Charts.ChartAxisKind.Value);
        Assert.Equal(("Sprzedaż", "tys. zł", 0.0, 12.5, 2.5, true), (c.Title!.Plain, y.Title!.Plain, y.Min, y.Max, y.Major, y.MajorGrid is null));

        h.View.RequestDialog("chartData");
        h.Control<BetterNotepad.Sheet.Wpf.Controls.ColorField>("color1").Take(new RibbonColor(new Rgba(0xFF00B050), "accent6"));
        h.Accept();
        var xml = h.Book.ChartXml(h.View.Info!.Drawing!.Target!);
        Assert.Matches("<c:idx val=\"1\"/>.*?<c:spPr><a:solidFill><a:schemeClr val=\"accent6\"/>", xml);
        h.Key(Key.Z, ctrl: true);

        // the slices of a pie have a color each
        h.Select("A2");
        h.View.Selection!.Select(ViewHarness.R("A1:B4"));
        r.Execute("sheet.chart.insert", "pie.plain");
        h.View.RequestDialog("chartData");
        h.Control<BetterNotepad.Sheet.Wpf.Controls.ColorField>("color2").Take(new RibbonColor(new Rgba(0xFF123456)));
        Assert.Equal(["sty", "lut", "mar"], h.View.LastForm!.AllFields.Where(f => f.Key.StartsWith("color")).Select(f => f.Label));
        h.Accept();
        Assert.Matches("<c:dPt><c:idx val=\"2\"/>.*?123456", h.Book.ChartXml(h.View.Info!.Drawing!.Target!));
    });

    /// <summary>Everything the commands for objects, charts and filters can write, in one file: for opening it with Excel and comparing by eye.</summary>
    [Fact]
    public void TheWorkbookForOpeningWithExcel() => With((h, r) =>
    {
        void Picture(string cell, int width = 160, int height = 80)
        {
            h.Select(cell);
            h.View.InsertPicture(Quarters(width, height), "png", width, height);
        }
        Picture("A1");
        r.Execute("sheet.object.rotate.right", null);
        r.Execute("sheet.object.outline", new RibbonColor(new Rgba(0xFFC00000)));
        r.Execute("sheet.object.outline.width", 4.5);
        Picture("D1");
        h.View.RotateObject(30);
        r.Execute("sheet.object.flip.h", null);
        r.Execute("sheet.object.outline.dash", "sysDash");
        Picture("G1");
        r.Execute("sheet.picture.crop", null);
        h.View.DragMouse(At(h, 0, 0.5), At(h, 0.25, 0.5));
        h.Key(Key.Enter);
        Picture("J1");
        h.View.ReplacePicture(Quarters(50, 50), "png");
        h.Fill("A20", ["Miesiąc", "Sklep", "Internet"], ["sty", 5, 3], ["lut", 7, 4], ["mar", 6, 9]).Select("A21");
        r.Execute("sheet.chart.insert", "column.clustered");
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFFFFF2CC)));
        r.Execute("sheet.object.outline.width", 2.25);
        h.View.RequestDialog("chartData");
        h.Control<BetterNotepad.Sheet.Wpf.Controls.ColorField>("color1").Take(new RibbonColor(new Rgba(0xFF00B050)));
        h.Accept();
        Assert.Null(h.Form("chartData", ("title", "Sprzedaż"), ("y", "tys. zł"), ("max", "12")));
        h.Select("A21");
        h.View.Selection!.Select(ViewHarness.R("A20:B23"));
        r.Execute("sheet.chart.insert", "column.clustered");
        r.Execute("sheet.chart.axes", null);
        for (var i = 0; i < 40; i++) h.Key(Key.Down); // it came over the first one

        h.View.AddSheet();
        h.Type("A1", "Data").Type("A2", "2024-03-07").Type("A3", "2024-01-20").Type("A4", "2024-01-05").Type("A5", "2023-12-31").Select("A1").Key(Key.L, shift: true, ctrl: true);
        h.View.SortRange(ViewHarness.R("A1:A5"), new SortKey(0));
        h.Book.Editor.SetFilterCriteria(h.Sheet, null, 0, new ValueFilter(default, false, new[] { new DateGroup("month", 2024, 1), new DateGroup("year", 2023) }));
        h.Fill("C1", ["Kwota"], [5]).Select("C2").Key(Key.B, ctrl: true);
        Assert.Null(h.Form("style.new", ("name", "Kwota ważna")));
        h.Book.Editor.Reply(h.Sheet, h.Book.Editor.AddComment(h.Sheet, ViewHarness.C("C2"), "Czy to dobra kwota?", "Ola").Id, "Tak.");
        h.View.AddSheet();
        h.Fill("H20", ["."]).Select("A1");
        h.View.InsertShape("ellipse");
        h.View.AlignObject("left");
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFFED7D31), "accent2", 0.4));
        r.Execute("sheet.object.outline", new RibbonColor(new Rgba(0xFF000000)));
        h.View.InsertShape("rightArrow");
        h.View.AlignObject("center");
        h.View.RotateObject(90);
        r.Execute("sheet.object.fill", RibbonColor.None);
        r.Execute("sheet.object.outline.width", 3.0);
        r.Execute("sheet.object.outline.dash", "lgDash");
        void Draw(int sheet, string name)
        {
            h.View.ShowSheet(h.Book.Sheets[sheet]);
            h.Select("L40");
            for (var until = Environment.TickCount64 + 1500; Environment.TickCount64 < until;) GridHarness.Pump();
            h.View.UpdateLayout();
            GridHarness.Save(GridHarness.Draw(h.View.Surface, 1000, 600), name);
        }
        Draw(0, "objects-changed");
        Draw(2, "shapes-changed");
        using var ms = new MemoryStream();
        h.Book.SaveTo(ms);
        File.WriteAllBytes(Path.Combine(GridHarness.Output, "objects-changed.xlsx"), ms.ToArray());
    });
}
