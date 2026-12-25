using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View;
using BetterNotepad.Word.Wpf.View.Clipboard;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Pictures, shapes, charts, equations, tables: what the mouse and the buttons of the view do with them.</summary>
public class ObjectTests
{
    internal const string Lorem = "Zespół zakończył pierwszy etap prac zgodnie z przyjętym harmonogramem i przedstawił wyniki na spotkaniu, a wnioski z przeglądu zostaną przekazane wszystkim działom najpóźniej do końca przyszłego tygodnia, razem z listą uwag i propozycją terminów.";

    /// <summary>A colored picture as PNG.</summary>
    internal static byte[] Picture(int width = 400, int height = 300, uint color = 0xFF2F6FB5, double dpi = 96)
    {
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            var c = Color.FromRgb((byte)(color >> 16), (byte)(color >> 8), (byte)color);
            dc.DrawRectangle(new LinearGradientBrush(c, Color.Multiply(c, 0.35f) with { A = 255 }, 45), null, new Rect(0, 0, width, height));
            dc.DrawEllipse(new SolidColorBrush(Color.FromArgb(140, 255, 255, 255)), null, new Point(width * 0.7, height * 0.35), height * 0.18, height * 0.18);
        }
        var b = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        var pixels = new byte[width * height * 4];
        b.CopyPixels(pixels, width * 4, 0);
        return PictureFile.Png(BitmapSource.Create(width, height, dpi, dpi, PixelFormats.Pbgra32, null, pixels, width * 4));
    }

    private static DrawingLayout Drawing(ViewHarness h) => h.Editor.GetDrawing(h.View.SelectedObject!.Value.At)!;

    private static Rect Frame(ViewHarness h)
    {
        var o = h.View.PlaceOf(h.View.SelectedObject!.Value.At)!.Value;
        return h.View.Surface.ToSurface(o.Page, o.Bounds);
    }

    private static int Steps(ViewHarness h, Action what)
    {
        var before = h.Document;
        what();
        var n = 0;
        while (h.Document != before && h.Editor.Undo()) n++;
        for (var i = 0; i < n; i++) h.Editor.Redo();
        h.Settle();
        return n;
    }

    [Fact]
    public void An_inserted_picture_is_selected_and_its_buttons_place_it_in_one_step_each() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, Lorem + Lorem, Lorem]);
        h.Editor.Select(ViewHarness.At(1, 0));
        Assert.Equal(1, Steps(h, () => h.View.InsertPictures([(Picture(), "a")])));
        Assert.NotNull(h.View.SelectedObject);
        Assert.Equal((300.0, 225.0), (Drawing(h).Width, Drawing(h).Height));
        Assert.Equal(ObjectSpot.Center, h.View.SpotOf(h.View.SelectedObject!.Value.At));
        foreach (var spot in new[] { ObjectSpot.Left, ObjectSpot.Right, ObjectSpot.Free, ObjectSpot.Behind, ObjectSpot.Inline, ObjectSpot.Center, ObjectSpot.Left, ObjectSpot.Center, ObjectSpot.Inline })
        {
            Assert.Equal(1, Steps(h, () => h.View.PlaceObject(spot)));
            Assert.NotNull(h.View.SelectedObject);
            Assert.Equal(spot, h.View.SpotOf(h.View.SelectedObject!.Value.At));
        }
        // free: where it was seen
        h.View.PlaceObject(ObjectSpot.Right);
        h.Settle();
        var seen = Frame(h);
        h.View.PlaceObject(ObjectSpot.Free);
        h.Settle();
        var now = Frame(h);
        Assert.InRange(now.X, seen.X - 1.5, seen.X + 1.5);
        Assert.InRange(now.Y, seen.Y - 1.5, seen.Y + 1.5);
    });

    [Fact]
    public void Handles_keep_the_proportions_and_text_flows_before_the_button_is_released() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, Lorem + Lorem, Lorem]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.InsertPictures([(Picture(), "a")]);
        h.View.PlaceObject(ObjectSpot.Left);
        h.Settle();
        var f = Frame(h);
        var before = h.Document;
        h.DragMouse(f.BottomRight, f.BottomRight - new Vector(120, 20), release: false);
        Assert.True(h.View.IsPreviewing);
        Assert.Same(before, h.Document);
        Assert.NotSame(before, h.View.Shown!.Document);
        h.View.Release(f.BottomRight - new Vector(120, 20));
        h.Settle();
        var l = Drawing(h);
        Assert.InRange(l.Width, 190, 225);
        Assert.InRange(l.Width / l.Height, 1.32, 1.35);
        Assert.Equal("left", l.XAlign);
        // Shift: only the height, then Escape gives up a drag
        f = Frame(h);
        h.DragMouse(new Point(f.X + f.Width / 2, f.Bottom), new Point(f.X + f.Width / 2, f.Bottom + 60), ModifierKeys.Shift);
        Assert.Equal(l.Width, Drawing(h).Width);
        Assert.True(Drawing(h).Height > l.Height + 30);
        var kept = h.Document;
        h.Settle();
        f = Frame(h);
        h.DragMouse(f.BottomRight, f.BottomRight + new Vector(80, 80), release: false);
        Assert.True(h.Key(Key.Escape));
        Assert.Same(kept, h.Document);
        Assert.Same(kept, h.View.Shown!.Document);
    });

    [Fact]
    public void A_wrapped_picture_goes_where_it_is_dragged_and_sticks_to_the_margin() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, Lorem + Lorem, Lorem, Lorem + Lorem, Lorem]);
        h.Editor.Select(ViewHarness.At(0, 0));
        h.View.InsertPictures([(Picture(200, 150), "a")]);
        h.View.PlaceObject(ObjectSpot.Left);
        h.Settle();
        var f = Frame(h);
        var body = h.View.Surface.ToSurface(0, h.View.Shown!.Pages[0].Body);
        // nearly at the right margin: the last bit goes by itself
        var by = new Vector(body.Right - f.Right - 4, 160);
        h.DragMouse(new Point(f.X + 30, f.Y + 30), new Point(f.X + 30, f.Y + 30) + by, release: false);
        Assert.NotEmpty(h.View.Guides);
        h.View.Release(new Point(f.X + 30, f.Y + 30) + by);
        h.Settle();
        var g = Frame(h);
        Assert.InRange(g.Right, body.Right - 0.7, body.Right + 0.7);
        Assert.InRange(g.Y, f.Y + 160 - 8, f.Y + 160 + 8);
        Assert.Equal("right", Drawing(h).XAlign);
        Assert.True(h.View.SelectedObject!.Value.At.Path.Top > 0);
        h.Editor.Undo();
        h.Settle();
        Assert.Equal("left", h.Editor.GetDrawing(new DocPosition(StoryId.Body, BlockPath.Of(0), 0))!.XAlign);
    });

    [Fact]
    public void A_picture_in_the_line_moves_through_the_text() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Pierwszy akapit z obrazem.", "Drugi akapit bez obrazu."]);
        h.Editor.Select(ViewHarness.At(0, 9));
        h.View.InsertPictures([(Picture(60, 30), "a")]);
        h.Settle();
        var f = Frame(h);
        var to = h.PointOf(ViewHarness.At(1, 6));
        h.DragMouse(new Point(f.X + 5, f.Y + 5), to);
        h.Settle();
        Assert.Equal("Pierwszy akapit z obrazem.", h.Text(0));
        Assert.Equal("Drugi \uFFFCakapit bez obrazu.", h.Text(1));
        Assert.Equal(ViewHarness.At(1, 6), h.View.SelectedObject!.Value.At);
    });

    [Fact]
    public void A_free_picture_stays_on_its_page_while_text_is_typed_above() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(Enumerable.Range(0, 40).Select(_ => Lorem).ToArray());
        h.Settle();
        var second = h.View.Shown!.Pages[1];
        h.Editor.Select(ViewHarness.At(second.FirstBlock + 2, 0));
        h.View.InsertPictures([(Picture(200, 150), "a")]);
        h.View.PlaceObject(ObjectSpot.Free);
        h.Settle();
        var float0 = h.View.Shown!.Pages[1].Floats.Single();
        for (var round = 0; round < 6; round++)
        {
            h.Editor.Select(ViewHarness.At(0, 5));
            h.Editor.InsertPlainText(string.Join('\n', Enumerable.Repeat(Lorem, 6)));
            h.Settle();
            var now = h.View.Shown!.Pages[1].Floats.Single();
            Assert.Equal(float0.Bounds, now.Bounds);
        }
        // the new anchor belongs to the typing step
        for (var round = 0; round < 6; round++) h.Editor.Undo();
        h.Settle();
        Assert.Equal(40, h.Document.Body.Blocks.Length);
        Assert.Equal(float0.Bounds, h.View.Shown!.Pages[1].Floats.Single().Bounds);
    });

    /// <summary>Everything a reader sees, with its place: two equal texts mean two equal pictures of the pages.</summary>
    private static string Seen(ViewHarness h) => string.Join('\n', h.View.Shown!.Pages.SelectMany((p, i) => p.Lines.Select(l => $"{i} {l.Left:0.0} {l.Top:0.0} {l}").Concat(p.Lines.SelectMany(l => l.Objects()).Select(o => $"{i} object {o.Bounds.X:0.0} {o.Bounds.Y:0.0} {o.Bounds.Width:0.0}")).Concat(p.Floats.Select(f => $"{i} float {f.Bounds.X:0.0} {f.Bounds.Y:0.0}"))));

    [Fact]
    public void What_is_shown_while_dragging_is_what_it_becomes() => ViewHarness.Run(() =>
    {
        foreach (var spot in new[] { ObjectSpot.Center, ObjectSpot.Inline, ObjectSpot.Left, ObjectSpot.Right, ObjectSpot.Free, ObjectSpot.Behind })
        {
            using var h = ViewHarness.Of([Lorem, "Krótki akapit.", Lorem + Lorem, Lorem, Lorem + Lorem + Lorem, "koniec"]);
            h.Editor.Select(ViewHarness.At(1, 5));
            h.View.InsertPictures([(Picture(220, 160), "a")]);
            h.View.PlaceObject(spot);
            h.Settle();
            var random = new Random(5);
            for (var i = 0; i < 12; i++)
            {
                var f = Frame(h);
                var from = new Point(f.X + f.Width / 2, f.Y + f.Height / 2);
                var to = new Point(random.Next(180, 900), random.Next(130, 850));
                h.DragMouse(from, to, release: false);
                h.SettlePreview();
                var shown = Seen(h);
                h.View.Release(to);
                h.Settle();
                Assert.Equal(shown, Seen(h));
                Assert.True(h.View.SelectedObject is not null, $"{spot} {i}: {h.Editor.Selection} in {string.Join(" / ", h.Document.Body.Blocks.Select(b => ((Paragraph)b).Text[..Math.Min(12, ((Paragraph)b).Text.Length)]))}");
            }
        }
    });

    [Fact]
    public void A_pasted_picture_leaves_the_text_around_it_as_it_was() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Nagłówek", Lorem, "<w:p><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/><w:spacing w:line=\"240\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>" + Lorem + "</w:t></w:r></w:p>", Lorem]);
        foreach (var (paragraph, offset) in new[] { (1, 60), (1, 0), (1, Lorem.Length), (2, 30), (3, 100), (3, Lorem.Length) })
        {
            string[] Lines() => [.. h.View.Shown!.Pages.SelectMany(p => p.Lines).Where(l => !l.Objects().Any()).Select(l => $"{l.Left:0.0} {l.Height:0.00} {l}")];
            var before = Lines();
            h.Editor.Select(ViewHarness.At(paragraph, offset));
            h.Clipboard = new DataObject();
            ((DataObject)h.Clipboard).SetData("PNG", new MemoryStream(Picture()));
            h.Key(Key.V, ModifierKeys.Control);
            h.Settle();
            Assert.Equal(before, Lines());
            Assert.Equal(ObjectSpot.Center, h.View.SpotOf(h.View.SelectedObject!.Value.At));
            h.Editor.Undo();
            Assert.False(h.Editor.IsModified);
            h.Settle();
        }
        // a small sign goes into the line
        h.Editor.Select(ViewHarness.At(1, 6));
        h.View.InsertPictures([(Picture(20, 16), "znak")]);
        Assert.Equal('\uFFFC', h.Text(1)[6]);
    });

    [Fact]
    public void A_picture_takes_its_caption_along() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "", Lorem, "drugi", Lorem]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.InsertPictures([(Picture(160, 100), "a")]);
        h.View.AddCaption("Opis");
        h.Editor.Select(new DocRange(ViewHarness.At(1, 0), ViewHarness.At(1, 1)));
        h.Settle();
        var f = Frame(h);
        h.DragMouse(new Point(f.X + 80, f.Y + 50), h.PointOf(ViewHarness.At(5, 40)) + new Vector(0, 40));
        h.Settle();
        Assert.Equal([Lorem, Lorem, "drugi", Lorem], [h.Text(0), h.Text(1), h.Text(2), h.Text(3)]);
        Assert.Equal("\uFFFC", h.Text(4));
        Assert.StartsWith("Rysunek 1", h.Text(5));
        h.Editor.Undo();
        Assert.Equal("\uFFFC", h.Text(1));
    });

    [Fact]
    public void A_dropped_picture_shows_in_the_text_before_it_is_let_go() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "tu trafi obraz", Lorem]);
        var data = new DataObject();
        data.SetData("PNG", new MemoryStream(Picture(60, 30)));
        var at = h.PointOf(ViewHarness.At(1, 3));
        Assert.Equal(DragDropEffects.Copy, h.View.DragOverAt(data, at, false));
        Assert.False(h.Editor.IsModified);
        Assert.Contains(h.View.Shown!.Pages[0].Lines, l => l.Objects().Any());
        Assert.Equal(DragDropEffects.Copy, h.View.DropAt(data, at, false));
        h.Settle();
        Assert.Equal("tu \uFFFCtrafi obraz", h.Text(1));
        Assert.NotNull(h.View.SelectedObject);
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
    });

    [Fact]
    public void Caption_size_crop_and_replace() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "", Lorem]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.InsertPictures([(Picture(), "a")]);
        var at = h.View.SelectedObject!.Value.At;
        h.Settle();
        Assert.Equal(1, Steps(h, () => h.View.SizeObject(0.5)));
        h.Editor.Select(new DocRange(at, at.At(at.Offset + 1)));
        var width = h.View.ColumnAt(h.View.PlaceOf(at)!.Value).Width;
        Assert.InRange(Drawing(h).Width, width / 2 - 0.5, width / 2 + 0.5);

        h.View.StartCrop();
        var f = Frame(h);
        h.DragMouse(new Point(f.Right, f.Y + f.Height / 2), new Point(f.Right - f.Width / 4, f.Y + f.Height / 2));
        h.Click(new Point(5, 400));
        h.Settle();
        var l = Drawing(h);
        Assert.InRange(l.Crop.Right, 0.24, 0.26);
        Assert.Equal(0, l.Crop.Left);
        Assert.InRange(l.Width, width * 0.37, width * 0.38);

        h.Clipboard = new DataObject();
        ((DataObject)h.Clipboard).SetData("PNG", new MemoryStream(Picture(100, 100, 0xFFB5502F)));
        h.Key(Key.V, ModifierKeys.Control);
        Assert.Equal(l.Width, Drawing(h).Width);
        Assert.Equal(l.Height, Drawing(h).Height);
        Assert.Equal(0, Drawing(h).Crop.Right);

        Assert.Equal(1, Steps(h, () => h.View.AddCaption()));
        Assert.StartsWith("Rysunek 1", h.Text(2));
    });

    [Fact]
    public void Shapes_boxes_and_charts_come_in_and_can_be_changed() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "koniec"]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.shape.insert", "heart");
        h.Settle();
        Assert.True(h.View.Contexts.HasFlag(WordContexts.Shape));
        Assert.Contains("prst=\"heart\"", h.View.SelectedObject!.Value.Object.Raw);
        h.View.RunCommand("word.object.fill", new Wpf.Ribbon.RibbonColor(new global::BetterNotepad.Office.Drawing.Rgba(0xFFFF8800)));
        Assert.Contains("FF8800", h.View.SelectedObject!.Value.Object.Raw);
        h.View.RunCommand("word.object.outline.width", 3.0);
        Assert.Contains("w=\"38100\"", h.View.SelectedObject!.Value.Object.Raw);
        h.View.RunCommand("word.object.flip.h");
        Assert.Contains("flipH=\"1\"", h.View.SelectedObject!.Value.Object.Raw);
        h.View.RunCommand("word.object.flip.h");
        Assert.DoesNotContain("flipH=\"1\"", h.View.SelectedObject!.Value.Object.Raw);

        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.chart.insert", "column");
        h.Settle();
        Assert.True(h.View.Contexts.HasFlag(WordContexts.Chart));
        Assert.Equal("column", h.View.Commands.State("word.chart.type.set").Value);
        h.View.RunCommand("word.chart.type.set", "pie");
        Assert.Equal("pie", h.View.Commands.State("word.chart.type.set").Value);
        h.View.RunCommand("word.chart.title", false);
        Assert.False(h.View.Commands.State("word.chart.title").Checked);
        h.Editor.Undo();
        h.Editor.Undo();
        Assert.Equal("column", h.View.Commands.State("word.chart.type.set").Value);
        h.Settle();
        _ = WordCheck(h);
    });

    /// <summary>Saves the document and reads it again.</summary>
    private static WordDocument WordCheck(ViewHarness h) => global::BetterNotepad.Word.Reading.WordReader.Read(global::BetterNotepad.Office.Package.OfficePackage.Open(global::BetterNotepad.Word.Writing.WordWriter.Save(h.Document, h.Editor.Package)));

    [Fact]
    public void A_text_box_is_edited_in_place() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "koniec"]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.textbox");
        h.Settle();
        // a new box is written in at once
        Assert.True(h.View.InBox);
        var at = h.Document.HostOf(h.Editor.Caret.Story)!.Value;
        // as many steps as in the text around
        Assert.Equal(3, Steps(h, () => h.Type("Tekst w polu")));
        var start = h.Editor.Caret.At(0);
        h.Editor.Select(new DocRange(start, start.At(5)));
        Assert.Equal(1, Steps(h, () => h.View.RunCommand("word.bold")));
        Assert.True(h.View.Commands.State("word.bold").Checked);
        Assert.Equal(0, Steps(h, () => h.Key(Key.Escape)));
        Assert.False(h.View.InBox);
        Assert.Equal(at, h.View.SelectedObject!.Value.At);
        var raw = h.Document.ParagraphAt(at).ObjectAtOffset(at.Offset)!.Raw;
        Assert.Contains("Tekst", raw);
        Assert.Contains("<w:b/>", raw);
        _ = WordCheck(h);
    });

    [Fact]
    public void Large_photos_are_stored_smaller_when_wished() => ViewHarness.Run(() =>
    {
        long Stored(bool shrink)
        {
            using var h = ViewHarness.Of([""]);
            h.View.Options = h.View.Options with { ShrinkPictures = shrink };
            h.View.InsertPictures([(Picture(4000, 3000), "a")]);
            h.Settle();
            var (w, height) = (Drawing(h).Width, Drawing(h).Height);
            Assert.InRange(w / height, 1.32, 1.35);
            Assert.InRange(w, 440, 460);
            return global::BetterNotepad.Word.Writing.WordWriter.Save(h.Document, h.Editor.Package).LongLength;
        }
        long whole = Stored(false), small = Stored(true);
        Assert.True(small < whole / 2, $"{small} of {whole}");
    });

    [Fact]
    public void Equations_are_written_in_place() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Wzór: "]);
        h.Editor.Select(ViewHarness.At(0, 6));
        h.Key(Key.OemPlus, ModifierKeys.Alt);
        Assert.NotNull(h.View.MathBox);
        h.View.RunCommand("word.equation.piece", "fraction.bar");
        h.View.MathBox!.Editor.Type("a");
        h.View.RunCommand("word.equation.done");
        Assert.Null(h.View.MathBox);
        Assert.Equal("Wzór: \uFFFC", h.Text(0));
        Assert.Contains("<m:f>", h.Document.ParagraphAt(ViewHarness.At(0, 6)).ObjectAtOffset(6)!.Raw);
        Assert.Equal(ViewHarness.At(0, 7), h.Editor.Caret);
        // a click puts the caret into it: in the denominator here
        h.Settle();
        var place = h.View.PlaceOf(ViewHarness.At(0, 6))!.Value;
        var r = h.View.Surface.ToSurface(0, place.Bounds);
        h.Click(new Point(r.X + r.Width / 2, r.Bottom - 3));
        Assert.NotNull(h.View.MathBox);
        h.View.MathBox!.Editor.Type("z");
        h.View.RunCommand("word.equation.done");
        Assert.Matches("<m:den>.*z.*</m:den>", h.Document.ParagraphAt(ViewHarness.At(0, 6)).ObjectAtOffset(6)!.Raw);
        h.Editor.Undo();
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
        // opened and left empty: as if nothing had been
        h.Key(Key.OemPlus, ModifierKeys.Alt);
        h.Key(Key.Escape);
        Assert.Equal("Wzór: ", h.Text(0));
    });

    [Fact]
    public void Tables_by_mouse() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Tabela:", "koniec"]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.table.insert", new Wpf.Ribbon.TableSize(3, 3));
        h.Settle();
        Table T() => (Table)h.Document.Body.Blocks[1];
        var box = h.View.Shown!.Pages[0].Tables[0];
        Point P(double x, double y) => h.View.Surface.ToSurface(0, new Point(x, y));
        // a border between two columns: the neighbor gives the room
        var edge = P(box.ColumnEdges[1], box.Rows[1].Top + 5);
        Assert.Equal(1, Steps(h, () => h.DragMouse(edge, edge + new Vector(40, 0))));
        Assert.InRange(T().Grid[0] - T().Grid[1], 1150, 1250);
        // the plus beside the table, between the first two rows
        box = h.View.Shown!.Pages[0].Tables[0];
        h.Click(P(box.Bounds.Left, box.Rows[0].Bottom) - new Vector(12, 0));
        Assert.Equal(4, T().Rows.Length);
        h.Settle();
        box = h.View.Shown!.Pages[0].Tables[0];
        h.Click(P(box.ColumnEdges[3], box.Bounds.Top) - new Vector(0, 12));
        Assert.Equal(4, T().Rows[0].Cells.Length);
        h.Settle();
        // rows and columns by their strips
        box = h.View.Shown!.Pages[0].Tables[0];
        h.Click(P(box.Bounds.Left, (box.Rows[2].Top + box.Rows[2].Bottom) / 2) - new Vector(12, 0));
        Assert.Equal((2, 3), h.Editor.TableAtSelection() is { } r ? (r.Cells.Top, r.Cells.Bottom) : default);
        h.Click(P((box.ColumnEdges[1] + box.ColumnEdges[2]) / 2, box.Bounds.Top) - new Vector(0, 12));
        Assert.Equal((1, 2), h.Editor.TableAtSelection() is { } c ? (c.Cells.Left, c.Cells.Right) : default);
        h.View.RunCommand("word.table.merge");
        Assert.Equal(VerticalMerge.Restart, T().Rows[0].Cells[1].Props.Merge);
        // Tab goes on from cell to cell and adds a row at the end
        h.Editor.Select(new DocPosition(StoryId.Body, BlockPath.Of(1).InCell(3, 3), 0));
        h.Key(Key.Tab);
        Assert.Equal(5, T().Rows.Length);
        // the lower border of a row
        h.Settle();
        box = h.View.Shown!.Pages[0].Tables[0];
        var low = P(box.ColumnEdges[0] + 20, box.Rows[0].Bottom);
        h.DragMouse(low, low + new Vector(0, 40));
        Assert.True(T().Rows[0].Props.Height > 700);
    });

    [Fact]
    public void Rows_sort_and_text_becomes_a_table() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["gruszka;3", "ananas;10", "banan;2", "koniec"]);
        h.Editor.Select(new DocRange(ViewHarness.At(0, 0), ViewHarness.At(2, 7)));
        h.View.RunCommand("word.table.fromtext");
        var t = h.Document.Body.Blocks.OfType<Table>().Single();
        string Cell(int r, int c) => ((Paragraph)h.Document.Body.Blocks.OfType<Table>().Single().Rows[r].Cells[c].Blocks[0]).Text;
        Assert.Equal(("gruszka", "3"), (Cell(0, 0), Cell(0, 1)));
        h.View.RunCommand("word.table.header", false);
        h.Editor.Select(new DocRange(h.Document.FirstIn(StoryId.Body, BlockPath.Of(h.Document.Body.Blocks.IndexOf(h.Document.Body.Blocks.OfType<Table>().Single())).CellOf(0, 1)), h.Document.FirstIn(StoryId.Body, BlockPath.Of(h.Document.Body.Blocks.IndexOf(h.Document.Body.Blocks.OfType<Table>().Single())).CellOf(2, 1))));
        h.View.RunCommand("word.sort");
        Assert.Equal(["2", "3", "10"], [Cell(0, 1), Cell(1, 1), Cell(2, 1)]);
        Assert.Equal("banan", Cell(0, 0));
    });
}
