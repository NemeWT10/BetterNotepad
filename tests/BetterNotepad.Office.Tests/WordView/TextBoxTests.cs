using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View;
using static BetterNotepad.Office.Tests.WordViews.BoxSamples;
using PageView = BetterNotepad.Word.Wpf.View.WordView;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Writing in text boxes and shapes: getting in and out, everything the ribbon does there, one history with the text around, and what is saved.</summary>
public class TextBoxTests
{
    private static BoxArea Box(ViewHarness h, string text, int page = -1) =>
        h.View.Shown!.Pages.Where(p => page < 0 || p.Index == page).SelectMany(static p => p.Boxes).First(b => TextOf(h, b.Story).Contains(text, StringComparison.Ordinal));

    private static string TextOf(ViewHarness h, StoryId story) => string.Join('\n', h.Document.Paragraphs(story).Select(static p => p.Paragraph.Text));

    private static int PageOf(ViewHarness h, BoxArea b) => h.View.Shown!.Pages.First(p => p.Boxes.Contains(b)).Index;

    /// <summary>A place inside of the shape (0…1 from its left top corner) on the surface.</summary>
    private static Point In(ViewHarness h, BoxArea b, double x, double y) => h.View.Surface.ToSurface(PageOf(h, b), b.Shape.Transform(new Point(b.Room.X + b.Room.Width * x, b.Room.Y + b.Room.Height * y)));

    /// <summary>The caret goes behind the text of a box.</summary>
    private static StoryId Enter(ViewHarness h, string text)
    {
        var story = Box(h, text).Story;
        h.Editor.Select(h.Document.End(story));
        h.Settle();
        return story;
    }

    private static string Saved(ViewHarness h, string part = "word/document.xml")
    {
        using var p = OfficePackage.Open(WordWriter.Save(h.Document, h.Editor.Package));
        return p.ReadText(part);
    }

    /// <summary>What is saved, read again. BN_KEEP names a folder for the files, to open them with Word.</summary>
    private static WordDocument Reopened(ViewHarness h, [System.Runtime.CompilerServices.CallerMemberName] string name = "")
    {
        var bytes = WordWriter.Save(h.Document, h.Editor.Package);
        if (Environment.GetEnvironmentVariable("BN_KEEP") is { Length: > 0 } folder) File.WriteAllBytes(Path.Combine(folder, "view-" + name + ".docx"), bytes);
        return WordReader.Read(OfficePackage.Open(bytes));
    }

    private static string[] BoxTexts(WordDocument d) => [.. d.AllStories().Where(static s => s.Id.Kind == StoryKind.TextBox).Select(s => string.Join('\n', BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(static p => p.Paragraph.Text)))];

    // ───────────── in and out ─────────────

    [Fact]
    public void A_click_into_the_text_writes_and_a_click_on_the_edge_selects() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(200, 80, P("Tekst w polu")), 200, 80)), P("koniec")]);
        var b = Box(h, "Tekst w polu");
        // on a letter
        h.Click(h.PointOf(h.Document.Start(b.Story).At(5)));
        Assert.True(h.View.InBox);
        Assert.Null(h.View.SelectedObject);
        Assert.Equal(5, h.Editor.Caret.Offset);
        Assert.Equal(b.Story, h.Editor.Caret.Story);
        h.Type("X");
        Assert.Equal("TekstX w polu", TextOf(h, b.Story));
        h.Settle();
        b = Box(h, "TekstX w polu");
        // the empty room below the text belongs to the text too
        h.Click(In(h, b, 0.8, 0.8));
        Assert.Equal(13, h.Editor.Caret.Offset);

        // the edge is the box
        h.Click(In(h, b, 0.3, 0.005));
        Assert.False(h.View.InBox);
        Assert.Equal(b.Host, h.View.SelectedObject!.Value.At);
        // a double click there goes in
        h.Click(In(h, b, 0.3, 0.005), clicks: 2);
        Assert.True(h.View.InBox);
        // and one into the text of the page goes out
        h.Click(h.PointOf(ViewHarness.At(2, 2)));
        Assert.Equal(ViewHarness.At(2, 2), h.Editor.Caret);
    });

    [Fact]
    public void Keys_lead_into_the_box_and_out_of_it() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(150, 60, P("Pierwsze")), 150, 60, 0)), Host(Float(Shape(150, 60, P("Drugie")), 150, 60, 200))]);
        Box(h, "Drugie");
        var story = Enter(h, "Pierwsze");
        Assert.True(h.Key(Key.Escape));
        Assert.Equal(ViewHarness.At(1, 0), h.View.SelectedObject!.Value.At);
        // Tab goes from box to box, around the end, and back
        h.Key(Key.Tab);
        Assert.Equal(ViewHarness.At(2, 0), h.View.SelectedObject!.Value.At);
        h.Key(Key.Tab);
        Assert.Equal(ViewHarness.At(1, 0), h.View.SelectedObject!.Value.At);
        h.Key(Key.Tab, ModifierKeys.Shift);
        Assert.Equal(ViewHarness.At(2, 0), h.View.SelectedObject!.Value.At);
        h.Key(Key.Tab);
        foreach (var key in new[] { Key.Enter, Key.F2 })
        {
            Assert.True(h.Key(key));
            Assert.Equal(h.Document.End(story), h.Editor.Caret);
            h.Key(Key.Escape);
        }
        Assert.Equal("Pierwsze", TextOf(h, story));
        // inside, Tab and Enter are text
        h.Key(Key.Enter);
        h.Key(Key.Tab);
        h.Key(Key.Enter);
        Assert.Equal("Pierwsze\t\n", TextOf(h, story));
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        Assert.Null(h.View.SelectedObject);
        Assert.Equal(StoryId.Body, h.Editor.Caret.Story);
    });

    [Fact]
    public void Typing_with_a_shape_selected_writes_into_it() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), "<w:p/>"]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.shape.insert", "ellipse");
        h.Settle();
        var at = h.View.SelectedObject!.Value.At;
        Assert.DoesNotContain("txbxContent", h.View.SelectedObject!.Value.Object.Raw);
        // only looked into: nothing changes
        var before = h.Document;
        h.Key(Key.F2);
        h.Key(Key.Escape);
        Assert.Same(before, h.Document);
        h.Type("Elipsa");
        Assert.True(h.View.InBox);
        Assert.Equal("Elipsa", TextOf(h, h.Editor.Caret.Story));
        // text in a shape is centered, as Word begins it
        Assert.Equal(ParaAlign.Center, h.Document.Styles.Resolve(h.Document.ParagraphAt(h.Editor.Caret).Props).Align);
        var raw = h.Document.ParagraphAt(at).ObjectAtOffset(at.Offset)!.Raw;
        Assert.Matches("<wps:txbx><w:txbxContent><w:p>.*Elipsa.*</w:txbxContent></wps:txbx><wps:bodyPr", raw);
        Assert.Equal(["Elipsa"], BoxTexts(Reopened(h)));
        // the text begins where the shape shows it: in the middle
        h.Settle();
        var b = Box(h, "Elipsa");
        var line = b.Text.Lines[0];
        Assert.InRange(line.Bounds.X + line.Bounds.Width / 2, b.Shape.OffsetX + b.Room.X + b.Room.Width / 2 - 1, b.Shape.OffsetX + b.Room.X + b.Room.Width / 2 + 1);

        // a line has no text: typing goes on behind it
        h.Editor.Select(ViewHarness.At(0, 5));
        h.View.RunCommand("word.shape.insert", "line");
        h.Type("a");
        Assert.False(h.View.InBox);
    });

    [Fact]
    public void A_selection_stays_in_the_box_it_began_in() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(200, 80, P("Pierwszy wiersz") + P("Drugi wiersz")), 200, 80)), P("koniec")]);
        var story = Box(h, "Pierwszy").Story;
        var first = h.Document.Start(story);
        h.DragMouse(h.PointOf(first.At(3)), h.PointOf(ViewHarness.At(2, 3)));
        Assert.Equal((story, story), (h.Editor.Selection.Anchor.Story, h.Editor.Selection.Focus.Story));
        Assert.Equal(first.At(3), h.Editor.Selection.Start);
        Assert.Equal(1, h.Editor.Selection.End.Path.Last);
        // double click: the word; Ctrl+A: all of the box
        h.Click(h.PointOf(first.At(2)), clicks: 2);
        Assert.Equal((0, 8), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
        h.View.RunCommand("word.select.all");
        Assert.Equal(new DocRange(h.Document.Start(story), h.Document.End(story)), h.Editor.Selection);
        // from the page a selection goes past the box
        h.DragMouse(h.PointOf(ViewHarness.At(0, 1)), h.PointOf(ViewHarness.At(2, 3)));
        Assert.Equal(new DocRange(ViewHarness.At(0, 1), ViewHarness.At(2, 3)), h.Editor.Selection);
    });

    [Fact]
    public void Arrow_keys_move_inside_of_the_box() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(110, 90, P("Kilka wierszy tekstu w wąskim polu")), 110, 90))]);
        var story = Box(h, "Kilka").Story;
        h.Editor.Select(h.Document.Start(story));
        h.Key(Key.Up);
        Assert.Equal(h.Document.Start(story), h.Editor.Caret);
        h.Key(Key.Down);
        var second = h.Editor.Caret.Offset;
        Assert.InRange(second, 5, 24);
        h.Key(Key.End);
        Assert.True(h.Editor.Caret.Offset > second);
        h.Key(Key.PageDown);
        Assert.Equal(h.Document.End(story), h.Editor.Caret);
        h.Key(Key.Down);
        h.Key(Key.Right);
        Assert.Equal(h.Document.End(story), h.Editor.Caret);
    });

    // ───────────── kinds of boxes ─────────────

    [Theory]
    [InlineData("Pole pierwsze"), InlineData("Obrócone pole"), InlineData("Pionowy tekst"), InlineData("Lewe w grupie"), InlineData("Prawe w grupie"), InlineData("Stare pole"), InlineData("Pole w komórce")]
    public void Every_kind_of_box_is_written_in_with_one_click(string text) => ViewHarness.Run(() =>
    {
        foreach (var zoom in new[] { 1.0, 1.7 })
        {
            using var h = ViewHarness.Of(All, height: 1700);
            h.View.Zoom = zoom;
            h.Settle();
            var b = Box(h, text);
            h.View.ScrollTo(b.Host);
            var line = b.Text.Lines[0];
            var map = line.Paragraph.Map ?? System.Windows.Media.Matrix.Identity;
            for (var i = 1; i < text.Length; i += 4)
            {
                h.Click(h.View.Surface.ToSurface(PageOf(h, b), map.Transform(new Point(line.XOf(i) + 0.3, line.Top + line.Height / 2))));
                Assert.Equal((b.Story, i), (h.Editor.Caret.Story, h.Editor.Caret.Offset));
            }
            h.Type("Ω");
            h.Settle();
            Assert.Contains("Ω", TextOf(h, b.Story));
            Assert.Equal(1, BoxTexts(Reopened(h)).Count(static t => t.Contains('Ω')));
            Assert.Equal(BoxTexts(h.Document), BoxTexts(Reopened(h)));
            h.Editor.Undo();
            Assert.False(h.Editor.IsModified);
        }
    });

    [Fact]
    public void The_caret_and_the_selection_are_turned_with_the_text() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(160, 50, P("Obrócone pole tekstowe"), rotation: 30), 160, 50)), Host(Float(Shape(60, 120, P("Pionowy tekst"), body: "vert=\"vert270\""), 60, 120, 250))]);
        var turned = Box(h, "Obrócone").Text.Lines[0].Paragraph.Map!.Value;
        Assert.Equal(30, Math.Atan2(turned.M12, turned.M11) * 180 / Math.PI, 3);
        var up = h.View.Shown!.CaretAt(h.Document.Start(Box(h, "Pionowy").Story))!.Value.OnPage;
        Assert.True(up.Width > 5 && up.Height < 1, $"a caret in vertical text lies: {up}");
        h.View.ShowsCaretAlways = true;
        Enter(h, "Obrócone");
        h.Save("textbox-turned");
        h.View.RunCommand("word.select.all");
        h.Save("textbox-turned-selected");
    });

    [Fact]
    public void Ornamental_text_is_written_in_as_it_stands() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(300, 90, P("Ozdobny napis"), "<a:prstTxWarp prst=\"textPlain\"><a:avLst/></a:prstTxWarp><a:noAutofit/>"), 300, 90))]);
        var b = Box(h, "Ozdobny");
        var line = b.Text.Lines[0];
        var map = line.Paragraph.Map!.Value;
        Assert.True(map.M11 > 2 && map.M22 > 2, $"the letters fill the shape: {map}");
        h.Click(h.View.Surface.ToSurface(0, map.Transform(new Point(line.XOf(8) + 0.2, line.Top + line.Height / 2))));
        Assert.Equal((b.Story, 8), (h.Editor.Caret.Story, h.Editor.Caret.Offset));
        h.View.ShowsCaretAlways = true;
        h.Type("Ω");
        h.Settle();
        Assert.Equal("Ozdobny Ωnapis", TextOf(h, b.Story));
        h.Save("textbox-wordart");
    });

    [Fact]
    public void A_box_in_a_header_is_written_in_while_the_header_is_open() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("strona pierwsza"), "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", P("strona druga")]);
        h.View.OpenHeader(0, false);
        h.Type("nagłówek");
        h.View.RunCommand("word.textbox");
        h.Type("w nagłówku");
        h.Settle();
        Assert.True(h.View.InBox);
        Assert.True(h.View.Contexts.HasFlag(WordContexts.HeaderFooter) && h.View.Contexts.HasFlag(WordContexts.Shape));
        var story = h.Editor.Caret.Story;
        Assert.Equal(StoryKind.Header, h.Document.Outside(story).Kind);
        // it shows on both pages
        Assert.All(h.View.Shown!.Pages, p => Assert.Contains(p.Boxes, b => b.Story == story));
        Assert.Contains("w nagłówku", Saved(h, "word/" + h.Editor.Package.RelsOf("word/document.xml").First(static r => r.Kind == "header").Target.Split('/')[^1]));
        h.View.LeaveHeader();
        Assert.Equal(StoryId.Body, h.Editor.Caret.Story);
        // while the text is edited a box of the header cannot be clicked into
        h.Click(In(h, Box(h, "w nagłówku", 1), 0.3, 0.3));
        Assert.False(h.View.InBox);
        // a double click opens the header first; from there one click is enough
        h.View.OpenHeader(1, false);
        h.Click(In(h, Box(h, "w nagłówku", 1), 0.3, 0.3));
        Assert.True(h.View.InBox);
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        Assert.Equal(StoryKind.Header, h.Editor.Caret.Story.Kind);
        h.Key(Key.Escape);
        Assert.Equal(StoryId.Body, h.Editor.Caret.Story);
    });

    [Fact]
    public void Text_of_linked_boxes_goes_on_in_the_next_one() => ViewHarness.Run(() =>
    {
        const string words = "Ten tekst jest dłuższy niż pierwsze pole i dlatego przechodzi do drugiego pola tekstowego, które jest z nim połączone.";
        using var h = ViewHarness.Of([Host(Float(Shape(150, 40, null, text: $"<wps:txbx id=\"3\"><w:txbxContent>{P(words)}</w:txbxContent></wps:txbx>"), 150, 40)), Host(Float(Shape(200, 60, null, text: "<wps:linkedTxbx id=\"3\" seq=\"1\"/>"), 200, 60))]);
        var parts = h.View.Shown!.Pages[0].Boxes.Where(b => b.Text.Lines.Count > 0).ToList();
        Assert.Equal(2, parts.Count);
        Assert.Equal(parts[0].Story, parts[1].Story);
        var cut = parts[0].Text.Lines[^1].End;
        Assert.Equal(cut, parts[1].Text.Lines[0].Start);
        Assert.Equal(words.Length, parts[1].Text.Lines[^1].End);
        // a click into the second one writes at that place of the text
        h.Click(In(h, parts[1], 0.4, 0.25));
        Assert.True(h.Editor.Caret.Offset > cut);
        var at = h.Editor.Caret.Offset;
        h.Type("Ω");
        Assert.Equal(words.Insert(at, "Ω"), TextOf(h, parts[0].Story));
        // up leads into the first one
        h.Editor.Select(h.Document.Start(parts[0].Story).At(cut + 2));
        h.Settle();
        h.Key(Key.Up);
        Assert.True(h.Editor.Caret.Offset < cut);
        var xml = Saved(h);
        Assert.Contains("<wps:txbx id=\"3\">", xml);
        Assert.Contains("<wps:linkedTxbx id=\"3\" seq=\"1\"/>", xml);
    });

    // ───────────── size ─────────────

    [Fact]
    public void A_box_grows_with_its_text_and_the_text_around_makes_room() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(150, 25, P("Krótki"), "<a:spAutoFit/>"), 150, 25, 0, 0, fallback: Vml(150, 25, P("Krótki")))), P(Filler), P(Filler)]);
        FloatBox Now() => h.View.Shown!.Pages[0].Floats[0];
        double low = Now().Bounds.Height, left = h.View.Shown!.CaretAt(ViewHarness.At(1, 0))!.Value.Bounds.X;
        Enter(h, "Krótki");
        h.Type(" tekst, który robi się coraz dłuższy i potrzebuje coraz więcej wierszy, aż pole jest kilka razy wyższe niż na początku, a akapity obok muszą się przesunąć w dół strony, bo inaczej by się na nie nasunęło i niczego nie dałoby się przeczytać");
        h.Settle();
        var high = Now().Bounds.Height;
        Assert.True(high > low * 4, $"{low} → {high}");
        Assert.True(h.View.Shown!.CaretAt(ViewHarness.At(1, 0))!.Value.Bounds.X > left + 150, "the next paragraph stands beside the box now");
        // the file says the same, for old programs too
        var raw = h.Document.ParagraphAt(ViewHarness.At(0, 0)).ObjectAtOffset(0)!.Raw;
        Assert.Equal(high, h.Editor.GetDrawing(ViewHarness.At(0, 0))!.Height, 1);
        Assert.Equal(high, double.Parse(Regex.Match(raw, "height:([\\d.]+)pt").Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture), 1);
        Assert.True(h.View.InBox);
        // that is no step of its own
        while (h.Editor.Undo()) { }
        h.Settle();
        Assert.False(h.Editor.IsModified);
        Assert.Equal(low, Now().Bounds.Height, 1);
        while (h.Editor.Redo()) { }
        h.Settle();
        Assert.Equal(high, Now().Bounds.Height, 1);
    });

    [Fact]
    public void A_new_text_box_grows_until_it_is_given_a_height() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), P(Filler)]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.View.RunCommand("word.textbox");
        h.Type(Filler);
        h.Settle();
        var at = h.Document.HostOf(h.Editor.Caret.Story)!.Value;
        var high = h.View.Shown!.Pages[0].Floats[0].Bounds.Height;
        Assert.True(high > 80, $"{high}");
        h.View.RunCommand("word.object.lock", false);
        h.View.RunCommand("word.object.width", 300.0);
        h.Settle();
        Assert.True(h.Editor.GetTextOptions(at)!.Fits);
        Assert.True(h.View.Shown!.Pages[0].Floats[0].Bounds.Height < high - 10, "wider means lower");
        // the lower handle
        h.Key(Key.Escape);
        h.Settle();
        var f = h.View.Surface.ToSurface(0, h.View.Shown!.Pages[0].Floats[0].Bounds);
        var handle = new Point(f.X + f.Width / 2, f.Bottom);
        h.DragMouse(handle, handle + new Vector(0, 100));
        h.Settle();
        Assert.False(h.Editor.GetTextOptions(at)!.Fits);
        Assert.InRange(h.View.Shown!.Pages[0].Floats[0].Bounds.Height, f.Height * 0.75 + 65, f.Height * 0.75 + 85);
    });

    [Fact]
    public void A_double_click_anywhere_in_a_shape_goes_in() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(150, 80, null, preset: "ellipse", box: false), 150, 80)), P(Filler), Host(Float(Group(300, 70, Shape(130, 60, P("Lewe")), Shape(130, 60, P("Prawe"), x: 160)), 300, 70))]);
        var ellipse = h.View.Shown!.Pages[0].Boxes[0];
        h.Click(In(h, ellipse, 0.2, 0.3));
        Assert.NotNull(h.View.SelectedObject);
        h.Click(In(h, ellipse, 0.2, 0.3), clicks: 2);
        Assert.Equal(ellipse.Story, h.Editor.Caret.Story);
        // in a group the shape under the pointer
        h.Click(In(h, Box(h, "Prawe"), 0.5, 0.01), clicks: 2);
        Assert.Equal(Box(h, "Prawe").Story, h.Editor.Caret.Story);
    });

    [Fact]
    public void Boxes_nobody_wrote_in_keep_the_size_the_file_gives() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(150, 25, P(Filler), "<a:spAutoFit/>"), 150, 25)), P("dalej")]);
        Assert.True(h.View.Shown!.Pages[0].Floats[0].Bounds.Height > 60, "it is shown in the size it needs");
        h.Editor.Select(ViewHarness.At(1, 5));
        h.Type("!");
        h.Settle();
        Assert.Equal(25, h.Editor.GetDrawing(ViewHarness.At(0, 0))!.Height, 1);
        Assert.False(h.View.Shown!.Pages[0].Paragraphs[0].Paragraph.Source == default);
    });

    [Fact]
    public void Text_that_does_not_fit_a_fixed_box_is_cut_and_the_caret_with_it() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(150, 40, P("Krótki")), 150, 40)), P("dalej")]);
        Enter(h, "Krótki");
        h.View.ShowsCaretAlways = true;
        h.Type(" ");
        h.Settle();
        Assert.True(h.View.Surface.Caret.Opacity > 0);
        h.Type(Filler);
        h.Settle();
        Assert.Equal(40, h.View.Shown!.Pages[0].Floats[0].Bounds.Height, 1);
        Assert.Equal(0, h.View.Surface.Caret.Opacity);
        h.Save("textbox-cut");
    });

    // ───────────── the ribbon inside ─────────────

    [Fact]
    public void The_ribbon_works_on_the_text_of_the_box_and_shows_its_state() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(260, 200, P("Tekst w polu")), 260, 200)), P("koniec")]);
        var story = Enter(h, "Tekst w polu");
        var c = h.View.Commands;
        Assert.True(h.View.Contexts.HasFlag(WordContexts.Shape));
        h.View.RunCommand("word.select.all");
        h.View.RunCommand("word.bold");
        h.View.RunCommand("word.font.size", 20.0);
        h.View.RunCommand("word.font.color", new Wpf.Ribbon.RibbonColor(new global::BetterNotepad.Office.Drawing.Rgba(0xFF336699)));
        h.View.RunCommand("word.align.center");
        Assert.True(c.State("word.bold").Checked);
        Assert.True(c.State("word.align.center").Checked);
        Assert.Equal(20.0, c.State("word.font.size").Value);
        h.View.RunCommand("word.style.heading", "1");
        Assert.Equal(h.Document.Styles.ByName("heading 1")!.Id, c.State("word.style").Value);
        h.Editor.Select(h.Document.End(story));
        h.Key(Key.Enter);
        h.View.RunCommand("word.style.normal");
        h.View.RunCommand("word.numbering");
        h.Type("punkt");
        h.Settle();
        Assert.Equal("1.", h.View.Shown!.Find(h.Editor.Caret)!.Value.Line.Paragraph.Label);
        h.View.RunCommand("word.numbering");

        // a table as wide as the box, a picture in the line, a link, an equation, a symbol
        h.View.RunCommand("word.table.insert", new Wpf.Ribbon.TableSize(2, 2));
        h.Settle();
        Assert.True(h.Editor.Caret.Path.InTable);
        var table = h.View.Shown!.Pages[0].AllTables.Single();
        Assert.InRange(table.Bounds.Width, 200, 250);
        Assert.True(h.View.Contexts.HasFlag(WordContexts.Table));
        h.Type("a");
        h.Key(Key.Tab);
        h.Type("b");
        h.View.RunCommand("word.table.row.below");
        Assert.Equal(3, h.Document.Get(story)!.Blocks.OfType<Table>().Single().Rows.Length);
        h.Editor.Select(h.Document.End(story));
        Assert.True(h.View.InsertPictures([(ObjectTests.Picture(1200, 600), "obraz")]));
        h.Settle();
        var picture = h.View.SelectedObject!.Value;
        Assert.Equal(story, picture.At.Story);
        Assert.InRange(h.Editor.GetDrawing(picture.At)!.Width, 200, 246);
        Assert.Equal(WrapKind.Inline, h.Editor.GetDrawing(picture.At)!.Wrap);
        Assert.False(c.State("word.object.wrap.set").Enabled);
        h.Editor.Select(h.Document.End(story));
        h.Editor.SetLink("https://example.com", text: "adres");
        h.View.RunCommand("word.equation.insert", 0);
        h.View.RunCommand("word.symbol.insert", "§");
        h.Settle();
        Assert.Contains("adres", TextOf(h, story));
        Assert.EndsWith("§", TextOf(h, story));
        _ = h.Save("textbox-everything");

        // what cannot stand in a box is off, and does nothing when it is run all the same
        var now = h.Document;
        foreach (var id in new[] { "word.page.break", "word.page.blank", "word.break.page", "word.break.column", "word.break.section.next", "word.footnote", "word.endnote", "word.toc.insert", "word.tof", "word.comment.new", "word.chart.insert", "word.columns.set" })
        {
            Assert.False(c.State(id).Enabled, id);
            h.View.RunCommand(id, id == "word.columns.set" ? "2" : id == "word.chart.insert" ? "column" : id == "word.toc.insert" ? "auto1" : null);
            Assert.True(ReferenceEquals(now, h.Document), id);
        }
        h.Key(Key.Enter, ModifierKeys.Control);
        Assert.Same(now, h.Document);
        h.Editor.Select(ViewHarness.At(0, 2));
        Assert.True(c.State("word.page.break").Enabled);

        // all of it is in the file, and undo takes every step back
        Assert.Equal(BoxTexts(h.Document), BoxTexts(Reopened(h)));
        while (h.Editor.Undo()) { }
        Assert.False(h.Editor.IsModified);
        Assert.Equal("Tekst w polu", TextOf(h, story));
    });

    [Fact]
    public void Another_box_or_shape_goes_beside_the_one_that_is_written_in() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(200, 60, P("Pierwsze")), 200, 60)), P("koniec")]);
        Enter(h, "Pierwsze");
        h.View.RunCommand("word.textbox");
        h.Type("Drugie");
        h.Settle();
        Assert.Equal(["Drugie", "Pierwsze"], BoxTexts(h.Document).Order());
        Assert.All(h.Document.AllStories().Where(static s => s.Id.Kind == StoryKind.TextBox), s => Assert.Equal(StoryId.Body, h.Document.HostOf(s.Id)!.Value.Story));
        // copied together with its box a text pasted into a box leaves the box behind
        h.Editor.Select(new DocRange(ViewHarness.At(0, 0), ViewHarness.At(2, 3)));
        h.View.RunCommand("word.copy");
        Enter(h, "Drugie");
        h.View.RunCommand("word.paste");
        Assert.Equal(2, BoxTexts(h.Document).Length);
        Assert.Contains(BoxTexts(h.Document), static t => t.StartsWith("Drugiewstęp", StringComparison.Ordinal));
        _ = Reopened(h);
    });

    [Fact]
    public void The_format_painter_goes_in_and_out() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>gruby</w:t></w:r></w:p>", Host(Float(Shape(200, 60, P("cienki")), 200, 60))]);
        h.Editor.Select(ViewHarness.At(0, 2));
        h.View.RunCommand("word.painter");
        h.Click(h.PointOf(h.Document.Start(Box(h, "cienki").Story).At(2)));
        Assert.True(h.Document.ParagraphAt(h.Document.Start(Box(h, "cienki").Story)).PropsAt(0).Bold);
    });

    [Fact]
    public void How_text_stands_in_the_box_can_be_chosen() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(160, 100, P("Tekst")), 160, 100, fallback: Vml(160, 100, P("Tekst")))), Host(Run(Vml(150, 80, P("Stare"))))]);
        foreach (var name in new[] { "Tekst", "Stare" })
        {
            var story = Enter(h, name);
            var host = h.Document.HostOf(story)!.Value;
            var c = h.View.Commands;
            BoxTextOptions Now() => h.Editor.GetTextOptions(host)!;
            Assert.Equal("t", c.State("word.object.text.align.set").Value);
            var top = Box(h, name).Text.Lines[0].Top;
            h.View.RunCommand("word.object.text.align.set", "b");
            h.Settle();
            Assert.True(Box(h, name).Text.Lines[0].Top > top + 40, "the text went down");
            Assert.True(h.View.InBox, "the caret stays in the text");
            Assert.Equal("b", c.State("word.object.text.align.set").Value);
            h.View.RunCommand("word.object.text.margins");
            h.View.LastForm!.Done(new Dictionary<string, object> { ["left"] = 20.0, ["right"] = 10.0, ["top"] = 5.0, ["bottom"] = 6.0 });
            Assert.Equal((20.0, 10.0, 5.0, 6.0), (Now().Left, Now().Right, Now().Top, Now().Bottom));
            h.Settle();
            h.View.RunCommand("word.object.text.fit");
            h.Settle();
            Assert.True(c.State("word.object.text.fit").Checked);
            Assert.True(h.View.Shown!.Pages[0].Floats.First(f => f.Anchor == host).Bounds.Height < 60, "the box shrank to its text");
            h.View.RunCommand("word.object.text.fit");
            h.View.RunCommand("word.object.text.direction.set", "vert270");
            h.Settle();
            Assert.NotNull(Box(h, name).Text.Lines[0].Paragraph.Map);
            Assert.Equal("vert270", c.State("word.object.text.direction.set").Value);
            Assert.Equal(name, TextOf(h, story));
            Assert.Equal(Now(), new DocumentEditor(Reopened(h), h.Editor.Package).GetTextOptions(host));
        }
        while (h.Editor.Undo()) { }
        Assert.False(h.Editor.IsModified);
    });

    [Fact]
    public void The_box_can_be_changed_while_its_text_is_written() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(160, 60, P("Tekst")), 160, 60))]);
        var story = Enter(h, "Tekst");
        var caret = h.Editor.Caret;
        h.View.RunCommand("word.object.fill", new Wpf.Ribbon.RibbonColor(new global::BetterNotepad.Office.Drawing.Rgba(0xFF00FF00)));
        h.View.RunCommand("word.object.width", 220.0);
        h.View.RunCommand("word.object.wrap.set", "infront");
        h.View.RunCommand("word.object.rotate.right");
        Assert.Equal(caret, h.Editor.Caret);
        h.Type("!");
        h.Settle();
        var at = h.Document.HostOf(story)!.Value;
        var raw = h.Document.ParagraphAt(at).ObjectAtOffset(at.Offset)!.Raw;
        Assert.Contains("00FF00", raw);
        Assert.Contains("Tekst!", raw);
        Assert.Equal((220.0, 90.0, WrapKind.InFront), (h.Editor.GetDrawing(at)!.Width, h.Editor.GetDrawing(at)!.Rotation, h.Editor.GetDrawing(at)!.Wrap));
        // dragged by its edge it moves and is selected
        h.View.RunCommand("word.object.rotate.left");
        h.Settle();
        var b = Box(h, "Tekst!");
        double x = h.View.Shown!.Pages[0].Floats[0].Bounds.X;
        h.DragMouse(In(h, b, 0.5, 0.01), In(h, b, 0.5, 0.01) + new Vector(60, 40));
        h.Settle();
        Assert.False(h.View.InBox);
        Assert.InRange(h.View.Shown!.Pages[0].Floats[0].Bounds.X, x + 30, x + 60);
        Assert.Equal("Tekst!", TextOf(h, story));
    });

    // ───────────── one history, nothing lost ─────────────

    [Fact]
    public void Undo_goes_step_by_step_through_text_and_boxes() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("wstęp"), Host(Float(Shape(200, 60, P("Pole")), 200, 60))]);
        h.Editor.Select(ViewHarness.At(0, 5));
        h.Type("1");
        var story = Enter(h, "Pole");
        h.Type("2");
        h.View.RunCommand("word.select.all");
        h.View.RunCommand("word.italic");
        h.Editor.Select(ViewHarness.At(0, 6));
        h.Type("3");
        h.Settle();
        string State() => h.Text(0) + "|" + TextOf(h, story) + "|" + (h.Document.ParagraphAt(h.Document.Start(story)).PropsAt(0).Italic == true);
        Assert.Equal("wstęp13|Pole2|True", State());
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("wstęp1|Pole2|True", State());
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("wstęp1|Pole2|False", State());
        Assert.Equal(story, h.Editor.Selection.Story);
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("wstęp1|Pole|False", State());
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("wstęp|Pole|False", State());
        for (var i = 0; i < 4; i++) h.Key(Key.Y, ModifierKeys.Control);
        Assert.Equal("wstęp13|Pole2|True", State());
        // a box that goes takes the caret out, and comes back with its text
        h.Editor.Select(new DocRange(ViewHarness.At(1, 0), ViewHarness.At(1, 1)));
        h.Key(Key.Delete);
        Assert.Empty(BoxTexts(h.Document));
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("wstęp13|Pole2|True", State());
    });

    [Fact]
    public void Everything_typed_is_in_the_document_at_once() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(All);
        Enter(h, "Lewe w grupie");
        h.Type("Ω");
        // no leaving, no waiting: what is saved now (a backup, a crash) has it
        Assert.Contains(BoxTexts(Reopened(h)), static t => t == "Lewe w grupieΩ");
        h.View.ReleaseHeavyContent();
        Assert.True(h.View.InBox);
        h.Editor.MarkSaved();
        Assert.False(h.Editor.IsModified);
        h.Type("!");
        Assert.True(h.Editor.IsModified);
    });

    [Fact]
    public void Saving_changes_only_the_text_of_the_box() => ViewHarness.Run(() =>
    {
        foreach (var name in new[] { "Pole pierwsze", "Obrócone pole", "Prawe w grupie", "Stare pole", "Pole w komórce" })
        {
            using var h = ViewHarness.Of(All);
            var before = h.Editor.Package.ReadText("word/document.xml");
            Enter(h, name);
            h.Type("Ω");
            var after = Saved(h);
            // the declarations in the root may have become more
            string Body(string xml) => Regex.Replace(xml[xml.IndexOf("<w:body>", StringComparison.Ordinal)..], name != "Pole pierwsze" ? "$^" : "(?<=cx=\"2032000\" )cy=\"\\d+\"|height:[\\d.]+pt", "");
            // the paragraph that was written in is made anew, in both copies of it; everything else stays letter for letter (but for the
            // height of the box that follows its text)
            var paragraph = $"<w:p><w:r><w:t xml:space=\"preserve\">{name}</w:t></w:r></w:p>";
            var made = Regex.Match(after, $"<w:p><w:r><w:t[^>]*>{name}Ω</w:t></w:r></w:p>").Value;
            Assert.NotEmpty(made);
            Assert.Equal(Body(before).Replace(paragraph, made, StringComparison.Ordinal), Body(after));
        }
    });

    [Fact]
    public void Two_halves_of_a_split_tab_show_the_same_caret_in_the_box() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(150, 25, P("Pole"), "<a:spAutoFit/>"), 150, 25)), P("dalej")]);
        using var other = new PageView(h.Editor, new WordViewServices { Labels = WordViewLabels.InPolish });
        other.Measure(new Size(700, 700));
        other.Arrange(new Rect(0, 0, 700, 700));
        Enter(h, "Pole");
        h.Type(" ze sporą ilością tekstu, żeby urosło do kilku wierszy");
        h.Settle();
        var done = other.WhenLaidOut();
        while (!done.IsCompleted) ViewHarness.Pump();
        h.Settle();
        Assert.True(other.InBox);
        Assert.Same(h.Document, other.Shown!.Document);
        Assert.Equal(h.View.Shown!.Pages[0].Floats[0].Bounds, other.Shown.Pages[0].Floats[0].Bounds);
        other.HandleKey(Key.Escape, ModifierKeys.None);
        Assert.NotNull(h.View.SelectedObject);
    });

    [Fact]
    public void A_locked_document_lets_boxes_be_read_but_not_written() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Host(Float(Shape(200, 60, P("Pole")), 200, 60))], options: new WordViewOptions { ReadOnly = true });
        h.Click(h.PointOf(h.Document.Start(Box(h, "Pole").Story).At(2)), clicks: 2);
        Assert.Equal(4, h.Editor.Selection.End.Offset);
        h.Type("x");
        h.Key(Key.Back);
        Assert.False(h.Editor.IsModified);
        Assert.False(h.View.Commands.State("word.object.text.fit").Enabled);
    });

    // ───────────── text of boxes is text of the document ─────────────

    [Fact]
    public void Search_goes_through_the_boxes() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("szukane"), Host(Float(Shape(200, 60, P("tu też szukane")), 200, 60), "akapit szukane"), P("szukane na końcu")]);
        h.View.OpenFind(true);
        h.View.Finder!.Pattern = "szukane";
        h.Settle();
        var stories = new List<StoryKind>();
        h.Editor.Select(h.Document.Start(StoryId.Body));
        for (var i = 0; i < 4; i++)
        {
            h.View.StepFind(1);
            Assert.False(h.Editor.Selection.IsEmpty);
            stories.Add(h.Editor.Selection.Story.Kind);
        }
        Assert.Equal(3, stories.Count(static s => s == StoryKind.Body));
        Assert.Contains(StoryKind.TextBox, stories);
        Assert.Equal(4, h.Editor.ReplaceAll(new FindOptions("szukane"), "znalezione"));
        Assert.Equal(["tu też znalezione"], BoxTexts(h.Document));
        Assert.Equal("\uFFFCakapit znalezione", h.Text(1));
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
    });

    private sealed class Words : IWordSpelling
    {
        public bool Supports(string language) => true;
        public IReadOnlyList<SpellingError> Check(string text, string language) => [.. Regex.Matches(text, "błont").Select(static m => new SpellingError(m.Index, m.Length))];
        public IReadOnlyList<string> Suggest(string word, string language) => ["błąd"];
        public void AddToDictionary(string word, string language) { }
        public void Ignore(string word, string language) { }
        public string LanguageOf(string text, string named) => named;
    }

    [Fact]
    public void Spelling_and_word_count_include_boxes() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("jeden dwa błont"), Host(Float(Shape(200, 60, P("trzy błont cztery")), 200, 60), "pięć"), P("koniec")], services: new WordViewServices { Labels = WordViewLabels.InPolish, Spelling = new Words() });
        Assert.Equal(8, PageView.Count(h.Document).Words);
        h.View.RunCommand("word.spelling.next");
        Assert.Equal(StoryId.Body, h.Editor.Selection.Story);
        h.View.RunCommand("word.spelling.next");
        Assert.Equal(StoryKind.TextBox, h.Editor.Selection.Story.Kind);
        Assert.Equal((5, 10), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
        Assert.Equal("błont", h.View.MisspelledAt(h.Editor.Selection.Start)!.Value.Word);
        _ = h.View.ContextMenuHere();
        h.View.RunCommand("word.spelling.replace", "błąd");
        Assert.Equal(["trzy błąd cztery"], BoxTexts(h.Document));
    });

    [Fact]
    public void Contents_and_caption_numbers_count_boxes_where_they_are_anchored() => ViewHarness.Run(() =>
    {
        static string Caption(string text) => "<w:p><w:r><w:t xml:space=\"preserve\">Rysunek </w:t></w:r><w:fldSimple w:instr=\" SEQ Rysunek \\* ARABIC \"><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:t xml:space=\"preserve\"> " + text + "</w:t></w:r></w:p>";
        const string heading = "<w:outlineLvl w:val=\"0\"/>";
        using var h = ViewHarness.Of(["<w:p/>", P("Pierwszy", heading), Caption("A"), Host(Float(Shape(200, 90, P("Drugi w polu", heading) + Caption("B")), 200, 90)), P("Trzeci", heading), Caption("C")]);
        h.View.RunCommand("word.toc.insert", "auto1");
        h.Settle();
        h.View.RunCommand("word.toc.update");
        h.Settle();
        var text = h.Document.Paragraphs(StoryId.Body).Select(static p => p.Paragraph.Text).ToList();
        int one = text.FindIndex(static t => t.StartsWith("Pierwszy\t", StringComparison.Ordinal)), two = text.FindIndex(static t => t.StartsWith("Drugi w polu\t", StringComparison.Ordinal)), three = text.FindIndex(static t => t.StartsWith("Trzeci\t", StringComparison.Ordinal));
        Assert.True(one >= 0 && one < two && two < three, string.Join(" / ", text));
        Assert.EndsWith("\t1", text[two]);
        Assert.Contains("Rysunek 1 A", text);
        Assert.Contains("Rysunek 3 C", text);
        Assert.Contains("Rysunek 2 B", BoxTexts(h.Document).Single());
        Assert.Equal(["Rysunek 1 A", "Rysunek 2 B", "Rysunek 3 C"], h.Editor.ReferenceTargets(ReferenceKind.Caption).Select(static t => t.Text));
        _ = Reopened(h);
    });

    [Fact]
    public void Copies_take_the_text_of_boxes_along() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([P("początek"), Host(Float(Shape(200, 60, P("tekst pola")), 200, 60), "obok"), P("koniec")]);
        h.View.RunCommand("word.select.all");
        Assert.Contains("tekst pola", h.Editor.ToPlainText());
        Assert.Contains("tekst pola", h.Editor.ToHtml());
        h.View.RunCommand("word.copy");
        h.Editor.Select(h.Document.End(StoryId.Body));
        h.View.RunCommand("word.paste");
        h.Settle();
        Assert.Equal(["tekst pola", "tekst pola"], BoxTexts(h.Document));
        // the copy is a box of its own
        var boxes = h.Document.AllStories().Where(static s => s.Id.Kind == StoryKind.TextBox).Select(static s => s.Id).ToList();
        h.Editor.Select(h.Document.End(boxes[1]));
        h.Type("Ω");
        Assert.Equal(["tekst pola", "tekst polaΩ"], BoxTexts(h.Document));
        Assert.Equal(["tekst pola", "tekst polaΩ"], BoxTexts(Reopened(h)));
    });

    [Fact]
    public void Anything_goes_in_boxes() => ViewHarness.Run(() =>
    {
        // the pictures of all kinds, for the eye
        using var h = ViewHarness.Of(All, height: 1700, width: 1000);
        h.View.ShowsCaretAlways = true;
        Enter(h, "Prawe w grupie");
        h.Save("textbox-all");
        h.Key(Key.Escape);
        h.Save("textbox-selected");
    });
}
