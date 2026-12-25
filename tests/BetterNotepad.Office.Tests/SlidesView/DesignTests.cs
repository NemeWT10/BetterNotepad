using System.Windows.Input;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Theme, size, date and number, language, painter, master, and the forms for text.</summary>
public sealed class DesignTests
{
    private const long Pt = 12700;

    private static readonly string Two = Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy") + Deck.Shape(3, 500, 250, 150, 120, text: "Drugi");

    /// <summary>Accepts the form that was opened, with some values changed.</summary>
    private static void Accept(SlidesHarness h, params (string Key, object Value)[] changes)
    {
        var form = h.View.LastForm!;
        var values = form.AllFields.Where(static f => f.Key.Length > 0).ToDictionary(static f => f.Key, static f => f switch { FormText t => t.Value, FormNumber n => n.Value, FormChoice c => c.Value, FormCheck c => c.Value, FormCustom c => c.Read(), _ => (object)"" });
        foreach (var (key, value) in changes)
        {
            Assert.Contains(key, values.Keys);
            values[key] = value;
        }
        Assert.Null(form.Check?.Invoke(values));
        form.Done(values);
    }

    private static string? Corpus => SlidesHarness.Corpus("02");

    [Fact]
    public void A_theme_its_variants_and_the_way_back() => SlidesHarness.Run(() =>
    {
        if (Corpus is not { } file) return;
        using var h = SlidesHarness.Open(file);
        var before = h.View.ThemeHere;
        var themes = h.View.Commands.Choices("slides.theme");
        Assert.Equal("own", themes[0].Value);
        Assert.Same(themes, h.View.Commands.Choices("slides.theme"));
        h.View.RunCommand("slides.theme", "ocean");
        Assert.Equal("Corbel", h.View.ThemeHere.MajorLatin);
        Assert.Equal("ocean", h.View.Commands.State("slides.theme").Value);
        var variants = h.View.Commands.Choices("slides.variant");
        Assert.NotEmpty(variants);
        h.View.RunCommand("slides.variant", variants[^1].Value);
        Assert.Equal(variants[^1].Value, h.View.Commands.State("slides.variant").Value);
        h.Save("theme-ocean");
        h.View.RunCommand("slides.theme", "own");
        Assert.Equal((before.MajorLatin, before.Color("accent1")), (h.View.ThemeHere.MajorLatin, h.View.ThemeHere.Color("accent1")));

        h.View.RunCommand("slides.colors.set", SlidesLooks.ColorSets[3]);
        Assert.Equal(Rgba.Parse(SlidesLooks.ColorSets[3].Accent1), h.View.ThemeHere.Color("accent1"));
        h.View.RunCommand("slides.themefonts.set", SlidesLooks.FontSets[2]);
        Assert.Equal(SlidesLooks.FontSets[2].Heading, h.View.ThemeHere.MajorLatin);

        // colors and fonts of one's own are no theme of the gallery: the look itself is the only variant, and choosing it changes nothing
        var only = Assert.Single(h.View.Commands.Choices("slides.variant"));
        Assert.Equal(only.Value, h.View.Commands.State("slides.variant").Value);
        var now = h.View.ThemeHere.Color("accent1");
        h.View.RunCommand("slides.variant", only.Value);
        Assert.Equal(now, h.View.ThemeHere.Color("accent1"));
    });

    [Fact]
    public void A_smaller_slide_asks_what_to_do() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        Assert.Equal("16:9", h.View.Commands.State("slides.size.set").Value);
        h.View.RunCommand("slides.size.set", "4:3");
        SlidesHarness.Pump();
        // nothing happened yet: the question stands
        Assert.Equal("16:9", h.View.Commands.State("slides.size.set").Value);
        Accept(h, ("how", 0));
        Assert.Equal((720 * Pt, 540 * Pt), (h.Document.SlideSize.Width, h.Document.SlideSize.Height));
        // made to fit: three quarters of what it was
        Assert.Equal(150 * Pt, h.Shape(2).OwnBox!.Value.Width);
        h.Editor.Undo();
        Assert.Equal(200 * Pt, h.Shape(2).OwnBox!.Value.Width);
        // a larger one takes everything along without a question
        h.View.RunCommand("slides.size.dialog");
        Accept(h, ("w", 1920.0), ("h", 1080.0));
        Assert.Equal(1920 * Pt, h.Document.SlideSize.Width);
        // the canvas follows
        h.Settle();
        Assert.Equal(1920, h.View.Surface.Geometry.Page.Width, 1);
    });

    [Fact]
    public void Date_number_and_footer() => SlidesHarness.Run(() =>
    {
        if (Corpus is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.RunCommand("slides.headerfooter");
        Accept(h, ("date", 0), ("number", true), ("footerText", "Poufne"), ("where", 0));
        Assert.All(h.Document.Slides, s => Assert.Contains("Poufne", string.Join('|', PresentationEditor.TextsOf(s).Select(static t => t.Body.PlainText)), StringComparison.Ordinal));
        Assert.True(h.Editor.GetHeaderFooter() is { Date: false, Number: true, Footer: true });
        h.View.RunCommand("slides.number.show", false);
        Assert.Equal(false, h.View.Commands.State("slides.number.show").Checked);
        h.View.RunCommand("slides.number.show", true);
        // the title slide without a number, the next one is 1
        h.View.RunCommand("slides.number.skiptitle", true);
        Assert.Equal(true, h.View.Commands.State("slides.number.skiptitle").Checked);
        Assert.Equal((0, 1), (h.Document.NumberOf(0), h.Document.NumberOf(1)));
        h.View.RunCommand("slides.number.first");
        Accept(h, ("n", 5.0));
        Assert.Equal(5, h.Document.NumberOf(0));
    });

    [Fact]
    public void One_language_for_everything() => SlidesHarness.Run(() =>
    {
        if (Corpus is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.RunCommand("slides.language.all", "fr-FR");
        Assert.Equal("fr-FR", h.View.Commands.State("slides.language.all").Value);
        var texts = 0;
        foreach (var s in h.Document.Slides)
            foreach (var (text, body) in PresentationEditor.TextsOf(s))
                foreach (var p in body.Paragraphs.Where(static p => p.Length > 0))
                {
                    texts++;
                    Assert.Equal("fr-FR", h.Editor.StylesOf(text).Of(p, p.PropsAt(0)).Language);
                }
        Assert.True(texts > 20);
        h.View.GoToSlide(1);
        h.View.WriteIn(h.Editor.Page!.Shapes.OfType<AutoShape>().First(static x => x.Text is { IsEmpty: false }).Id);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.language.set", "pl-PL");
        Assert.Equal("pl-PL", h.View.Status.Language);
    });

    [Fact]
    public void The_painter_carries_a_look_once() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 200, 100, Deck.Blue) + Deck.Shape(3, 500, 250, 150, 120, Deck.Red)]);
        h.Click(200, 150);
        h.View.RunCommand("slides.painter");
        Assert.Equal(true, h.View.Commands.State("slides.painter").Checked);
        h.Click(570, 300);
        Assert.Contains("0000FF", h.Shape(3).Xml, StringComparison.Ordinal);
        Assert.Equal(false, h.View.Commands.State("slides.painter").Checked);
        // the place stays its own
        Assert.Equal(500 * Pt, h.Shape(3).OwnBox!.Value.X);
        // Esc gives it up
        h.View.RunCommand("slides.painter");
        h.Key(Key.Escape);
        Assert.Equal(false, h.View.Commands.State("slides.painter").Checked);
    });

    [Fact]
    public void Forms_for_text_change_only_what_was_changed() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        RunProps Run() => ((AutoShape)h.Shape(2)).Text!.Paragraphs[0].PropsAt(0);
        var before = h.Document;
        h.View.RunCommand("slides.font.dialog");
        Accept(h);
        Assert.Equal("Pierwszy", h.TextOf(2));
        Assert.Null(Run().Values.Size);
        h.View.RunCommand("slides.font.dialog");
        Accept(h, ("size", 33.0), ("underline", 2), ("script", 1));
        Assert.Equal((33.0, "dbl"), (Run().Values.Size, Run().Values.Underline));
        Assert.True(Run().Values.Baseline > 0);
        Assert.Null(Run().Values.Latin);

        h.View.RunCommand("slides.paragraph.dialog");
        Accept(h, ("align", 1), ("before", 12.0), ("lines", 150.0));
        var p = h.Editor.StylesOf(new TextRef(h.Editor.Selection.Page, 2)).Of(((AutoShape)h.Shape(2)).Text!.Paragraphs[0]);
        Assert.Equal((TextAlign.Center, 12.0, 1.5), (p.Align, p.Before.Value, p.LineSpacing.Value));

        h.View.RunCommand("slides.list.dialog");
        Accept(h, ("kind", 1), ("start", 3.0));
        Assert.Equal(3, Assert.IsType<NumberBullet>(((AutoShape)h.Shape(2)).Text!.Paragraphs[0].Props.Values.Bullet).StartAt);
        Assert.NotSame(before, h.Document);
    });

    [Fact]
    public void WordArt_and_shadow_of_text() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.shadow");
        Assert.Equal(true, h.View.Commands.State("slides.shadow").Checked);
        h.View.RunCommand("slides.shadow");
        Assert.Equal(false, h.View.Commands.State("slides.shadow").Checked);
        // every look of the gallery can be put on
        foreach (var c in h.View.Commands.Choices("slides.wordart.style")) h.View.RunCommand("slides.wordart.style", c.Value);
        Assert.Empty(h.Notices);
        h.View.RunCommand("slides.wordart.style", "outline.accent2");
        Assert.Contains("accent2", ((AutoShape)h.Shape(2)).Text!.Paragraphs[0].PropsAt(0).Xml, StringComparison.Ordinal);
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        h.View.RunCommand("slides.wordart.insert", "gradient.accent1");
        var made = Assert.IsType<AutoShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Contains("a:gradFill", made.Text!.Paragraphs[0].PropsAt(0).Xml, StringComparison.Ordinal);
        h.Save("wordart");
    });

    [Fact]
    public void Layouts_of_the_master() => SlidesHarness.Run(() =>
    {
        if (Corpus is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.Mode = SlidesViewMode.Master;
        h.Settle();
        var count = h.Document.Masters[0].Layouts.Length;
        h.View.RunCommand("slides.master.layout.add");
        Assert.Equal(count + 1, h.Document.Masters[0].Layouts.Length);
        h.View.RunCommand("slides.master.rename");
        Accept(h, ("name", "Mój układ"));
        Assert.Equal("Mój układ", Assert.IsType<SlideLayout>(h.View.Front).Name);
        h.View.RunCommand("slides.master.delete");
        Assert.Equal(count, h.Document.Masters[0].Layouts.Length);
    });

    [Fact]
    public void How_the_show_runs_is_kept_in_the_presentation() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        Assert.Equal((true, false), (h.View.Commands.State("slides.show.timings").Checked, h.View.Commands.State("slides.show.loop").Checked));
        h.View.RunCommand("slides.show.loop", true);
        h.View.RunCommand("slides.show.timings", false);
        Assert.Equal((false, true), (h.Document.Show.UseTimings, h.Document.Show.Loop));
        Assert.Equal((false, true), (h.View.Commands.State("slides.show.timings").Checked, h.View.Commands.State("slides.show.loop").Checked));
        h.Editor.Undo();
        Assert.Equal((true, true), (h.Document.Show.UseTimings, h.Document.Show.Loop));
        h.Editor.Undo();
        Assert.False(h.Document.Show.Loop);
    });

    [Fact]
    public void The_show_is_set_up_in_one_step() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, Two, Two, Two]);
        h.View.RunCommand("slides.show.setup");
        Accept(h);
        // nothing changed, nothing to undo
        Assert.False(h.Editor.CanUndo);
        h.View.RunCommand("slides.show.setup");
        Accept(h, ("mode", 2), ("from", 2.0), ("to", 3.0), ("timings", false), ("silent", true), ("still", true), ("pen", 3));
        var s = h.Document.Show;
        Assert.Equal(("kiosk", true, false, true, true), (s.Mode, s.Loop, s.UseTimings, s.WithoutNarration, s.WithoutAnimation));
        Assert.Equal((2, 3), s.Range);
        Assert.Equal("0070C0", s.PenColor!["val"]);
        // opened again it shows what there is, also a color of the file that is not offered
        h.View.RunCommand("slides.show.setup");
        var form = h.View.LastForm!;
        Assert.Equal((2, 1), (form.AllFields.OfType<FormChoice>().First().Value, form.AllFields.OfType<FormChoice>().Last().Value));
        Assert.NotNull(form.Check!(form.AllFields.Where(static f => f.Key.Length > 0).ToDictionary(static f => f.Key, static f => f switch { FormNumber n => n.Key == "from" ? 4.0 : 1.0, FormChoice c => c.Value, FormCheck c => c.Value, _ => (object)0 })));
        Accept(h, ("mode", 0), ("part", 0));
        Assert.Equal(("present", null), (h.Document.Show.Mode, h.Document.Show.Range));
        h.Editor.SetShow(h.Document.Show.WithPen(new ObjectColor(Rgba.Parse("123456"))));
        h.View.RunCommand("slides.show.setup");
        Accept(h, ("loop", false));
        Assert.Equal("123456", h.Document.Show.PenColor!["val"]);
        h.Editor.Undo();
        Assert.True(h.Document.Show.Loop);
    });

    /// <summary>The slides of this deck have the numbers 5 to 12; the file counts from 1.</summary>
    [Fact]
    public void The_show_is_set_up_in_the_numbers_on_the_slides() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("13") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        (double, double) Shown() => h.View.LastForm!.AllFields.OfType<FormNumber>().ToList() is var n ? (n[0].Value, n[1].Value) : default;
        h.View.RunCommand("slides.show.setup");
        Assert.Equal((5, 12), Shown());
        Accept(h, ("from", 7.0), ("to", 8.0));
        Assert.Equal((3, 4), h.Document.Show.Range);
        h.View.RunCommand("slides.show.setup");
        Assert.Equal((7, 8), Shown());
        Accept(h);
        Assert.Equal((3, 4), h.Document.Show.Range);
    });

    [Fact]
    public void The_painter_goes_over_text_and_stays_after_a_double_click() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 300, 100, text: "Gruby") + Deck.Shape(3, 100, 250, 400, 100, text: "Pierwszy drugi trzeci")]);
        bool Bold(int offset) => ((AutoShape)h.Shape(3)).Text!.Paragraphs[0].PropsAt(offset).Values.Bold == true;
        bool? IsOn() => h.View.Commands.State("slides.painter").Checked;
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.bold");
        h.View.RunCommand("slides.painter");
        // over some letters: exactly these
        var place = h.View.PlaceOf(new TextRef(h.Editor.Selection.Page, 3))!.Value;
        System.Windows.Point At(int offset) => place.Flow.CaretAt(new BetterNotepad.Slides.Wpf.TextPoint(0, offset)) is var c ? place.To.Transform(new System.Windows.Point(c.X, c.Y + c.Height / 2)) : default;
        h.DragMouse(At(2), At(6));
        Assert.Equal([false, true, true, false], new[] { 1, 2, 5, 6 }.Select(Bold));
        Assert.Equal(false, IsOn());
        Assert.False(h.View.HasMiniBar);
        h.Editor.Undo();
        Assert.False(Bold(3));

        // twice in a row: it stays for one word after the other
        h.View.SecondPressMs = int.MaxValue;
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.painter");
        h.View.RunCommand("slides.painter");
        h.Click(At(3).X, At(3).Y);
        Assert.Equal(true, IsOn());
        h.Click(At(17).X, At(17).Y);
        Assert.Equal([true, true, false, true, true], new[] { 0, 7, 10, 15, 20 }.Select(Bold));
        h.Key(Key.Escape);
        Assert.Equal(false, IsOn());
        // pressed again later: off, not "stays"
        h.View.RunCommand("slides.painter");
        h.View.SecondPressMs = 0;
        h.View.RunCommand("slides.painter");
        Assert.Equal(false, IsOn());
    });

    [Fact]
    public void Placeholders_are_drawn_on_a_layout() => SlidesHarness.Run(() =>
    {
        if (Corpus is not { } file) return;
        using var h = SlidesHarness.Open(file);
        // only layouts have them
        Assert.False(h.View.Commands.State("slides.master.placeholder.insert").Enabled);
        h.View.Mode = SlidesViewMode.Master;
        h.Settle();
        h.View.RunCommand("slides.master.layout.add");
        var layout = Assert.IsType<SlideLayout>(h.View.Front);
        Assert.Equal((true, true), (h.View.Commands.State("slides.master.title").Checked, h.View.Commands.State("slides.master.footers").Checked));
        var kinds = new[] { ("content", "obj"), ("text", "body"), ("picture", "pic"), ("chart", "chart"), ("table", "tbl"), ("media", "media") };
        for (var i = 0; i < kinds.Length; i++)
        {
            h.View.RunCommand("slides.master.placeholder.insert", kinds[i].Item1);
            Assert.NotNull(h.View.Tool);
            double x = 40 + i % 3 * 300, y = 150 + i / 3 * 170;
            h.DragMouse(new System.Windows.Point(x, y), new System.Windows.Point(x + 260, y + 140), ModifierKeys.Alt);
            Assert.Null(h.View.Tool);
            var made = h.Shape(Assert.Single(h.Selected));
            Assert.Equal(kinds[i].Item2, made.Placeholder!.Type);
            Assert.InRange(made.OwnBox!.Value.Width, 259 * Pt, 261 * Pt);
        }
        h.View.SelectShapes([]);
        h.Save("layout-placeholders");
        h.View.RunCommand("slides.master.title", false);
        h.View.RunCommand("slides.master.footers", false);
        Assert.Equal((false, false), (h.View.Commands.State("slides.master.title").Checked, h.View.Commands.State("slides.master.footers").Checked));
        Assert.Equal(6, h.View.Front!.Shapes.Length);
        h.Editor.Undo();
        Assert.Equal(true, h.View.Commands.State("slides.master.footers").Checked);
        // a slide with this layout has the places to fill
        h.View.Mode = SlidesViewMode.Normal;
        h.View.RunCommand("slides.new.layout", layout.Part);
        h.Settle();
        Assert.Equal(6, h.Editor.Page!.Shapes.Count(static s => s.Placeholder is { IsTitle: false, IsFooter: false }));
        h.Save("slide-of-new-layout");
        // the icons in them: four for any content, one for a picture…, none for text
        var icons = h.View.PlaceIcons;
        Assert.Equal([1, 1, 1, 2, 4], icons.GroupBy(static i => i.Shape).Select(static g => g.Count()).Order());
        var picture = icons.Single(i => i.Command == "slides.picture" && icons.Count(x => x.Shape == i.Shape) == 1);
        h.Picked = [new PickedFile("a.png", InsertTests.Png(60, 40))];
        var middle = h.View.Surface.Geometry.ToPage(new System.Windows.Point(picture.Box.X + 10, picture.Box.Y + 10));
        h.Click(middle.X, middle.Y);
        // the picture stands in that very place
        Assert.Equal("pic", Assert.IsType<PictureShape>(h.Shape(picture.Shape)).Placeholder!.Type);
        h.Settle();
        Assert.DoesNotContain(h.View.PlaceIcons, i => i.Shape == picture.Shape);
        var table = h.View.PlaceIcons.First(static i => i.Command == "slides.table.dialog");
        middle = h.View.Surface.Geometry.ToPage(new System.Windows.Point(table.Box.X + 10, table.Box.Y + 10));
        h.Click(middle.X, middle.Y);
        Accept(h, ("rows", 2.0), ("columns", 2.0));
        Assert.IsType<TableShape>(h.Shape(table.Shape));
        Assert.Empty(h.Notices);
    });
}
