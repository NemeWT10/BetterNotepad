using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Whole ways through the view and the editor: copying and pasting, comments, finding, links, notes.</summary>
public sealed class FlowTests
{
    private const long Pt = 12700;

    private static readonly string Two = Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy") + Deck.Shape(3, 500, 250, 150, 120, text: "Drugi");

    [Fact]
    public void Rich_text_goes_into_the_slide_with_its_links() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.WriteIn(2);
        h.Key(Key.End);
        h.Type(" ");
        h.Clipboard = new DataObject(DataFormats.Html, "<html><body><!--StartFragment--><p>oraz <b>gruby</b> i <a href='https://example.com/a'>link</a></p><ul><li>punkt</li></ul><!--EndFragment--></body></html>");
        h.View.RunCommand("slides.paste");
        Assert.Empty(h.Notices);
        var body = ((AutoShape)h.Shape(2)).Text!;
        Assert.Equal("Pierwszy oraz gruby i link", body.Paragraphs[0].Text);
        Assert.Equal("punkt", body.Paragraphs[1].Text);
        Assert.True(body.Paragraphs[0].PropsAt(15).Values.Bold);
        Assert.NotNull(body.Paragraphs[0].PropsAt(24).Values.Click);
        Assert.Null(body.Paragraphs[0].PropsAt(10).Values.Click);
        // the caret stands behind it, and all of it is one step
        Assert.Equal((1, 5), (h.Editor.Selection.Text!.Value.Focus.Paragraph, h.Editor.Selection.Text.Value.Focus.Offset));
        h.Editor.Undo();
        Assert.Equal("Pierwszy ", h.TextOf(2));
    });

    [Fact]
    public void Shapes_are_copied_cut_and_pasted() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, ""]);
        h.Click(280, 180);
        h.View.RunCommand("slides.copy");
        // others get a picture and the text
        Assert.True(h.Clipboard!.GetDataPresent("PNG"));
        Assert.Equal("Pierwszy", h.Clipboard.GetData(DataFormats.UnicodeText));
        h.View.RunCommand("slides.paste");
        var made = Assert.IsType<AutoShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.NotEqual(2, made.Id);
        Assert.Equal("Pierwszy", made.Text!.PlainText);
        // not exactly on top of the first one
        Assert.NotEqual(h.Shape(2).OwnBox!.Value.X, made.OwnBox!.Value.X);

        h.View.RunCommand("slides.cut");
        Assert.Equal(2, h.Editor.Page!.Shapes.Length);
        h.View.GoToSlide(1);
        h.Settle();
        h.View.RunCommand("slides.paste");
        Assert.Equal("Pierwszy", Assert.IsType<AutoShape>(Assert.Single(h.Editor.Page!.Shapes)).Text!.PlainText);
        Assert.Empty(h.Notices);
    });

    [Fact]
    public void Text_is_copied_with_its_look() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.bold");
        h.View.RunCommand("slides.copy");
        Assert.True(h.Clipboard!.GetDataPresent(DataFormats.Html));
        h.View.WriteIn(3);
        h.Key(Key.End);
        h.View.RunCommand("slides.paste");
        Assert.Equal("DrugiPierwszy", h.TextOf(3));
        var p = ((AutoShape)h.Shape(3)).Text!.Paragraphs[0];
        Assert.True(p.PropsAt(7).Values.Bold);
        Assert.NotEqual(true, p.PropsAt(1).Values.Bold);
        // only the letters
        h.Editor.Undo();
        h.View.RunCommand("slides.paste.text");
        Assert.NotEqual(true, ((AutoShape)h.Shape(3)).Text!.Paragraphs[0].PropsAt(7).Values.Bold);
    });

    [Fact]
    public void Slides_are_pasted_here_and_into_another_presentation() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("20") is not { } file) return;
        using var from = SlidesHarness.Open(file);
        using var to = SlidesHarness.Of([Two]);
        var count = from.Document.Slides.Length;
        from.Editor.SelectSlides([from.Document.Slides[1].Part]);
        from.View.FocusPanelForTest(true);
        from.View.RunCommand("slides.copy");
        from.View.RunCommand("slides.paste");
        Assert.Equal(count + 1, from.Document.Slides.Length);

        // with the look of this presentation, if that is wanted
        to.Clipboard = from.Clipboard;
        to.View.RunCommand("slides.paste.theme");
        Assert.Equal((2, 1), (to.Document.Slides.Length, to.Document.Masters.Length));
        Assert.Equal(1, to.View.FrontIndex);
        // usually with its own: its master comes along, and only once
        to.View.RunCommand("slides.paste");
        Assert.Equal((3, 2), (to.Document.Slides.Length, to.Document.Masters.Length));
        to.View.RunCommand("slides.paste");
        Assert.Equal((4, 2), (to.Document.Slides.Length, to.Document.Masters.Length));
        Assert.Equal(to.Document.Masters[1].Part, to.Document.MasterOf(to.Document.Slides[to.View.FrontIndex])!.Part);
        to.Settle();
        to.Save("pasted-slides");
        Assert.Empty(to.Notices);
    });

    [Fact]
    public void Comments_are_written_answered_settled_and_deleted() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(280, 180);
        h.View.RunCommand("slides.comment.new");
        SlidesHarness.Pump();
        ((CommentsPane)h.View.SideContent!).FinishDraft("Za mały tekst");
        h.Settle();
        var c = Assert.Single(h.View.FrontSlide!.Comments);
        Assert.Equal(("Za mały tekst", "Anna Nowak"), (c.Text, h.Document.Authors.Single(a => a.Id == c.AuthorId).Name));
        Assert.Equal(c.Id, h.View.ChosenComment);
        var pane = (CommentsPane)h.View.SideContent!;
        pane.Reply(0, "Poprawione");
        h.Settle();
        Assert.Equal("Poprawione", Assert.Single(h.View.FrontSlide!.Comments[0].Replies).Text);
        pane.Resolve(0, true);
        h.Settle();
        Assert.True(h.View.FrontSlide!.Comments[0].Resolved);
        Assert.True(Assert.Single(pane.Cards).IsResolved);
        h.View.RunCommand("slides.comment.delete");
        Assert.Empty(h.View.FrontSlide!.Comments);
        h.Editor.Undo();
        Assert.Single(h.View.FrontSlide!.Comments);
    });

    [Fact]
    public void Words_are_found_and_replaced_everywhere() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, Deck.Shape(2, 100, 100, 300, 100, text: "drugi i Drugi raz")]);
        h.View.OpenFind(true);
        var bar = h.View.Finder!;
        bar.Pattern = "drugi";
        h.View.StepFind(1);
        Assert.Equal(3, h.Editor.Selection.Text!.Value.Text.Shape);
        h.View.StepFind(1);
        Assert.Equal((h.Document.Slides[1].Part, 0), (h.Editor.Selection.Page, h.Editor.Selection.Text!.Value.Start.Offset));
        h.View.StepFind(1);
        Assert.Equal(8, h.Editor.Selection.Text!.Value.Start.Offset);
        // around the end
        h.View.StepFind(1);
        Assert.Equal(h.Document.Slides[0].Part, h.Editor.Selection.Page);
        h.View.StepFind(-1);
        Assert.Equal(8, h.Editor.Selection.Text!.Value.Start.Offset);
        bar.With = "trzeci";
        h.View.ReplaceFound(true);
        Assert.Equal("trzeci i trzeci raz", h.TextOf(2));
        h.Editor.Undo();
        Assert.Equal("drugi i Drugi raz", h.TextOf(2));
        h.Key(Key.Escape);
        Assert.Null(h.View.Finder);
    });

    [Fact]
    public void Links_are_made_opened_and_removed() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, ""]);
        h.View.WriteIn(2);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.link");
        Fill(h, "address", "example.com");
        h.View.RunCommand("slides.link.open");
        Assert.Equal(["https://example.com"], h.Opened);
        h.View.RunCommand("slides.link.remove");
        Assert.False(h.View.Commands.State("slides.link.open").Enabled);
        // a shape that leads to the second slide
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        h.Click(630, 350);
        h.View.RunCommand("slides.link");
        Fill(h, "slide", 2.0);
        h.View.RunCommand("slides.link.open");
        Assert.Equal(1, h.View.FrontIndex);
        Assert.Single(h.Opened);

        // the form with its values as they are, and one of them changed
        static void Fill(SlidesHarness h, string key, object value)
        {
            var form = h.View.LastForm!;
            var values = form.AllFields.ToDictionary(static f => f.Key, static f => f switch { FormText t => t.Value, FormNumber n => n.Value, FormChoice c => c.Value, _ => (object)"" });
            values[key] = value;
            Assert.Null(form.Check?.Invoke(values));
            form.Done(values);
        }
    });

    [Fact]
    public void Notes_can_be_written_on_a_slide_without_any() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        Assert.Null(h.View.FrontSlide!.Notes);
        h.View.NotesPane!.Press(new Point(40, 20), 1, false);
        h.Type("Powitać gości");
        Assert.Contains(PresentationEditor.TextsOf(h.View.FrontSlide!.Notes!), static t => t.Body.PlainText == "Powitać gości");
        // the slide is still the one in front
        Assert.Equal(0, h.View.FrontIndex);
        var steps = new List<string>();
        while (h.Editor.Undo()) steps.Add(h.View.FrontSlide!.Notes is { } n ? string.Join("|", PresentationEditor.TextsOf(n).Select(static t => t.Body.PlainText)) : "none");
        // word by word; the page itself goes with the first one
        Assert.Equal(["Powitać ", "none"], steps);
    });

    [Fact]
    public void A_chart_of_Excel_stays_a_chart_without_its_workbook() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        var data = new DataObject("Art::GVML ClipFormat", new MemoryStream(OfficeClipTests.FromExcel(true)));
        data.SetData("PNG", new MemoryStream(InsertTests.Png(80, 50)));
        h.Clipboard = data;
        h.View.RunCommand("slides.paste");
        var chart = Assert.IsType<ChartShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Contains("Excelu", h.View.PasteNote, StringComparison.Ordinal);
        // its numbers can be changed
        var cells = h.Editor.ChartCells(chart.Id);
        cells[1, 1] = 77.0;
        h.Editor.SetChartCells(chart.Id, cells);
        Assert.Equal(77.0, h.Editor.ChartCells(chart.Id)[1, 1]);
        h.Settle();
        h.Save("pasted-chart");

        // as a picture there is nothing to say
        h.View.SelectShapes([]);
        h.View.RunCommand("slides.paste.picture");
        Assert.IsType<PictureShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Null(h.View.PasteNote);
        // a damaged one: the picture beside it
        data = new DataObject("Art::GVML ClipFormat", new MemoryStream([1, 2, 3, 4, 5, 6]));
        data.SetData("PNG", new MemoryStream(InsertTests.Png(80, 50)));
        h.Clipboard = data;
        h.View.SelectShapes([]);
        h.View.RunCommand("slides.paste");
        Assert.IsType<PictureShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Empty(h.Notices);
    });
}
