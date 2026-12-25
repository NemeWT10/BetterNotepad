using System.Windows;
using System.Windows.Input;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Typing, moving the caret, selecting and the smart replacements, through the same methods the keyboard and mouse use.</summary>
public class EditingTests
{
    private const string Long = "Zażółć gęślą jaźń i sprawdź, czy długi akapit dzieli się na wiersze tak, jak powinien, kiedy tekst nie mieści się w jednym wierszu kartki, tylko zajmuje ich co najmniej trzy, bo tyle trzeba, żeby strzałki miały po czym chodzić w górę i w dół bez zgadywania.";

    [Fact]
    public void Typing_goes_to_the_caret_and_shows_at_once() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Ala ma kota.", "Drugi akapit"]);
        h.Editor.Select(ViewHarness.At(0, 12));
        h.Type(" Żółw też.");
        Assert.Equal("Ala ma kota. Żółw też.", h.Text(0));
        // no pumping: the pages shown are those of the new text already
        Assert.Same(h.Document, h.View.Shown!.Document);
        h.Key(Key.Enter);
        h.Type("nowy");
        Assert.Equal("nowy", h.Text(1));
        h.Key(Key.Back);
        h.Key(Key.Back, ModifierKeys.Control);
        Assert.Equal("", h.Text(1));
    });

    [Fact]
    public void Polish_letters_with_AltGr_are_not_shortcuts() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["x"]);
        foreach (var k in new[] { Key.A, Key.C, Key.E, Key.L, Key.N, Key.O, Key.S, Key.X, Key.Z }) Assert.False(h.Key(k, ModifierKeys.Control | ModifierKeys.Alt));
        Assert.Equal("x", h.Text(0));
    });

    [Fact]
    public void Arrows_walk_through_lines_and_keep_their_column() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Long, "krótki", Long]);
        h.Editor.Select(ViewHarness.At(0, 40));
        var x = h.PointOf(h.Editor.Caret).X;
        var lines = h.View.Shown!.Pages[0].Lines.Count(l => l.Paragraph.Path == BlockPath.Of(0));
        Assert.True(lines >= 3);
        for (var i = 0; i < lines; i++) h.Key(Key.Down);
        Assert.Equal(BlockPath.Of(1), h.Editor.Caret.Path);
        h.Key(Key.Down);
        Assert.Equal(BlockPath.Of(2), h.Editor.Caret.Path);
        // through the short line and back to where the column was
        Assert.InRange(h.PointOf(h.Editor.Caret).X, x - 8, x + 8);
        for (var i = 0; i <= lines; i++) h.Key(Key.Up);
        Assert.InRange(h.Editor.Caret.Offset, 39, 41);
        h.Key(Key.Home);
        Assert.Equal(0, h.Editor.Caret.Offset);
        h.Key(Key.End);
        var end = h.Editor.Caret.Offset;
        h.Key(Key.End);
        Assert.Equal(end, h.Editor.Caret.Offset);
        h.Key(Key.Home);
        Assert.Equal(0, h.Editor.Caret.Offset);
        h.Key(Key.End, ModifierKeys.Control);
        Assert.Equal(ViewHarness.At(2, Long.Length), h.Editor.Caret);
        h.Key(Key.Home, ModifierKeys.Control | ModifierKeys.Shift);
        Assert.Equal(new DocRange(ViewHarness.At(2, Long.Length), ViewHarness.At(0, 0)), h.Editor.Selection);
    });

    [Fact]
    public void The_mouse_selects_characters_words_paragraphs_and_lines() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Pierwsze zdanie. Drugie zdanie tutaj.", Long]);
        h.DragMouse(h.PointOf(ViewHarness.At(0, 9)), h.PointOf(ViewHarness.At(0, 15)));
        Assert.Equal(new DocRange(ViewHarness.At(0, 9), ViewHarness.At(0, 15)), h.Editor.Selection);
        h.Click(h.PointOf(ViewHarness.At(0, 11)), 2);
        Assert.Equal((9, 15), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
        h.Click(h.PointOf(ViewHarness.At(0, 11)), 3);
        Assert.Equal(new DocRange(ViewHarness.At(0, 0), ViewHarness.At(1, 0)), h.Editor.Selection);
        h.Click(h.PointOf(ViewHarness.At(1, 3)));
        h.Click(h.PointOf(ViewHarness.At(0, 20)), 1, ModifierKeys.Control);
        Assert.Equal((17, 37), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
        // beside the text: the line
        var line = h.View.Shown!.Pages[0].Lines[1];
        h.Click(h.View.Surface.ToSurface(0, new Point(30, line.Top + 4)));
        Assert.Equal((line.Start, line.End), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
        // Shift+click goes on from the anchor
        h.Click(h.PointOf(ViewHarness.At(0, 3)));
        h.Click(h.PointOf(ViewHarness.At(1, 5)), 1, ModifierKeys.Shift);
        Assert.Equal(new DocRange(ViewHarness.At(0, 3), ViewHarness.At(1, 5)), h.Editor.Selection);
    });

    [Fact]
    public void Shortcuts_format_and_undo() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["tekst do formatowania"]);
        h.Editor.Select(new DocRange(ViewHarness.At(0, 0), ViewHarness.At(0, 5)));
        h.Key(Key.B, ModifierKeys.Control);
        h.Key(Key.I, ModifierKeys.Control);
        Assert.True(h.Editor.GetFormat() is { Bold: true, Italic: true });
        h.Key(Key.E, ModifierKeys.Control);
        Assert.Equal(ParaAlign.Center, h.Editor.GetFormat().Align);
        h.Key(Key.F3, ModifierKeys.Shift);
        Assert.StartsWith("Tekst", h.Text(0));
        h.Key(Key.F3, ModifierKeys.Shift);
        Assert.StartsWith("TEKST", h.Text(0));
        h.Key(Key.F3, ModifierKeys.Shift);
        Assert.StartsWith("tekst", h.Text(0));
        for (var i = 0; i < 6; i++) h.Key(Key.Z, ModifierKeys.Control);
        Assert.False(h.Editor.IsModified);
        h.Key(Key.D2, ModifierKeys.Control);
        Assert.Equal(480, ((Paragraph)h.Document.Body.Blocks[0]).Props.Line);
        h.Key(Key.L, ModifierKeys.Control | ModifierKeys.Shift);
        Assert.Equal("bullet", h.Editor.GetFormat().List?.Format);
    });

    [Fact]
    public void Hyphenation_is_switched_from_the_ribbon() => ViewHarness.Run(() =>
    {
        const string text = "<w:p><w:pPr><w:ind w:right=\"6200\"/></w:pPr><w:r><w:t>Nieprawdopodobne przedsięwzięcie wymagało zaangażowania najznakomitszych rzemieślników zamieszkujących okolice.</w:t></w:r></w:p>";
        using var h = ViewHarness.Of([text, text]);
        Assert.Equal((0, 0), Hyphens());
        h.View.RunCommand("word.hyphenation.set", "auto");
        h.Settle();
        Assert.True(h.Document.Settings.AutoHyphenation);
        Assert.True(Hyphens() is { First: > 0, Second: > 0 });
        h.Save("hyphenation");
        h.Editor.Select(new DocRange(ViewHarness.At(1, 3)));
        h.View.RunCommand("word.hyphenation.paragraph");
        h.Settle();
        Assert.True(Hyphens() is { First: > 0, Second: 0 });
        h.View.RunCommand("word.hyphenation.paragraph");
        h.Settle();
        Assert.Null(((Paragraph)h.Document.Body.Blocks[1]).Props.SuppressHyphens);
        h.Editor.Undo();
        h.Editor.Undo();
        h.Editor.Undo();
        h.Settle();
        Assert.False(h.Document.Settings.AutoHyphenation);
        Assert.Equal((0, 0), Hyphens());

        (int First, int Second) Hyphens()
        {
            var lines = h.View.Shown!.Pages.SelectMany(p => p.Lines).Where(l => l.Line.Hyphen).ToList();
            return (lines.Count(l => l.Paragraph.Path == BlockPath.Of(0)), lines.Count(l => l.Paragraph.Path == BlockPath.Of(1)));
        }
    });

    [Fact]
    public void Paragraphs_move_over_each_other() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["raz", "dwa", "trzy", ""]);
        h.Editor.Select(ViewHarness.At(1, 2));
        h.Key(Key.Down, ModifierKeys.Alt | ModifierKeys.Shift);
        Assert.Equal(["raz", "trzy", "dwa"], [h.Text(0), h.Text(1), h.Text(2)]);
        Assert.Equal(ViewHarness.At(2, 2), h.Editor.Caret);
        h.Key(Key.Up, ModifierKeys.Alt | ModifierKeys.Shift);
        h.Key(Key.Up, ModifierKeys.Alt | ModifierKeys.Shift);
        Assert.Equal(["dwa", "raz", "trzy"], [h.Text(0), h.Text(1), h.Text(2)]);
        Assert.Equal(ViewHarness.At(0, 2), h.Editor.Caret);
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal(["raz", "dwa", "trzy"], [h.Text(0), h.Text(1), h.Text(2)]);
    });

    [Theory]
    [InlineData("On powiedział \"tak\" i wyszedł", "On powiedział „tak” i wyszedł")]
    [InlineData("raz -- dwa ", "raz – dwa ")]
    [InlineData("raz - dwa ", "raz – dwa ")]
    [InlineData("biało-czerwony 10-20 ", "biało-czerwony 10-20 ")]
    [InlineData("a --- b ", "a --- b ")]
    public void Smart_typing(string typed, string expected) => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([""]);
        h.Type(typed);
        Assert.Equal(expected, h.Text(0));
    });

    [Fact]
    public void Smart_lists_links_and_their_undo() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([""]);
        h.Type("- pozycja");
        Assert.Equal("pozycja", h.Text(0));
        Assert.Equal("bullet", h.Editor.GetFormat().List?.Format);
        h.Key(Key.Enter);
        h.Key(Key.Enter);
        Assert.Null(h.Editor.GetFormat().List);
        h.Type("1. pierwszy");
        Assert.Equal("decimal", h.Editor.GetFormat().List?.Format);
        h.Key(Key.Enter);
        h.Key(Key.Enter);
        h.Type("zobacz www.example.com teraz");
        var link = h.Editor.LinkAt(h.Editor.Caret.At(10));
        Assert.Equal("https://www.example.com", link?.Address);
        Assert.Null(h.Editor.LinkAt(h.Editor.Caret));
        h.Key(Key.Enter);
        h.Type("a.nowak@example.com,");
        Assert.Equal("mailto:a.nowak@example.com", h.Editor.LinkAt(h.Editor.Caret.At(3))?.Address);

        // a wrong guess is taken back alone
        h.Key(Key.Enter);
        h.Type("\"");
        Assert.EndsWith("„", h.Editor.Document.ParagraphAt(h.Editor.Caret).Text);
        h.Key(Key.Z, ModifierKeys.Control);
        Assert.Equal("\"", h.Editor.Document.ParagraphAt(h.Editor.Caret).Text);
    });

    [Fact]
    public void Smart_typing_can_be_switched_off_and_leaves_code_alone() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["", "<w:p><w:pPr><w:rPr><w:rFonts w:ascii=\"Consolas\" w:hAnsi=\"Consolas\"/></w:rPr></w:pPr></w:p>"], options: new WordViewOptions());
        h.Editor.Select(ViewHarness.At(1, 0));
        h.Type("s = \"a -- b\" ");
        Assert.Equal("s = \"a -- b\" ", h.Text(1));
        h.View.Options = h.View.Options with { SmartQuotes = false, SmartDashes = false, SmartLists = false, SmartLinks = false };
        h.Editor.Select(ViewHarness.At(0, 0));
        h.Type("- \"x\" -- www.example.com ");
        Assert.Equal("- \"x\" -- www.example.com ", h.Text(0));
        h.View.Options = h.View.Options with { CapitalizeSentences = true };
        h.Key(Key.Enter);
        h.Type("basia. kot np. pies");
        Assert.Equal("Basia. Kot np. pies", h.Document.ParagraphAt(h.Editor.Caret).Text);
    });

    [Fact]
    public void A_locked_document_can_be_read_but_not_changed() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["stały tekst"], options: new WordViewOptions { ReadOnly = true });
        h.Type("x");
        h.Key(Key.Back);
        h.Key(Key.B, ModifierKeys.Control);
        h.View.RunCommand("word.table.insert", new BetterNotepad.Office.Wpf.Ribbon.TableSize(2, 2));
        Assert.False(h.Editor.IsModified);
        Assert.NotEmpty(h.Notices);
        h.Key(Key.A, ModifierKeys.Control);
        h.Key(Key.C, ModifierKeys.Control);
        Assert.Equal("stały tekst", h.Clipboard!.GetData(DataFormats.UnicodeText));
    });

    [Fact]
    public void Headers_open_with_a_double_click_and_close_with_escape() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["treść"]);
        var top = h.View.Surface.ToSurface(0, new Point(200, 40));
        h.Click(top, 2);
        Assert.Equal(StoryKind.Header, h.Editor.Caret.Story.Kind);
        Assert.True(h.View.Contexts.HasFlag(WordContexts.HeaderFooter));
        h.Type("Nagłówek");
        h.Settle();
        Assert.Contains(h.View.Shown!.Pages[0].Lines, l => l.ToString() == "Nagłówek");
        h.Key(Key.Escape);
        Assert.Equal(StoryKind.Body, h.Editor.Caret.Story.Kind);
    });

    [Fact]
    public void Notes_jump_there_and_back() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Tekst z przypisem", "dalej"]);
        h.Editor.Select(ViewHarness.At(0, 5));
        h.View.RunCommand("word.footnote");
        Assert.Equal(StoryKind.Footnote, h.Editor.Caret.Story.Kind);
        h.Type("treść przypisu");
        h.Settle();
        Assert.True(h.View.Shown!.CaretAt(h.Editor.Caret) is not null);
        h.Key(Key.Escape);
        Assert.Equal(ViewHarness.At(0, 6), h.Editor.Caret);
        h.View.RunCommand("word.footnote.next");
    });

    [Fact]
    public void The_place_is_saved_and_found_again() => ViewHarness.Run(() =>
    {
        var text = Enumerable.Range(1, 200).Select(i => $"Akapit numer {i}. " + Long).ToArray();
        string state;
        double y;
        using (var h = ViewHarness.Of(text))
        {
            h.View.GoTo(ViewHarness.At(120, 7));
            h.Settle();
            h.View.Zoom = 1.25;
            y = h.PointOf(ViewHarness.At(120, 7)).Y;
            state = h.View.CaptureState();
        }
        using var again = ViewHarness.Of(text);
        again.View.RestoreState(state);
        again.Settle();
        Assert.Equal(ViewHarness.At(120, 7), again.Editor.Caret);
        Assert.Equal(1.25, again.View.Zoom);
        Assert.InRange(again.PointOf(ViewHarness.At(120, 7)).Y, y - 2, y + 2);
        // and after everything was dropped for a hidden tab
        again.View.ReleaseHeavyContent();
        Assert.Equal(state, again.View.CaptureState());
    });

    [Fact]
    public void Text_typed_above_does_not_move_what_is_read() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(Enumerable.Range(1, 120).Select(i => $"Akapit {i}. " + Long).ToArray());
        h.View.ScrollTo(ViewHarness.At(100, 0));
        h.Settle();
        var y = h.PointOf(ViewHarness.At(100, 0)).Y;
        // another view of the same document (a split tab) inserts text far above
        h.Editor.InsertPlainText("nowy\nakapit\ni jeszcze jeden\n");
        h.Settle();
        Assert.InRange(h.PointOf(ViewHarness.At(103, 0)).Y, y - 1.5, y + 1.5);
    });
}
