using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Wpf.View.Panels;
using DeckView = BetterNotepad.Slides.Wpf.View.SlidesView;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Spelling, links and comments.</summary>
public sealed class ReviewTests
{
    /// <summary>Knows every word except those with an "x"; a word learned is right from then on.</summary>
    private sealed class Checker : IDocumentSpelling
    {
        private readonly HashSet<string> _known = [];

        public bool Supports(string language) => true;

        public IReadOnlyList<Misspelling> Check(string text, string language)
        {
            var found = new List<Misspelling>();
            var at = 0;
            foreach (var w in text.Split(' '))
            {
                if (w.Contains('x', StringComparison.Ordinal) && !_known.Contains(w)) found.Add(new Misspelling(at, w.Length));
                at += w.Length + 1;
            }
            return found;
        }

        public IReadOnlyList<string> Suggest(string word, string language) => [word.Replace("x", "", StringComparison.Ordinal)];
        public void AddToDictionary(string word, string language) => _known.Add(word);
        public void Ignore(string word, string language) => _known.Add(word);
    }

    [Fact]
    public void Misspelled_words_are_found_replaced_and_learned() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 300, 100, text: "To jest texkst oraz xero"), Deck.Shape(2, 100, 100, 300, 100, text: "Dalej xero")], spelling: new Checker());
        var text = new TextRef(h.Document.Slides[0].Part, 2);
        SlidesHarness.WaitFor(() => h.View.MisspelledAt(new TextPosition(text, 0, 10)) is not null, "the misspelled word is found");
        Assert.Equal("texkst", h.View.MisspelledAt(new TextPosition(text, 0, 10))!.Value.Word);
        Assert.Null(h.View.MisspelledAt(new TextPosition(text, 0, 3)));

        // F7 goes from word to word, and on to the next slide
        h.View.RunCommand("slides.spelling.next");
        Assert.Equal((8, 14), (h.Editor.Selection.Text!.Value.Start.Offset, h.Editor.Selection.Text.Value.End.Offset));
        Assert.Contains(h.View.ContextMenuHere().Parts, static p => p is ChoicesPart { Command: "slides.spelling.replace" });
        Assert.Equal("tekst", Assert.Single(h.View.Commands.Choices("slides.spelling.replace")).Value);
        h.View.RunCommand("slides.spelling.replace", "tekst");
        Assert.Equal("To jest tekst oraz xero", h.TextOf(2));
        h.View.RunCommand("slides.spelling.next");
        Assert.Equal(19, h.Editor.Selection.Text!.Value.Start.Offset);
        h.View.RunCommand("slides.spelling.next");
        Assert.Equal(h.Document.Slides[1].Part, h.Editor.Selection.Page);
        // learned: right everywhere, and the end is said
        h.View.ContextMenuHere();
        h.View.RunCommand("slides.spelling.add");
        h.View.RunCommand("slides.spelling.next");
        Assert.Single(h.Notices);
    });

    [Theory, InlineData("example.com", "https://example.com"), InlineData("anna@example.com", "mailto:anna@example.com"), InlineData("http://a.pl/x@y", "http://a.pl/x@y"), InlineData("mailto:a@b.pl", "mailto:a@b.pl"), InlineData(@"C:\plik.pdf", @"C:\plik.pdf"), InlineData(@"\\serwer\plik", @"\\serwer\plik")]
    public void Addresses_as_people_type_them(string typed, string whole) => Assert.Equal(whole, DeckView.Whole(typed));

    [Theory, InlineData("12-notes", false), InlineData("12-comments", true)]
    public void Comments_are_shown_and_visited(string deck, bool dark) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus(deck) is not { } file) return;
        using var h = SlidesHarness.Open(file, dark);
        var all = h.Document.Slides.SelectMany(static s => s.Comments.Select(c => (s.Part, c.Id))).ToList();
        Assert.NotEmpty(all);
        var seen = new List<(string, string)>();
        for (var i = 0; i < all.Count; i++)
        {
            h.View.RunCommand("slides.comment.next");
            seen.Add((h.View.FrontSlide!.Part, h.View.ChosenComment!));
        }
        // every one once, around the end
        Assert.Equal(all.Order(), seen.Order());
        h.View.RunCommand("slides.comment.next");
        h.Settle();
        var pane = Assert.IsType<CommentsPane>(h.View.SideContent);
        Assert.Equal(h.View.FrontSlide!.Comments.Length, pane.Cards.Count());
        Assert.Single(pane.Cards, static c => c.IsChosen);
        h.Save("side-comments" + (dark ? "-dark" : ""));
    });

    [Fact]
    public void A_comment_that_is_given_up_changes_nothing() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 200, 100)]);
        h.View.RunCommand("slides.comment.new");
        SlidesHarness.Pump();
        var pane = Assert.IsType<CommentsPane>(h.View.SideContent);
        Assert.True(pane.IsWriting);
        var before = h.Document;
        pane.FinishDraft(null);
        Assert.False(pane.IsWriting);
        Assert.Same(before, h.Document);
    });

    [Fact]
    public void Misspelled_words_of_the_notes_are_marked() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 300, 100, text: "Dobrze")], spelling: new Checker());
        h.View.NotesPane!.Press(new System.Windows.Point(40, 20), 1, false);
        h.Type("To jest xle napisane");
        var notes = h.View.FrontSlide!.Notes!;
        var text = new TextRef(notes.Part, notes.Body!.Id);
        SlidesHarness.WaitFor(() => h.View.MisspelledAt(new TextPosition(text, 0, 9)) is not null, "the misspelled word is found");
        h.Settle();
        h.Save("spelling-notes");
        Assert.True(RedIn(h, 40) > 6, "no wave under the word");
        // replaced: gone
        h.Editor.Select(new TextRange(new TextPosition(text, 0, 9)));
        h.View.ContextMenuHere();
        h.View.RunCommand("slides.spelling.replace", "dobrze");
        h.Settle();
        Assert.Equal("To jest dobrze napisane", h.Editor.TextOf(text)!.PlainText);
        Assert.Equal(0, RedIn(h, 40));

        // red points in the notes pane, from its upper edge on
        static int RedIn(SlidesHarness h, int height)
        {
            var pane = h.View.NotesPane!;
            var b = new System.Windows.Media.Imaging.RenderTargetBitmap((int)pane.ActualWidth, (int)pane.ActualHeight, 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
            // through a brush: drawn directly it would lie at its place in the window
            var v = new System.Windows.Media.DrawingVisual();
            using (var dc = v.RenderOpen()) dc.DrawRectangle(new System.Windows.Media.VisualBrush(pane) { Stretch = System.Windows.Media.Stretch.None }, null, new System.Windows.Rect(0, 0, pane.ActualWidth, pane.ActualHeight));
            b.Render(v);
            var p = new byte[b.PixelWidth * height * 4];
            b.CopyPixels(new System.Windows.Int32Rect(0, 0, b.PixelWidth, height), p, b.PixelWidth * 4, 0);
            return Enumerable.Range(0, p.Length / 4).Count(i => p[4 * i + 2] > 180 && p[4 * i + 2] > p[4 * i + 1] + 70 && p[4 * i + 2] > p[4 * i] + 70);
        }
    });
}
