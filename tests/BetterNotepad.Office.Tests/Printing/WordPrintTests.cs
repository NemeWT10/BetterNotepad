using System.Windows;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.Word;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Word documents as pages: links, notes, outline, text, and the print panel's model of a document.</summary>
public sealed class WordPrintTests
{
    private static (OfficePackage Package, WordDocument Document, IReadOnlyList<PrintPage> Pages) Rich()
    {
        var package = Samples.Rich();
        var document = WordReader.Read(package);
        return (package, document, WordPrinting.Pages(new LayoutEngine(package).Layout(document), package));
    }

    [Fact]
    public void LinksLeadToAddressesHeadingsAndNotes()
    {
        var (package, _, pages) = Rich();
        using var _p = package;
        var links = pages.SelectMany(p => p.Links).ToList();
        Assert.Contains(links, l => l.Url is { } u && u.StartsWith("http"));
        var marks = pages.SelectMany((p, i) => p.Bookmarks.Select(b => (Page: i, b.Title, b.Top, b.Level))).ToList();
        Assert.Contains(marks, m => m is { Title: "First chapter", Level: 1 });
        // the lines of the contents lead to exactly the headings
        foreach (var title in new[] { "First chapter", "Second chapter" })
        {
            var heading = marks.Single(m => m.Title == title);
            Assert.Contains(links, l => l.Url is null && l.TargetPage == heading.Page && Math.Abs(l.TargetTop - heading.Top) < 0.01);
        }
        // a page number inside a line of the contents is not a second link: two lines, the footnote there and back, the endnote (which has no number of its own)
        Assert.Equal(2 + 2 + 1, links.Count(l => l.Url is null));
        Assert.All(pages.SelectMany(p => p.Links.Select(l => (p, l))), x => Assert.True(new Rect(0, 0, x.p.Width, x.p.Height).Contains(x.l.Area)));
    }

    [Fact]
    public void ThePdfHasTheTextInReadingOrderAndNoComments() => PdfCheck.Sta(() =>
    {
        var (package, document, pages) = Rich();
        using var _p = package;
        Directory.CreateDirectory(PdfCheck.Folder);
        var path = PdfCheck.Export("word-rich", pages, WordPrinting.Information(document, package, "fallback"));
        var text = string.Join(' ', Enumerable.Range(0, pages.Count).SelectMany(i => PdfCheck.Text(path, i).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
        Assert.Contains("Plain and bold and italic red zażółć gęślą jaźń a link & <more>. commented note", text);
        Assert.True(text.IndexOf("The title of it all", StringComparison.Ordinal) < text.IndexOf("Head A", StringComparison.Ordinal));
        foreach (var words in new[] { "In a box", "Head A", "Tall", "n1", "\u263A" }) Assert.Contains(words, text); // the smiley is a letter of Wingdings in the file
        foreach (var comment in document.Stories.Where(s => s.Key.Kind == StoryKind.Comment).SelectMany(s => s.Value.Blocks.OfType<Paragraph>()).Select(p => p.Text.Trim('\uFFFC', ' ')).Where(t => t.Length > 3)) Assert.DoesNotContain(comment, text);
    });

    [Fact]
    public void WhatIsWrittenInTextBoxesIsPrinted() => PdfCheck.Sta(() =>
    {
        using var package = Samples.Boxes();
        var e = new DocumentEditor(WordReader.Read(package), package);
        foreach (var box in e.Document.AllStories().Where(s => s.Id.Kind == StoryKind.TextBox).Select(s => s.Id).ToList())
        {
            e.Select(e.Document.End(box));
            e.TypeText(" dopisane");
        }
        e.SetLink("https://example.com/pole", text: "adres");
        var pages = WordPrinting.Pages(new LayoutEngine(package).Layout(e.Document), package);
        Directory.CreateDirectory(PdfCheck.Folder);
        var path = PdfCheck.Export("word-boxes", pages, WordPrinting.Information(e.Document, package, "fallback"));
        var text = string.Concat(Enumerable.Range(0, pages.Count).Select(i => PdfCheck.Text(path, i))).Where(c => !char.IsWhiteSpace(c)).ToArray();
        foreach (var words in new[] { "Polepierwszedopisane", "Obróconepoledopisane", "Lewewgrupiedopisane", "Starepoledopisane", "Polewkomórcedopisane" }) Assert.Contains(words, new string(text));
        var links = pages.SelectMany(p => p.Links).Where(l => l.Url == "https://example.com/pole").ToList();
        Assert.NotEmpty(links);
        Assert.All(links, l => Assert.True(l.Area.Width > 10 && l.Area.Height > 5, l.Area.ToString()));
        // only what is selected in a box
        var story = e.Document.AllStories().First(s => s.Id.Kind == StoryKind.TextBox).Id;
        var part = WordPrinting.Selection(e.Document, package, new DocRange(e.Document.Start(story), e.Document.Start(story).At(4)))!;
        Assert.Equal("Pole", part.Body.Blocks.OfType<Paragraph>().First().Text);
    });

    [Fact]
    public void OnlyTheSelectionWithoutHeaders()
    {
        var (package, document, _) = Rich();
        using var _p = package;
        var (path, p) = document.Paragraphs(StoryId.Body).First(x => x.Paragraph.Text.StartsWith("Plain and"));
        Assert.Null(WordPrinting.Selection(document, package, new DocRange(new DocPosition(StoryId.Body, path, 3))));
        var part = WordPrinting.Selection(document, package, new DocRange(new DocPosition(StoryId.Body, path, 0), new DocPosition(StoryId.Body, path, 14)))!;
        Assert.Equal(p.Text[..14], part.Body.Blocks.OfType<Paragraph>().First().Text);
        Assert.Empty(part.LastSection.Headers);
        Assert.Equal(new DocumentEditor(document, package).SectionAt(new DocPosition(StoryId.Body, path, 0)).PageWidth, part.LastSection.PageWidth);
        Assert.Single(new LayoutEngine(package).Layout(part).Pages);
    }

    private static void Model(Action<DocumentEditor, WordPrintModel, Action> test) => GridHarness.OnUi(() =>
    {
        using var package = Samples.Long(120);
        var editor = new DocumentEditor(WordReader.Read(package), package);
        using var model = new WordPrintModel(editor, new LayoutEngine(package), null, PrintLabels.Polish, 0, "praca.docx");
        test(editor, model, () =>
        {
            for (var i = 0; i < 12000 && model.IsWorking; i++)
            {
                Thread.Sleep(5);
                GridHarness.Pump();
            }
            Assert.False(model.IsWorking);
        });
    });

    private static T Row<T>(PrintModel m, string key) where T : PrintRow => (T)m.Rows.Single(r => r.Key == key);

    [Fact]
    public void PaperAndMarginsAreTriedOnACopyAndKeptAsOneStep() => Model((editor, model, wait) =>
    {
        wait();
        var (before, pages) = (editor.Document, model.Pages.Count);
        Assert.True(pages > 1);
        Row<SegmentsRow>(model, "orientation").Set(1);
        Row<ChoiceRow>(model, "paper").Set("A5");
        wait();
        Assert.Equal((595.3, 419.6), (Math.Round(model.Pages[0].Width, 1), Math.Round(model.Pages[0].Height, 1)));
        Assert.EndsWith("A5 poziomo", model.Summary);
        Assert.True(model.Pages.Count > pages);
        Assert.Same(before, editor.Document);
        model.Keep();
        Assert.NotSame(before, editor.Document);
        Assert.True(editor.Document.LastSection is { PageWidth: 11906, PageHeight: 8391, Landscape: true });
        editor.Undo();
        Assert.Equal(before.LastSection, editor.Document.LastSection);
    });

    [Fact]
    public void OnePageTwoPagesAndRanges() => Model((_, model, wait) =>
    {
        wait();
        var all = model.Pages.Count;
        Row<CheckRow>(model, "two").Set(true);
        Assert.Equal((all + 1) / 2, model.Pages.Count);
        Assert.True(model.Pages[0].Width > model.Pages[0].Height);
        Row<CheckRow>(model, "two").Set(false);
        model.Job = model.Job with { Pages = [1] };
        Assert.Single(model.Chosen);
        Assert.Equal(model.Pages[1].Label, model.Chosen[0].Label);
        Row<ChoiceRow>(model, "what").Set("page");
        Assert.Single(model.Pages);
    });

    [Fact]
    public void NewSettingsWhileOldOnesAreBeingLaidOut() => Model((_, model, wait) =>
    {
        // the answer to the last wish counts, whatever order they come in
        Row<ChoiceRow>(model, "paper").Set("A3");
        Row<ChoiceRow>(model, "paper").Set("A5");
        wait();
        Assert.Contains("A5", model.Summary);
    });
}
