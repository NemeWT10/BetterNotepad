using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View;
using LineBox = BetterNotepad.Word.Wpf.Layout.LineBox;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>What is easier here than in Word: whole pages, fields that keep themselves right, corrections that can be taken back.</summary>
public class ComfortTests
{
    private const string Lorem = ObjectTests.Lorem;

    private static void Fill(ViewHarness h, params (string Key, object Value)[] values)
    {
        var form = h.View.LastForm!;
        var all = form.Fields.Where(f => f.Key.Length > 0).ToDictionary(f => f.Key, f => (object)(f switch { FormText t => t.Value, FormNumber n => n.Value, FormCheck k => k.Value, FormChoice o => o.Value, _ => "" }));
        foreach (var (k, v) in values)
        {
            Assert.True(all.ContainsKey(k), k);
            all[k] = v;
        }
        Assert.Null(form.Check?.Invoke(all));
        form.Done(all);
        h.Settle();
    }

    [Fact]
    public void The_hyphenation_form_changes_all_its_settings_in_one_step() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem]);
        h.View.RunCommand("word.hyphenation.dialog");
        Fill(h, ("auto", true), ("caps", false), ("limit", 2.0), ("zone", 36.0));
        Assert.True(h.Document.Settings is { AutoHyphenation: true, DoNotHyphenateCaps: true, ConsecutiveHyphenLimit: 2, HyphenationZone: 720 });
        h.View.RunCommand("word.paragraph.dialog");
        Fill(h, ("hyphens", true));
        Assert.True(((Paragraph)h.Document.Body.Blocks[0]).Props.SuppressHyphens);
        h.Editor.Undo();
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
        Assert.Equal(425, h.Document.Settings.HyphenationZone);
    });

    private static string[] Numbers(ViewHarness h) => [.. h.View.Shown!.Pages.Select(p => string.Concat(p.Lines.Where(l => l.Paragraph.Story.Kind is StoryKind.Footer or StoryKind.Header).Select(Drawn)))];

    /// <summary>The line as drawn: fields with their values.</summary>
    private static string Drawn(LineBox l) => string.Concat(l.Paragraph.Shaped.Pieces.Where(p => p.Start < l.End && p.End > l.Start).Select(p => p.Shown?.Text ?? l.Paragraph.Paragraph.Text[Math.Max(p.Start, l.Start)..Math.Min(p.End, l.End)]));

    [Fact]
    public void Numbers_begin_on_the_page_chosen() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([.. Enumerable.Range(0, 60).Select(i => i + " " + Lorem)]);
        var pages = h.View.Status.Pages;
        Assert.True(pages >= 4);
        h.View.RunCommand("word.pagenumber.from");
        Fill(h, ("page", 3.0), ("first", 1.0));
        Assert.Equal(["", "", "1", "2"], Numbers(h)[..4]);
        Assert.Equal(pages, h.View.Status.Pages);
        Assert.Equal(StoryKind.Body, h.Editor.Caret.Story.Kind);
        // asked again it changes what it made
        h.View.RunCommand("word.pagenumber.from");
        Fill(h, ("page", 2.0), ("first", 5.0), ("format", 3));
        Assert.Equal(["", "v", "vi"], Numbers(h)[..3]);
        h.Editor.Undo();
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
    });

    [Fact]
    public void One_page_lies_sideways_and_stands_up_again() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([.. Enumerable.Range(0, 50).Select(i => i + " " + Lorem)]);
        var second = h.View.Shown!.Pages[1];
        h.View.GoTo(ViewHarness.At(second.FirstBlock + 3, 5));
        h.Settle();
        h.View.RunCommand("word.page.turn");
        h.Settle();
        var wide = h.View.Shown!.Pages.Select(p => p.Width > p.Height).ToArray();
        Assert.False(wide[0]);
        Assert.True(wide[1], string.Join(" ", h.View.Shown.Pages.Select(p => $"{p.Width}:{p.FirstBlock}-{p.EndBlock}")) + " was " + second.FirstBlock + "-" + second.EndBlock + " sections " + string.Join(" ", h.Document.Body.Blocks.Select((b, i) => (b as Paragraph)?.Section is { } x ? $"{i}:{x.PageWidth}" : "").Where(x => x.Length > 0)));
        Assert.False(wide[^1]);
        Assert.Equal(1, h.View.Shown.PageOf(h.Editor.Caret));
        h.View.RunCommand("word.page.turn");
        h.Settle();
        Assert.DoesNotContain(h.View.Shown!.Pages, p => p.Width > p.Height);
    });

    [Fact]
    public void An_empty_page_says_what_makes_it_and_goes() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([Lorem, "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", "dalej"]);
        var pages = h.View.Status.Pages;
        Assert.Equal(3, pages);
        h.View.ScrollToPage(1);
        h.Settle();
        Assert.Equal([1], h.View.BlankPages.Keys);
        h.View.RunCommand("word.blankpage.remove");
        h.Settle();
        Assert.Equal(2, h.View.Status.Pages);
        Assert.Empty(h.View.BlankPages);
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
        h.Settle();
        // a page just made by the user is not a question
        h.Editor.Select(h.Document.End(StoryId.Body));
        h.Key(Key.Enter, ModifierKeys.Control);
        h.Settle();
        h.View.ScrollToPage(h.View.Status.Pages - 1);
        h.Settle();
        Assert.DoesNotContain(h.View.Status.Pages - 1, h.View.BlankPages.Keys);
        h.View.GoTo(ViewHarness.At(0, 0));
        h.Settle();
        h.View.ScrollToPage(h.View.Status.Pages - 1);
        h.Settle();
        Assert.Contains(h.View.Status.Pages - 1, h.View.BlankPages.Keys);
    });

    [Fact]
    public void Fields_are_right_before_saving_and_an_unedited_document_stays_so() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Wstęp", "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Pierwszy</w:t></w:r></w:p>", .. Enumerable.Range(0, 30).Select(_ => Lorem), "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Drugi</w:t></w:r></w:p>", Lorem]);
        void Refresh()
        {
            var t = h.View.RefreshFieldsAsync();
            while (!t.IsCompleted) ViewHarness.Pump();
            t.GetAwaiter().GetResult();
            h.Settle();
        }
        Refresh();
        Assert.False(h.Editor.IsModified);
        h.Editor.Select(ViewHarness.At(0, 0));
        h.View.RunCommand("word.toc.insert", "auto1");
        h.Settle();
        // four pages more in front of the second heading
        h.Editor.Select(h.Editor.Find(new FindOptions("Pierwszy"))[^1].End);
        h.Editor.InsertPlainText("\n" + string.Join('\n', Enumerable.Repeat(Lorem, 30)));
        h.Settle();
        var caret = h.Document.ParagraphAt(h.Editor.Caret);
        var steps = h.Editor.UndoKind;
        Refresh();
        Assert.Equal(steps, h.Editor.UndoKind);
        Assert.Same(caret, h.Document.ParagraphAt(h.Editor.Caret));
        var second = h.Editor.Headings().Single(x => x.Text == "Drugi");
        var page = h.View.Shown!.Pages[h.View.Shown.PageOf(second.Position)].NumberText;
        Assert.Contains(h.Document.Body.Blocks.OfType<Paragraph>(), p => p.Text == "Drugi\t" + page);
        var done = h.Document;
        Refresh();
        Assert.Same(done, h.Document);
    });

    [Theory]
    [InlineData("a \"b", "a „b", "a \"b")]
    [InlineData("raz -- dwa", "raz – dwa", "raz -- dwa")]
    [InlineData("- punkt", "punkt", "- punkt")]
    public void A_correction_is_taken_back_alone_also_later(string typed, string corrected, string back) => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([""]);
        h.Type(typed);
        h.Type(" i dalej");
        Assert.Equal(corrected + " i dalej", h.Text(0));
        h.View.RevertCorrection();
        Assert.Equal(back + " i dalej", h.Text(0));
        Assert.Equal(h.Text(0).Length, h.Editor.Caret.Offset);
        Assert.Null(h.Editor.GetFormat().List);
    });

    [Fact]
    public void A_click_on_a_list_number_lights_its_level() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["", "x"]);
        h.Type("1. raz");
        h.Key(Key.Enter);
        h.Type("dwa");
        h.Settle();
        var box = h.View.Shown!.Pages[0].Paragraphs[1];
        h.Click(h.View.Surface.ToSurface(0, new Point(box.LabelBounds.X + 2, box.LabelBounds.Y + 5)));
        Assert.Equal(ViewHarness.At(1, 0), h.Editor.Caret);
        h.View.RunCommand("word.numbering.value");
        Fill(h, ("start", 7.0));
        Assert.Equal("7.", h.View.Shown!.Pages[0].Paragraphs[1].Label);
        Assert.Equal("1.", h.View.Shown!.Pages[0].Paragraphs[0].Label);
    });
}
