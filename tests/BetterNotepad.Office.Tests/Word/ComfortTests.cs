using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>What is easier here than in Word: page numbers, turned pages, empty pages, fields that keep themselves right, pasting that fits in.</summary>
public class ComfortTests : IDisposable
{
    private DocumentEditor _e = New("");

    private static DocumentEditor New(string text)
    {
        var p = NewDocument.Create("pl-PL");
        var e = new DocumentEditor(WordReader.Read(p), p);
        if (text.Length > 0) e.TypeText(text);
        e.Select(e.Document.Start(StoryId.Body));
        return e;
    }

    public void Dispose()
    {
        Invariants.Check(_e.Document);
        Invariants.SavesAndReads(_e.Document, _e.Package);
    }

    private static DocPosition At(int block, int offset = 0) => new(StoryId.Body, BlockPath.Root.Block(block), offset);
    private Paragraph P(int block) => (Paragraph)_e.Document.Body.Blocks[block];
    private string Texts => string.Join('|', _e.Document.Body.Blocks.Select(b => b is Paragraph p ? p.Text.Replace('\f', '↡') + (p.Section is null ? "" : "§") : b is Table ? "[table]" : "[" + ((MarkerBlock)b).Kind + "]"));
    private SectionProps Section(int block) => _e.SectionAt(At(block));
    private string Story(int section, bool footer, HeaderKind kind = HeaderKind.Default) =>
        _e.HeaderOf(section, kind, footer) is { } id ? string.Join('/', _e.Document.Get(id)!.Blocks.OfType<Paragraph>().Select(p => p.Text)) : "none";
    private void Undone(WordDocument before)
    {
        Assert.True(_e.Undo());
        Assert.Same(before, _e.Document);
        Assert.True(_e.Redo());
    }

    // ───────────── page numbers ─────────────

    [Fact]
    public void Numbers_begin_on_a_later_page_and_the_ones_before_show_none()
    {
        _e = New("title");
        _e.Select(At(0, 5));
        _e.InsertPageBreak();
        _e.TypeText("chapter");
        Assert.Equal("title↡|chapter", Texts);
        var before = _e.Document;
        _e.NumberPagesFrom(new PageNumbering(At(1)) { FirstNumber = 1 });
        Undone(before);
        Assert.Equal(("title§|chapter", true), (Texts, P(1).Props.PageBreakBefore)); // the page break is part of the section break now
        Assert.Equal((SectionStart.NextPage, 1), (Section(1).Start, Section(1).PageNumberStart));
        Assert.Equal(("none", "1"), (Story(0, true), Story(1, true)));
        Assert.Equal(At(1, 7), _e.Caret);
        Assert.Equal(new PageNumbering(At(1)) { AlsoOnTitlePage = true }, _e.PageNumbers());
    }

    [Fact]
    public void Numbering_again_changes_what_was_made_and_adds_nothing()
    {
        _e = New("one\ntwo\nthree\nfour");
        _e.NumberPagesFrom(new PageNumbering(At(2)));
        Assert.Equal("one|two§|three|four", Texts);
        _e.NumberPagesFrom(new PageNumbering(At(2)) { FirstNumber = 5, Format = "lowerRoman", Place = NumberPlace.TopRight });
        Assert.Equal("one|two§|three|four", Texts);
        Assert.Equal((5, "lowerRoman"), (Section(2).PageNumberStart, Section(2).PageNumberFormat));
        Assert.Equal(("v", "", NumberPlace.TopRight), (Story(1, false), Story(1, true), _e.PageNumbers()!.Place));
        _e.NumberPagesFrom(new PageNumbering(At(1))); // from an earlier page
        Assert.Equal(("one§|two|three|four", "1"), (Texts, Story(1, true)));
        _e.NumberPagesFrom(new PageNumbering(At(3))); // from a later one
        Assert.Equal("one|two|three§|four", Texts);
        Assert.False(Story(0, true).Contains('1', StringComparison.Ordinal));
        Assert.Equal("1", Story(1, true));
        _e.RemovePageNumbers();
        Assert.Equal(("one|two|three|four", null), (Texts, _e.PageNumbers()));
    }

    [Fact]
    public void The_title_page_counts_but_shows_no_number_and_keeps_its_header()
    {
        _e = New("one");
        _e.EditHeader(HeaderKind.Default, footer: false);
        _e.TypeText("Company");
        _e.NumberPagesFrom(new PageNumbering(At(0)));
        Assert.True(Section(0).TitlePage);
        Assert.Equal(("Company", "Company", "1", false), (Story(0, false), Story(0, false, HeaderKind.First), Story(0, true), _e.PageNumbers()!.AlsoOnTitlePage));
        Assert.DoesNotContain("1", Story(0, true, HeaderKind.First), StringComparison.Ordinal);
        Assert.Null(Section(0).PageNumberStart);
        _e.NumberPagesFrom(new PageNumbering(At(0)) { AlsoOnTitlePage = true });
        Assert.True(_e.PageNumbers()!.AlsoOnTitlePage);
    }

    [Fact]
    public void Other_text_of_a_footer_stays_on_the_pages_without_numbers()
    {
        _e = New("one\ntwo");
        _e.EditHeader(HeaderKind.Default, footer: true);
        _e.TypeText("Company");
        _e.InsertParagraph();
        _e.TypeText("Strona ");
        _e.InsertPageNumber();
        _e.TypeText(" z ");
        _e.InsertPageNumber("NUMPAGES");
        _e.NumberPagesFrom(new PageNumbering(At(1)) { Place = NumberPlace.BottomLeft });
        Assert.Equal(("Company/", "Company/Strona 1 z 1"), (Story(0, true), Story(1, true)));
    }

    /// <summary>A title, contents, three chapters: numbered from the first chapter on, the second one on a wide page. BN_KEEP keeps it.</summary>
    [Fact]
    public void A_whole_document_is_numbered_and_one_page_of_it_turned()
    {
        _e = New("The title\nChapter one\nFirst text.\nChapter two\nWide text.\nChapter three\nLast text.");
        foreach (var i in new[] { 5, 3, 1 })
        {
            _e.Select(At(i));
            _e.ApplyStyle(_e.EnsureStyle("heading 1"));
            _e.FormatParagraphs(p => p with { PageBreakBefore = true });
        }
        _e.Select(At(0));
        _e.ApplyStyle(_e.EnsureStyle("Title"));
        _e.Select(At(0, 9));
        _e.InsertParagraph();
        _e.InsertContents(new ContentsOptions { Title = "Contents" });
        int Chapter(string name) => _e.Document.Body.Blocks.ToList().FindIndex(b => b is Paragraph p && p.Text == name);
        _e.NumberPagesFrom(new PageNumbering(At(Chapter("Chapter one"))) { FirstNumber = 1, Place = NumberPlace.BottomRight });
        _e.TurnPages(new DocRange(At(Chapter("Chapter two")), At(Chapter("Chapter three"))), true);
        var (one, two) = (Chapter("Chapter one"), Chapter("Chapter two"));
        _e.UpdateFields(p => p.Path.Top == one ? "1" : p.Path.Top == two ? "2" : "3");
        Assert.Contains("Chapter one\t1|Chapter two\t2|Chapter three\t3", Texts, StringComparison.Ordinal);
        Assert.Equal(("none", "1", "1", "1"), (Story(0, true), Story(1, true), Story(2, true), Story(3, true)));
        if (Environment.GetEnvironmentVariable("BN_KEEP") is { Length: > 0 } folder) File.WriteAllBytes(Path.Combine(folder, "pages.docx"), WordWriter.Save(_e.Document, _e.Package));
    }

    // ───────────── turned pages ─────────────

    [Fact]
    public void A_page_is_turned_and_back_without_a_trace()
    {
        _e = New("one\ntwo\nthree");
        _e.EditHeader(HeaderKind.Default, footer: false);
        _e.TypeText("H");
        _e.ChangeSection(s => s with { MarginLeft = 1000, MarginRight = 1100, MarginTop = 1200, MarginBottom = 1300 }, wholeDocument: true);
        var before = _e.Document;
        _e.TurnPages(new DocRange(At(1), At(2)), landscape: true);
        Undone(before);
        Assert.Equal("one§|two§|three", Texts);
        var s = Section(1);
        Assert.Equal((true, 16838, 11906, 1200, 1300, 1100, 1000), (s.Landscape, s.PageWidth, s.PageHeight, s.MarginLeft, s.MarginRight, s.MarginTop, s.MarginBottom));
        Assert.False(Section(0).Landscape || Section(2).Landscape);
        Assert.Equal(("H", "H"), (Story(1, false), Story(2, false)));
        _e.TurnPages(new DocRange(At(1), At(2)), landscape: false);
        Assert.Equal("one|two|three", Texts);
        Assert.Equal((1000, 1100, 1200, 1300, "H"), (Section(1).MarginLeft, Section(1).MarginRight, Section(1).MarginTop, Section(1).MarginBottom, Story(0, false)));
    }

    [Fact]
    public void The_last_page_and_a_page_that_begins_inside_a_paragraph_are_turned()
    {
        _e = New("first part second part\nend");
        _e.TurnPages(new DocRange(At(0, 11), _e.Document.End(StoryId.Body)), true);
        Assert.Equal("first part §|second part|end", Texts);
        Assert.True(Section(2).Landscape && !Section(0).Landscape);
        Assert.Equal(0, P(1).Props.IndentFirst);
    }

    [Fact]
    public void Turning_a_page_goes_on_with_the_page_numbers()
    {
        _e = New("one\ntwo\nthree");
        _e.NumberPagesFrom(new PageNumbering(At(0)) { AlsoOnTitlePage = true });
        _e.TurnPages(new DocRange(At(1), At(2)), true);
        Assert.Equal(("1", "1", null, null), (Story(1, true), Story(2, true), Section(1).PageNumberStart, Section(2).PageNumberStart));
        _e.NumberPagesFrom(new PageNumbering(At(1)));
        Assert.True(Section(1).Landscape); // that section was not made for the numbers and stays
        Assert.Equal("one§|two§|three", Texts);
    }

    // ───────────── empty pages ─────────────

    private void Removes(BlankPageCause? cause, BlankPageKind kind, string expected)
    {
        Assert.Equal(kind, cause?.Kind);
        var before = _e.Document;
        Assert.True(_e.RemoveBlankPage(cause!));
        Undone(before);
        Assert.Equal(expected, Texts);
        Assert.False(_e.RemoveBlankPage(cause!)); // it is about an older version
    }

    [Fact]
    public void Two_page_breaks_leave_one()
    {
        _e = New("one\n\ntwo");
        _e.Select(At(0, 3));
        _e.InsertPageBreak();
        _e.InsertPageBreak();
        Assert.Equal("one↡|↡|||two".Replace("|||", "||", StringComparison.Ordinal), Texts.Replace("|||", "||", StringComparison.Ordinal));
        var next = _e.Document.Body.Blocks.Length - 1;
        Removes(_e.FindBlankPageCause(At(1), At(2)), BlankPageKind.PageBreak, "one↡" + string.Concat(Enumerable.Repeat("|", next - 1)) + "two");
    }

    [Fact]
    public void Empty_paragraphs_in_the_middle_and_at_the_end_go()
    {
        _e = New("one\n\n\ntwo\n\n");
        Assert.Null(_e.FindBlankPageCause(At(1), At(4))); // there is text on it
        Removes(_e.FindBlankPageCause(At(4), null), BlankPageKind.EmptyParagraphs, "one|||two");
        Assert.Equal(2, _e.FindBlankPageCause(At(1), At(3))!.Paragraphs);
        Removes(_e.FindBlankPageCause(At(1), At(3)), BlankPageKind.EmptyParagraphs, "one|two");
    }

    [Fact]
    public void The_paragraph_behind_a_table_takes_no_room()
    {
        _e.InsertTable(1, 1);
        Removes(_e.FindBlankPageCause(At(1), null), BlankPageKind.ParagraphAfterTable, "[table]|");
        Assert.Equal((20, LineRule.Exact, 0, 2), (P(1).Props.Line, P(1).Props.LineRule, P(1).Props.SpaceAfter, P(1).MarkProps.Size));
    }

    [Fact]
    public void Section_breaks_on_a_page_of_their_own_move_back()
    {
        _e = New("one\n\ntwo");
        _e.Select(At(2));
        _e.InsertSectionBreak(SectionStart.NextPage);
        // the empty paragraph and the break slipped onto the next page
        Assert.Equal("one||§|two", Texts);
        Removes(_e.FindBlankPageCause(At(1), At(3)), BlankPageKind.SectionBreak, "one§|two");
        _e.ChangeSection(s => s with { Start = SectionStart.OddPage }, wholeDocument: true);
        Removes(_e.FindBlankPageCause(At(1), At(1)), BlankPageKind.SectionBreak, "one§|two");
        Assert.Equal(SectionStart.NextPage, Section(1).Start);
    }

    [Fact]
    public void A_page_break_in_front_of_a_paragraph_that_begins_a_page_is_one_too_many()
    {
        _e = New("one\ntwo");
        _e.Select(At(1));
        _e.FormatParagraphs(p => p with { PageBreakBefore = true });
        _e.Select(At(0, 3));
        _e.InsertPageBreak();
        _e.Select(At(1));
        _e.DeleteForward(); // only the end of the paragraph with the break stands on the page
        Assert.Equal("one↡|two", Texts);
        Removes(_e.FindBlankPageCause(At(0, 4), At(1)), BlankPageKind.PageBreakBefore, "one|two");
    }

    // ───────────── fields ─────────────

    /// <summary>Word worked these fields out itself: with its own page numbers nothing may change.</summary>
    [Fact]
    public void Fields_as_word_left_them_do_not_change()
    {
        foreach (var file in Samples.CorpusFiles)
        {
            using var p = OfficePackage.Open(file);
            var d = WordReader.Read(p);
            var e = new DocumentEditor(d, p);
            var pages = new Dictionary<string, string>();
            foreach (var (_, para) in d.Paragraphs(StoryId.Body))
                for (var i = 0; i < para.Marks.Length; i++)
                    if (para.Marks[i].Mark.FieldType == "PAGEREF" && ParaEdit.Partner(para.Marks, i, 0, para.Marks.Length) is >= 0 and var end)
                        pages[FieldCode.Words(para.Marks[i].Mark.Value!)[1]] = para.Text[para.Marks[i].Offset..para.Marks[end].Offset];
            var byPlace = e.Bookmarks(hidden: true).Where(b => pages.ContainsKey(b.Name)).GroupBy(b => b.Start.Path).ToDictionary(g => g.Key, g => pages[g.First().Name]);
            var update = e.UpdateFields(at => byPlace.GetValueOrDefault(at.Path), always: true);
            if (update.Changed) Invariants.Same(ModelDump.Of(d), ModelDump.Of(e.Document));
            Assert.False(update.Changed || e.IsModified, Path.GetFileName(file));
            Assert.Empty(update.Lost);
        }
    }

    [Fact]
    public void With_other_pages_only_the_numbers_in_words_own_table_of_contents_change()
    {
        if (Samples.CorpusFiles.FirstOrDefault(f => Path.GetFileName(f) == "03-thesis.docx") is not { } file) return;
        using var p = OfficePackage.Open(file);
        var d = WordReader.Read(p);
        var e = new DocumentEditor(d, p);
        Assert.True(e.UpdateFields(_ => "77", always: true).Changed);
        Assert.Equal(d.Body.Blocks.Length, e.Document.Body.Blocks.Length);
        var changed = d.Body.Blocks.Zip(e.Document.Body.Blocks).Where(x => !ReferenceEquals(x.First, x.Second)).Select(x => (Was: (Paragraph)x.First, Now: (Paragraph)x.Second)).ToList();
        Assert.True(changed.Count > 5);
        Assert.All(changed, c =>
        {
            Assert.EndsWith("\t77", c.Now.Text, StringComparison.Ordinal);
            Assert.Equal(c.Was.Text[..c.Was.Text.LastIndexOf('\t')], c.Now.Text[..c.Now.Text.LastIndexOf('\t')]);
            Assert.Equal(c.Was.PropsAt(c.Was.Text.Length - 1), c.Now.PropsAt(c.Now.Text.Length - 1));
        });
        Invariants.SavesAndReads(e.Document, p);
    }

    [Fact]
    public void Updating_at_saving_joins_the_last_step_and_leaves_an_unchanged_document_alone()
    {
        _e = New("One\ntext");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.InsertContents(new ContentsOptions(), _ => "1");
        _e.MarkSaved();
        Assert.False(_e.UpdateFields(_ => "7").Changed);
        Assert.False(_e.IsModified);
        _e.Select(_e.Document.End(StoryId.Body));
        _e.TypeText("!");
        var before = _e.Document;
        Assert.True(_e.UpdateFields(_ => "7").Changed);
        Assert.StartsWith("[sdt]|One\t7|", Texts, StringComparison.Ordinal);
        Assert.Equal(_e.Document.End(StoryId.Body), _e.Caret);
        Assert.False(_e.UpdateFields(_ => "7").Changed);
        _e.Undo();
        Assert.False(_e.IsModified);
        Assert.NotSame(before, _e.Document);
    }

    [Fact]
    public void A_longer_table_of_contents_still_asks_for_the_right_places()
    {
        _e = New("One\ntext\nSee ");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.InsertContents(new ContentsOptions());
        var heading = _e.Headings()[0].Position.Path.Top;
        _e.Select(_e.Document.End(StoryId.Body));
        _e.InsertReference(_e.ReferenceTargets(ReferenceKind.Heading)[0], ReferenceShow.Page);
        _e.InsertParagraph();
        _e.TypeText("Two");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        var asked = new List<int>();
        _e.UpdateFields(p =>
        {
            asked.Add(p.Path.Top);
            return p.Path.Top == heading ? "4" : "9";
        });
        Assert.Equal("[sdt]|One\t4|Two\t9||[sdt]|One|text|See 4|Two", Texts);
        Assert.All(asked, a => Assert.True(a == heading || a == _e.Document.Body.Blocks.Length - 2, $"asked for block {a}"));
    }

    [Fact]
    public void A_lost_reference_keeps_its_text_and_is_reported_and_locked_fields_stay()
    {
        _e = New("Target\nSee ");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.Select(At(1, 4));
        _e.InsertReference(_e.ReferenceTargets(ReferenceKind.Heading)[0], ReferenceShow.Text);
        _e.TypeText(" of ");
        _e.InsertPageNumber("NUMPAGES");
        Assert.Equal("Target|See Target of 1", Texts);
        _e.Select(new DocRange(At(0, 0), At(1, 0)));
        _e.DeleteSelection();
        var update = _e.UpdateFields(_ => "3", pages: 12);
        Assert.Equal(("See Target of 12", "Target"), (Texts, Assert.Single(update.Lost).Text));
        var p = P(0);
        var locked = p.With(marks: [.. p.Marks.Select(m => m.Mark.FieldType == "NUMPAGES" ? new MarkAt(m.Offset, new InlineMark { Kind = m.Mark.Kind, Id = m.Mark.Id, Raw = m.Mark.Raw, Value = m.Mark.Value, Locked = true }) : m)]);
        var e = new DocumentEditor(_e.Document.WithBlock(StoryId.Body, BlockPath.Root.Block(0), locked), _e.Package);
        Assert.False(e.UpdateFields(_ => "3", pages: 99, always: true).Changed);
    }

    // ───────────── captions ─────────────

    [Fact]
    public void A_caption_stays_with_its_picture_and_its_table_also_when_moved()
    {
        _e = New("\n\nend");
        _e.InsertImage(new ImageData(Samples.Png));
        _e.InsertCaption("Rysunek");
        Assert.Equal("\uFFFC|Rysunek 1||end", Texts);
        Assert.True(P(0).Props.KeepNext == true && P(1).Props.KeepNext is null);
        _e.Move(new DocRange(At(1), At(2)), At(0)); // the caption goes above the picture
        Assert.Equal("Rysunek 1|\uFFFC||end", Texts);
        Assert.True(P(0).Props.KeepNext == true && P(1).Props.KeepNext is null);
        _e.Select(At(3));
        _e.InsertTable(2, 1);
        _e.InsertCaption("Tabela");
        var table = Assert.IsType<Table>(_e.Document.Body.Blocks[3]);
        Assert.True(((Paragraph)table.Rows[1].Cells[0].Blocks[0]).Props.KeepNext);
        Assert.Null(((Paragraph)table.Rows[0].Cells[0].Blocks[0]).Props.KeepNext);
    }

    // ───────────── typed text ─────────────

    [Fact]
    public void Short_words_are_bound_but_not_in_links_fields_and_code()
    {
        _e = New("I w domu, a „o tym” (z nim) i kod: i = a b\ni link i");
        _e.Select(new DocRange(At(0, 35), At(0, 42)));
        _e.Format(new TextFormat { Font = "Consolas" });
        _e.Select(new DocRange(At(1, 0), At(1, 6)));
        _e.SetLink("https://example.org");
        var before = _e.Document;
        Assert.Equal(6, _e.BindShortWords("pl"));
        Undone(before);
        Assert.Equal("I~w~domu, a~„o~tym” (z~nim) i~kod: i = a b|i link i", Texts.Replace('\u00A0', '~'));
        Assert.Equal(0, _e.BindShortWords("pl"));
        Assert.Equal(6, _e.ReleaseShortWords("pl"));
        Assert.DoesNotContain('\u00A0', Texts);
        _e = New("I am a man");
        Assert.Equal(2, _e.BindShortWords("en-US"));
        Assert.Equal(0, _e.BindShortWords("de-DE"));
    }

    [Fact]
    public void The_first_undo_takes_back_only_the_automatic_correction()
    {
        foreach (var c in "teh ") _e.TypeText(c.ToString());
        _e.AutoCorrect(new DocRange(At(0, 0), At(0, 3)), "the");
        Assert.Equal(("the ", At(0, 4), EditKind.AutoCorrect), (Texts, _e.Caret, _e.UndoKind));
        _e.TypeText("x");
        _e.Undo();
        Assert.Equal("the ", Texts);
        _e.Undo();
        Assert.Equal(("teh ", At(0, 4)), (Texts, _e.Caret));
        _e.Undo();
        Assert.Equal("", Texts);
    }

    [Fact]
    public void List_numbers_are_restarted_set_and_continued()
    {
        _e = New("a\nb\nc");
        _e.Select(new DocRange(At(0), At(2, 1)));
        _e.ToggleNumbering();
        _e.Select(At(1));
        _e.RestartNumbering();
        Assert.Equal("1. 1. 2.", string.Join(' ', ListLabels.Of(_e.Document, StoryId.Body).Values));
        Assert.True(_e.CanContinueNumbering);
        _e.RestartNumbering(10);
        Assert.Equal("1. 10. 11.", string.Join(' ', ListLabels.Of(_e.Document, StoryId.Body).Values));
        _e.ContinueNumbering();
        Assert.Equal("1. 2. 3.", string.Join(' ', ListLabels.Of(_e.Document, StoryId.Body).Values));
        Assert.False(_e.CanContinueNumbering);
    }

    // ───────────── pasting ─────────────

    /// <summary>A document in other looks: Georgia 16, red, wide spacing.</summary>
    private static WordFragment Foreign()
    {
        var e = New("Heading\nplain bold link\nitem");
        e.ApplyStyle(e.EnsureStyle("heading 2"));
        e.Select(new DocRange(At(1), At(2, 4)));
        e.Format(new TextFormat { Font = "Georgia", Size = 16, Color = WColor.Of(new Rgba(0xFFFF0000)) });
        e.FormatParagraphs(p => p with { SpaceAfter = 600, IndentStart = 700, Align = ParaAlign.Right });
        e.Select(new DocRange(At(1, 6), At(1, 10)));
        e.ToggleBold();
        e.Select(new DocRange(At(1, 11), At(1, 15)));
        e.SetLink("https://example.org");
        e.Select(At(2));
        e.ToggleBullets();
        e.Select(new DocRange(At(0), e.Document.End(StoryId.Body)));
        return WordFragment.FromBytes(e.Copy().ToBytes());
    }

    [Fact]
    public void Pasted_text_looks_like_the_document_and_keeps_what_means_something()
    {
        _e = New("here");
        _e.Select(new DocRange(At(0), At(0, 4)));
        _e.Format(new TextFormat { Font = "Arial", Size = 9 });
        _e.Select(At(0, 4));
        _e.InsertParagraph();
        var before = _e.Document;
        _e.Paste(Foreign());
        Assert.Equal((PasteMode.Match, "here|Heading|plain bold link|item"), (_e.LastPasteMode, Texts));
        Assert.Equal("heading 2", _e.Document.Styles.Get(P(1).Props.Style)!.Name);
        var f = _e.Document.Styles.Resolve(P(2).PropsAt(0), null);
        Assert.Equal(("Arial", 9.0, null, false), (f.Ascii, f.Size, f.Color, f.Bold));
        Assert.True(_e.Document.Styles.Resolve(P(2).PropsAt(7), null).Bold);
        Assert.Equal((null, null, null), (P(2).Props.SpaceAfter, P(2).Props.IndentStart, P(2).Props.Align));
        Assert.Equal("https://example.org", _e.LinkAt(At(2, 12))!.Address);
        Assert.Equal("•", string.Join(' ', ListLabels.Of(_e.Document, StoryId.Body).Values));

        Assert.True(_e.ChangePaste(PasteMode.Keep));
        Assert.Equal(("Georgia", 600), (_e.Document.Styles.Resolve(P(2).PropsAt(0), null).Ascii, P(2).Props.SpaceAfter));
        Assert.True(_e.ChangePaste(PasteMode.TextOnly));
        Assert.Equal("here|Heading|plain bold link|•\titem", Texts);
        _e.Undo();
        Assert.Same(before, _e.Document);
        Assert.False(_e.ChangePaste(PasteMode.Keep));
    }

    [Fact]
    public void Text_pasted_from_the_same_document_keeps_its_looks()
    {
        _e = New("one two");
        _e.Select(new DocRange(At(0), At(0, 3)));
        _e.Format(new TextFormat { Size = 20 });
        var copy = _e.Copy();
        _e.Select(At(0, 7));
        _e.Paste(copy);
        Assert.Equal((PasteMode.Keep, 20.0), (_e.LastPasteMode, _e.Document.Styles.Resolve(P(0).PropsAt(8), null).Size));
    }

    [Fact]
    public void A_wide_table_is_narrowed_to_the_text_with_its_columns_in_proportion()
    {
        var wide = New("");
        wide.InsertTable(2, 3);
        wide.SetColumnWidths(BlockPath.Root.Block(0), [600, 200, 200]);
        wide.Select(new DocRange(At(0) with { Path = BlockPath.Of(0, 0, 0, 0) }, At(0) with { Path = BlockPath.Of(0, 1, 2, 0) }));
        var bytes = wide.Copy().ToBytes();
        _e = New("text");
        _e.Select(At(0, 4));
        _e.Paste(WordFragment.FromBytes(bytes));
        var t = _e.Document.Body.Blocks.OfType<Table>().Single();
        var room = (int)(DocumentEditor.TextWidthOf(_e.Document.LastSection) * 20);
        Assert.InRange(t.Grid.Sum(), room - 5, room + 5);
        Assert.InRange(t.Grid[0] / (double)t.Grid[1], 2.95, 3.05);
        _e.Select(new DocPosition(StoryId.Body, BlockPath.Of(_e.Document.Body.Blocks.IndexOf(t), 0, 1, 0), 0));
        _e.Paste(WordFragment.FromBytes(bytes), PasteMode.Keep); // cells over cells do not fit here: a table in the cell
        Invariants.Check(_e.Document);
    }
}
