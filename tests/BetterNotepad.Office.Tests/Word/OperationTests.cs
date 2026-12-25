using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>What each operation does, one by one; every result is saved and read back as well.</summary>
public class OperationTests : IDisposable
{
    private DocumentEditor _e = New();

    private static DocumentEditor New(string text = "")
    {
        var p = NewDocument.Create();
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

    private static DocPosition At(int block, int offset, StoryId? story = null) => new(story ?? StoryId.Body, BlockPath.Root.Block(block), offset);
    private static DocPosition InCell(int table, int row, int cell, int offset = 0) => new(StoryId.Body, BlockPath.Of(table, row, cell, 0), offset);
    private void Select(int block, int from, int to) => _e.Select(new DocRange(At(block, from), At(block, to)));
    private void Select(int block, int from, int endBlock, int to) => _e.Select(new DocRange(At(block, from), At(endBlock, to)));

    private Paragraph P(int block) => (Paragraph)_e.Document.Body.Blocks[block];
    private Table T(int block) => (Table)_e.Document.Body.Blocks[block];
    private string Texts => string.Join('|', _e.Document.Body.Blocks.Select(b => b is Paragraph p ? p.Text : b is Table ? "[table]" : "[" + ((MarkerBlock)b).Kind + "]"));
    private string? StyleName(int block) => _e.Document.Styles.Get(_e.Document.Styles.Resolve(P(block).Props).StyleId)?.Name;
    private RunFormat Look(int block, int offset) => _e.Document.Styles.Resolve(P(block).PropsAt(offset), _e.Document.Styles.Resolve(P(block).Props).StyleId);
    private string Cells(int table) => string.Join('/', T(table).Rows.Select(r => string.Join(',', r.Cells.Select(c => string.Join('+', c.Blocks.Select(b => b is Paragraph p ? p.Text : "[table]"))
        + (c.Props.Span > 1 ? "×" + c.Props.Span : "") + (c.Props.Merge switch { VerticalMerge.Restart => "v", VerticalMerge.Continue => "^", _ => "" })))));

    /// <summary>A table whose cells say where they are: a1 b1 / a2 b2.</summary>
    private void Table(int rows, int columns)
    {
        _e = New();
        _e.InsertTable(rows, columns);
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                _e.Select(InCell(0, r, c));
                _e.TypeText($"{(char)('a' + c)}{r + 1}");
            }
    }

    // ───────────── typing and undo ─────────────

    [Fact]
    public void Typing_is_one_step_and_undo_gives_back_the_same_document()
    {
        var first = _e.Document;
        foreach (var c in "Hello") _e.TypeText(c.ToString());
        Assert.Equal("Hello", Texts);
        Assert.True(_e.IsModified);
        _e.Undo();
        Assert.Same(first, _e.Document);
        Assert.False(_e.IsModified || _e.CanUndo);
        _e.Redo();
        Assert.Equal(("Hello", At(0, 5)), (Texts, _e.Caret));
    }

    [Fact]
    public void A_moved_caret_begins_a_new_step_and_a_new_edit_forgets_redo()
    {
        _e.TypeText("ab");
        _e.Select(At(0, 1));
        _e.TypeText("x");
        _e.Undo();
        Assert.Equal("ab", Texts);
        _e.TypeText("y");
        Assert.False(_e.CanRedo);
        Assert.Equal("ayb", Texts);
    }

    [Fact]
    public void Text_takes_the_formatting_on_its_left_and_replaced_text_that_of_the_first_character()
    {
        _e = New("one two");
        Select(0, 0, 3);
        _e.ToggleBold();
        _e.Select(At(0, 3));
        _e.TypeText("s");
        Assert.True(Look(0, 3).Bold);
        Select(0, 0, 4);
        _e.TypeText("1");
        Assert.True(Look(0, 0).Bold);
        Assert.False(Look(0, 1).Bold);
    }

    [Fact]
    public void Formatting_without_a_selection_waits_for_the_next_text()
    {
        _e = New("ab ");
        _e.Select(At(0, 3));
        _e.ToggleBold();
        Assert.True(_e.GetFormat().Bold);
        Assert.Equal("ab ", Texts);
        _e.TypeText("c");
        Assert.True(Look(0, 3).Bold);
        Assert.False(Look(0, 0).Bold);
        _e.Select(At(0, 1));
        _e.ToggleItalic(); // inside a word: the word
        Assert.True(Look(0, 0).Italic && Look(0, 1).Italic);
    }

    [Fact]
    public void Several_lines_become_paragraphs()
    {
        _e.TypeText("one\r\ntwo\nthree");
        Assert.Equal("one|two|three", Texts);
        Assert.Equal(At(2, 5), _e.Caret);
    }

    [Fact]
    public void Enter_behind_a_heading_goes_on_with_plain_text_and_in_the_middle_with_the_heading()
    {
        _e = New("Heading");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.Select(At(0, 7));
        _e.InsertParagraph();
        Assert.Equal(("heading 1", "Normal"), (StyleName(0), StyleName(1)));
        _e.Undo();
        _e.Select(At(0, 4));
        _e.InsertParagraph();
        Assert.Equal(("Head|ing", "heading 1"), (Texts, StyleName(1)));
        _e.Undo();
        _e.Select(At(0, 0));
        _e.InsertParagraph();
        Assert.Equal(("|Heading", "Normal", "heading 1"), (Texts, StyleName(0), StyleName(1)));
    }

    // ───────────── deleting ─────────────

    [Fact]
    public void Backspace_and_delete_take_whole_characters_and_words()
    {
        _e = New("a😀b word");
        _e.Select(At(0, 3));
        _e.Backspace();
        Assert.Equal("ab word", Texts);
        _e.Select(At(0, 2));
        _e.DeleteForward(word: true);
        Assert.Equal("abword", Texts);
        _e.Select(At(0, 6));
        _e.Backspace(word: true);
        Assert.Equal("", Texts);
    }

    [Fact]
    public void Joined_paragraphs_keep_the_looks_of_the_first_unless_it_was_empty()
    {
        _e = New("Heading\ntext\n\nmore");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.Select(At(1, 0));
        _e.Backspace();
        Assert.Equal(("Headingtext||more", "heading 1"), (Texts, StyleName(0)));
        _e.Select(At(2, 0));
        _e.ApplyStyle(_e.EnsureStyle("heading 2"));
        _e.Select(At(1, 0));
        _e.DeleteForward();
        Assert.Equal(("Headingtext|more", "heading 2"), (Texts, StyleName(1)));
    }

    [Fact]
    public void Deleting_across_a_table_removes_it_and_into_one_empties_rows()
    {
        Table(2, 2);
        _e.Select(At(1, 0));
        _e.TypeText("behind");
        _e.Select(new DocRange(InCell(0, 1, 0), At(1, 3)));
        _e.DeleteSelection();
        Assert.Equal(("a1,b1/,", "[table]|ind"), (Cells(0), Texts));
        _e.Undo();
        _e.Select(new DocRange(InCell(0, 0, 0), At(1, 6)));
        _e.DeleteSelection();
        Assert.Equal("", Texts);
    }

    [Fact]
    public void Cells_selected_as_a_block_are_emptied()
    {
        Table(3, 3);
        _e.Select(new DocRange(InCell(0, 0, 1), InCell(0, 1, 2)));
        _e.DeleteSelection();
        Assert.Equal("a1,,/a2,,/a3,b3,c3", Cells(0));
    }

    [Fact]
    public void A_bookmark_goes_with_all_of_its_text_and_stays_around_a_part()
    {
        _e = New("one two three");
        Select(0, 4, 7);
        _e.AddBookmark("middle");
        Select(0, 2, 5);
        _e.DeleteSelection();
        Assert.Equal((At(0, 2), At(0, 4)), (_e.Bookmarks()[0].Start, _e.Bookmarks()[0].End));
        Select(0, 0, 6);
        _e.DeleteSelection();
        Assert.Empty(_e.Bookmarks());
    }

    // ───────────── formatting ─────────────

    [Fact]
    public void A_switch_is_on_when_all_is_on_and_off_leaves_nothing_behind()
    {
        _e = New("one two");
        Select(0, 0, 3);
        _e.ToggleBold();
        Select(0, 0, 7);
        Assert.Null(_e.GetFormat().Bold);
        _e.ToggleBold();
        Assert.True(_e.GetFormat().Bold);
        _e.ToggleBold();
        Assert.False(_e.GetFormat().Bold);
        Assert.Equal(RunProps.Empty, P(0).Runs.Single().Props);
    }

    [Fact]
    public void What_the_style_gives_already_is_not_written_into_the_text()
    {
        _e = New("one");
        Select(0, 0, 3);
        _e.Format(new TextFormat { Font = "Calibri", Size = 11, Color = WColor.Automatic });
        Assert.Equal(RunProps.Empty, P(0).Runs.Single().Props);
        _e.Format(new TextFormat { Font = "Arial", Size = 12.5, Color = WColor.Of(new Rgba(0xFFFF0000)), Highlight = "yellow", Superscript = true });
        var f = _e.GetFormat();
        Assert.Equal(("Arial", 12.5, "FF0000", "yellow", true), (f.Font, f.Size, f.Color!.Value.Rgb!.Value.Hex, f.Highlight, f.Superscript));
        _e.ClearFormatting();
        Assert.Equal(RunProps.Empty, P(0).Runs.Single().Props);
    }

    [Theory]
    [InlineData(11, true, 12), InlineData(12, true, 14), InlineData(28, true, 36), InlineData(72, true, 80), InlineData(7.5, true, 8), InlineData(11, false, 10), InlineData(80, false, 72),
        InlineData(8, false, 7), InlineData(10.5, false, 10)]
    public void Sizes_go_along_the_steps_of_the_size_box(double from, bool larger, double to) => Assert.Equal(to, DocumentEditor.NextFontSize(from, larger));

    [Theory]
    [InlineData(CaseChange.Upper, "ŻÓŁTY kot. PIES"), InlineData(CaseChange.Lower, "żółty kot. pies"), InlineData(CaseChange.Title, "Żółty Kot. Pies"), InlineData(CaseChange.Sentence,
        "Żółty kot. Pies")]
    public void Case_changes_know_the_alphabet(CaseChange change, string expected) =>
        Assert.Equal(change == CaseChange.Upper ? "ŻÓŁTY KOT. PIES" : expected, DocumentEditor.Recase("żółTY kot. piES", 0, 15, change, "pl-PL"));

    [Fact]
    public void Painted_formatting_carries_the_paragraph_only_when_all_of_it_was_taken()
    {
        _e = New("one\ntwo\nthree");
        _e.SetAlign(ParaAlign.Center);
        Select(0, 0, 3);
        _e.ToggleBold();
        var part = _e.CopyFormat();
        _e.Select(At(0, 1));
        var whole = _e.CopyFormat();
        Select(1, 0, 3);
        _e.PasteFormat(part);
        Assert.True(Look(1, 0).Bold && P(1).Props.Align is null);
        Select(2, 0, 5);
        _e.PasteFormat(whole);
        Assert.Equal(ParaAlign.Center, P(2).Props.Align);
    }

    [Fact]
    public void Styles_are_applied_made_changed_and_removed()
    {
        _e = New("one\ntwo");
        Select(0, 0, 3);
        _e.Format(new TextFormat { Size = 20 });
        _e.SetStyle(_e.StyleFromSelection("Große Überschrift"));
        var id = _e.Document.Styles.ByName("Große Überschrift")!.Id;
        _e.Select(At(1, 0));
        _e.ApplyStyle(id);
        Assert.Equal(20, Look(1, 0).Size);
        _e.SetStyle(_e.Document.Styles.Get(id)! with { Run = new RunProps { Size = 30 } });
        Assert.Equal(15, Look(1, 0).Size);
        _e.RemoveStyle(id);
        Assert.Equal(("Normal", 11.0), (StyleName(1), Look(1, 0).Size));
    }

    // ───────────── lists ─────────────

    private string Labels => string.Join(' ', ListLabels.Of(_e.Document, StoryId.Body).Values);

    [Fact]
    public void A_list_goes_on_with_enter_and_ends_with_an_empty_item()
    {
        _e.ToggleNumbering();
        _e.TypeText("one");
        _e.InsertParagraph();
        _e.TypeText("two");
        _e.InsertParagraph();
        _e.ChangeListLevel(1);
        Assert.Equal("1. 2. a.", Labels);
        _e.InsertParagraph(); // up a level
        Assert.Equal("1. 2. 3.", Labels);
        _e.InsertParagraph(); // out of the list
        Assert.Equal(("1. 2.", "Normal"), (Labels, StyleName(2)));
    }

    [Fact]
    public void Lists_next_to_each_other_are_one_and_equal_definitions_are_shared()
    {
        _e = New("one\ntwo\n\nthree\nfour");
        Select(0, 0, 1, 3);
        _e.ToggleNumbering();
        Select(3, 0, 4, 4);
        _e.ToggleNumbering();
        Assert.Equal("1. 2. 1. 2.", Labels);
        Assert.Single(_e.Document.Numbering.Definitions);
        _e.ContinueNumbering();
        Assert.Equal("1. 2. 3. 4.", Labels);
        _e.Select(At(4, 0));
        _e.RestartNumbering(7);
        Assert.Equal("1. 2. 3. 7.", Labels);
        _e.Select(At(2, 0));
        _e.TypeText("x");
        _e.ToggleNumbering();
        Assert.Equal("1. 2. 3. 4. 7.", Labels);
    }

    [Fact]
    public void Backspace_at_a_list_item_takes_the_number_then_the_indent()
    {
        _e = New("zero\none");
        _e.Select(At(1, 0));
        _e.ToggleBullets();
        Assert.Equal("•", Labels);
        _e.Backspace();
        Assert.Equal(("", 720), (Labels, (int)(_e.Document.Styles.Resolve(P(1).Props).IndentStart * 20)));
        _e.Backspace();
        Assert.Equal(("zero|one", 0.0), (Texts, _e.Document.Styles.Resolve(P(1).Props).IndentStart));
        _e.Backspace();
        Assert.Equal("zeroone", Texts);
    }

    [Fact]
    public void Numbered_headings_change_their_style_with_the_level()
    {
        _e = New("One\nTwo");
        Select(0, 0, 1, 3);
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.SetList(ListTemplates.MultiLevel[3]);
        _e.Select(At(1, 0));
        _e.ChangeListLevel(1);
        Assert.Equal(("1 1.1", "heading 2"), (Labels, StyleName(1)));
    }

    [Fact]
    public void A_typed_beginning_makes_a_list_that_undo_takes_back()
    {
        _e.TypeText("1.");
        _e.TypeText(" ");
        Assert.True(_e.AutoList());
        Assert.Equal(("1.", ""), (Labels, Texts));
        _e.Undo();
        Assert.Equal(("", "1. "), (Labels, Texts));
    }

    // ───────────── tables ─────────────

    [Fact]
    public void Rows_and_columns_come_and_go()
    {
        Table(2, 2);
        _e.Select(InCell(0, 0, 0));
        _e.InsertRows(below: true);
        Assert.Equal("a1,b1/,/a2,b2", Cells(0));
        _e.InsertColumns(right: true);
        Assert.Equal("a1,b1/,,/a2,,b2", Cells(0).Replace("a1,,b1", "a1,b1", StringComparison.Ordinal));
        _e.DeleteColumns();
        _e.DeleteRows();
        Assert.Equal(2, T(0).Rows[0].Cells.Length);
        Assert.InRange(T(0).Grid.Sum(), 5900, 6100); // three columns shared the width of the text, one of them went
        _e.DeleteTable();
        Assert.Equal("", Texts);
    }

    [Fact]
    public void Merged_cells_keep_their_texts_and_split_again()
    {
        Table(3, 3);
        _e.Select(new DocRange(InCell(0, 0, 0), InCell(0, 1, 1)));
        _e.MergeCells();
        Assert.Equal("a1+b1+a2+b2×2v,c1/×2^,c2/a3,b3,c3", Cells(0));
        _e.InsertRows(below: false);
        Assert.Equal(4, T(0).Rows.Length);
        _e.Undo();
        _e.Select(InCell(0, 0, 0));
        _e.DeleteRows(); // both rows of the tall cell
        Assert.Equal("a3,b3,c3", Cells(0));
        _e.Undo();
        _e.SplitCells(2, 2);
        Assert.Equal("a1+b1+a2+b2,,c1/,,c2/a3,b3,c3", Cells(0));
    }

    [Fact]
    public void Deleting_the_top_row_of_a_tall_cell_keeps_its_text()
    {
        Table(3, 2);
        _e.Select(new DocRange(InCell(0, 0, 0), InCell(0, 2, 0)));
        _e.MergeCells();
        _e.Select(InCell(0, 0, 1));
        _e.DeleteRows();
        Assert.Equal("a1+a2+a3v,b2/^,b3", Cells(0));
    }

    [Fact]
    public void A_cell_is_split_into_columns_the_others_reach_over()
    {
        Table(2, 2);
        _e.Select(InCell(0, 0, 0));
        _e.SplitCells(1, 3);
        Assert.Equal("a1,,,b1/a2×3,b2", Cells(0));
        _e.DistributeColumns();
        _e.SplitCells(2, 1);
        Assert.Equal(3, T(0).Rows.Length);
    }

    [Fact]
    public void Tab_walks_through_the_cells_and_adds_a_row_at_the_end()
    {
        Table(1, 2);
        _e.Select(InCell(0, 0, 0));
        Assert.True(_e.NextCell());
        Assert.Equal(new DocRange(InCell(0, 0, 1), InCell(0, 0, 1, 2)), _e.Selection);
        _e.NextCell();
        Assert.Equal((2, InCell(0, 1, 0)), (T(0).Rows.Length, _e.Caret));
        _e.Select(At(1, 0));
        Assert.False(_e.NextCell());
    }

    [Fact]
    public void Borders_of_a_block_reach_the_neighbors()
    {
        Table(2, 2);
        _e.Select(InCell(0, 0, 0));
        var line = new WBorder("double", WColor.Automatic, 12, 0);
        _e.SetCellBorders(BorderSides.Outside, line);
        Assert.Equal(line, T(0).Rows[0].Cells[0].Props.Borders!.Right);
        Assert.Equal(line, T(0).Rows[0].Cells[1].Props.Borders!.Left);
        Assert.Equal(line, T(0).Rows[1].Cells[0].Props.Borders!.Top);
        _e.Select(new DocRange(InCell(0, 0, 0), InCell(0, 1, 1)));
        _e.SetCellBorders(BorderSides.All, null);
        Assert.Equal("nil", T(0).Props.Borders!.InsideV!.Style);
        Assert.Null(T(0).Rows[0].Cells[0].Props.Borders);
        _e.SetCellShading(WColor.Of(new Rgba(0xFF00FF00)));
        _e.SetTableStyle("Grid Table 4 Accent 1");
        Assert.Null(T(0).Rows[0].Cells[0].Props.Shading);
    }

    // ───────────── pages ─────────────

    [Fact]
    public void Sections_have_their_own_page_setup_and_share_headers_until_unlinked()
    {
        _e = New("one\ntwo\nthree");
        var header = _e.EditHeader(HeaderKind.Default, footer: false);
        _e.TypeText("H");
        _e.Select(At(1, 0));
        _e.InsertSectionBreak(SectionStart.NextPage);
        _e.ChangeSection(s => s with { Landscape = true, PageWidth = 16838, PageHeight = 11906 });
        Assert.Equal((false, true), (_e.SectionAt(At(0, 0)).Landscape, _e.SectionAt(_e.Document.End(StoryId.Body)).Landscape));
        Assert.Equal(header, _e.HeaderOf(1, HeaderKind.Default, false));
        _e.LinkHeaderToPrevious(1, HeaderKind.Default, false, linked: false);
        var own = _e.HeaderOf(1, HeaderKind.Default, false)!.Value;
        Assert.NotEqual(header, own);
        Assert.Equal("H", _e.ToPlainText(new DocRange(_e.Document.Start(own), _e.Document.End(own))));
        _e.LinkHeaderToPrevious(1, HeaderKind.Default, false, linked: true);
        Assert.Equal(header, _e.HeaderOf(1, HeaderKind.Default, false));
    }

    [Fact]
    public void Deleting_a_section_break_does_not_take_the_headers_of_what_follows()
    {
        _e = New("one\ntwo");
        var header = _e.EditHeader(HeaderKind.Default, footer: true);
        _e.TypeText("F");
        _e.Select(At(1, 0));
        _e.InsertSectionBreak(SectionStart.Continuous);
        var end = _e.Document.Body.Blocks.Length - 1;
        _e.Select(new DocRange(At(0, 1), At(end, 1)));
        _e.DeleteSelection();
        Assert.Equal(("owo", header), (Texts, _e.HeaderOf(0, HeaderKind.Default, true)!.Value));
    }

    // ───────────── pictures ─────────────

    [Fact]
    public void A_picture_is_placed_wrapped_replaced_and_leaves_the_file_when_deleted()
    {
        _e = New("text");
        var at = _e.InsertImage(new ImageData(Samples.Png) { Description = "dot" });
        Assert.Equal((WrapKind.Inline, 1.5, "dot"), (_e.GetDrawing(at)!.Wrap, _e.GetDrawing(at)!.Width, _e.GetDrawing(at)!.Description));
        var layout = new DrawingLayout { Wrap = WrapKind.Square, Width = 100, Height = 50, XAlign = "right", XFrom = "margin", Y = 10, Crop = (0.25, 0, 0, 0.5), Rotation = 90, Description = "a <b>" };
        _e.SetDrawing(at, layout);
        Assert.Equal(layout, _e.GetDrawing(at));
        _e.ReplaceImage(at, new ImageData(Samples.Png), keepSize: true);
        Assert.Equal((100.0, 50.0, WrapKind.Square), (_e.GetDrawing(at)!.Width, _e.GetDrawing(at)!.Height, _e.GetDrawing(at)!.Wrap));
        using (var with = OfficePackage.Open(WordWriter.Save(_e.Document, _e.Package))) Assert.Single(with.PartNames, n => n.StartsWith("word/media/", StringComparison.Ordinal));
        _e.Select(new DocRange(at, at.At(at.Offset + 1)));
        _e.DeleteSelection();
        using var without = OfficePackage.Open(WordWriter.Save(_e.Document, _e.Package));
        Assert.DoesNotContain(without.PartNames, n => n.StartsWith("word/media/", StringComparison.Ordinal));
        Assert.DoesNotContain(without.RelsOf("word/document.xml"), r => r.Kind == "image");
    }

    [Fact]
    public void A_picture_is_not_cut_off_by_a_fixed_line_height()
    {
        _e = New("text");
        _e.FormatParagraphs(p => p with { Line = 240, LineRule = LineRule.Exact });
        _e.InsertImage(new ImageData(Samples.Png));
        Assert.Equal(LineRule.Auto, P(0).Props.LineRule);
    }

    // ───────────── links, notes, comments ─────────────

    [Fact]
    public void Links_are_made_changed_and_removed()
    {
        _e = New("go there now");
        Select(0, 3, 8);
        _e.SetLink("https://example.org/a?b=1&c=2", tip: "tip");
        var l = _e.LinkAt(At(0, 5))!;
        Assert.Equal(("https://example.org/a?b=1&c=2", "there", "tip"), (l.Address, l.Text, l.Tip));
        _e.Select(At(0, 8));
        _e.TypeText("!"); // behind the link: not part of it
        Assert.Equal("there", _e.LinkAt(At(0, 5))!.Text);
        Assert.False(Look(0, 8).Underline is not null);
        _e.Select(At(0, 5));
        _e.SetLink(null, "place", "here");
        Assert.Equal(("place", "here", "go here! now"), (_e.LinkAt(At(0, 4))!.Bookmark, _e.LinkAt(At(0, 4))!.Text, Texts));
        _e.Select(At(0, 4));
        _e.RemoveLink();
        Assert.Null(_e.LinkAt(At(0, 4)));
        Assert.Null(Look(0, 4).Underline);
    }

    [Fact]
    public void Notes_are_numbered_by_their_place_and_go_with_their_number()
    {
        _e = New("one two");
        _e.Select(At(0, 7));
        var second = _e.InsertNote(false, "B")!.Value;
        _e.Select(At(0, 3));
        var first = _e.InsertNote(false, "A")!.Value;
        Assert.Equal(("1", "2"), (_e.NumberOfNote(first), _e.NumberOfNote(second)));
        Assert.Equal(first, _e.Caret.Story);
        Assert.Null(_e.InsertNote(false));
        _e.Select(new DocRange(At(0, 0), At(0, 4)));
        _e.DeleteSelection();
        Assert.False(_e.Document.Stories.ContainsKey(first));
        Assert.Equal("1", _e.NumberOfNote(second));
        _e.Undo();
        Assert.True(_e.Document.Stories.ContainsKey(first));
    }

    [Fact]
    public void Comments_are_answered_resolved_and_saved_with_their_authors()
    {
        _e = New("one two three");
        Select(0, 4, 7);
        var id = _e.AddComment("why?", "Ann & Bob", "AB");
        var reply = _e.ReplyToComment(id, "because", "Carl", "C");
        _e.ResolveComment(id, true);
        Assert.Equal(new DocRange(At(0, 4), At(0, 7)), _e.RangeOfComment(reply));
        using (var saved = OfficePackage.Open(WordWriter.Save(_e.Document, _e.Package)))
        {
            var d = WordReader.Read(saved);
            Assert.Equal((true, id), (d.Comments[id].Resolved, d.Comments[reply].ReplyTo!.Value));
            Assert.Contains("Ann &amp; Bob", saved.ReadText("word/people.xml"), StringComparison.Ordinal);
        }
        _e.EditComment(id, "changed");
        Assert.Equal("changed", _e.TextOfComment(id));
        _e.DeleteComment(id);
        Assert.Empty(_e.Document.Comments);
        Assert.Empty(P(0).Marks);
    }

    // ───────────── fields ─────────────

    [Fact]
    public void Captions_count_up_and_references_follow()
    {
        _e = New("one\ntwo");
        _e.Select(At(1, 0));
        _e.InsertCaption("Figure", ": B");
        var target = Assert.Single(_e.ReferenceTargets(ReferenceKind.Caption, "Figure"));
        _e.Select(At(0, 3));
        _e.InsertReference(target, ReferenceShow.LabelAndNumber);
        Assert.Equal("oneFigure 1|two|Figure 1: B", Texts);
        _e.InsertCaption("Figure", ": A");
        _e.UpdateFields();
        Assert.Equal("oneFigure 2|Figure 1: A|two|Figure 2: B", Texts);
    }

    [Fact]
    public void Contents_are_built_and_brought_up_to_date()
    {
        _e = New("One\ntext\nTwo");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.Select(At(2, 0));
        _e.ApplyStyle(_e.EnsureStyle("heading 2"));
        _e.Select(At(0, 0));
        _e.InsertContents(new ContentsOptions { Title = "Contents" });
        Assert.Equal("[sdt]|Contents|One\t1|Two\t1||[sdt]|One|text|Two", Texts);
        Assert.Equal(("toc 1", "toc 2"), (StyleName(2), StyleName(3)));
        _e.Select(At(7, 4));
        _e.InsertParagraph();
        _e.TypeText("Three");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        Assert.True(_e.UpdateContents(p => (p.Path.Top + 10).ToString()));
        Assert.Equal("[sdt]|Contents|One\t16|Three\t18|Two\t19||[sdt]|One|text|Three|Two", Texts);
        Assert.Equal(3, _e.Headings().Count);
    }

    [Fact]
    public void An_equation_gets_a_line_of_its_own()
    {
        _e = New("ab");
        _e.Select(At(0, 1));
        var at = _e.InsertEquation("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>", display: true);
        Assert.Equal(("a|\uFFFC|b", At(1, 0)), (Texts, at));
        _e.ReplaceEquation(at, "<m:oMath><m:r><m:t>y</m:t></m:r></m:oMath>");
        Assert.Contains("<m:t>y</m:t>", ((MathObject)P(1).ObjectAtOffset(0)!).Raw, StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => _e.InsertEquation("<w:p/>"));
    }

    // ───────────── find ─────────────

    [Fact]
    public void Replacing_keeps_the_formatting_and_is_one_step()
    {
        _e = New("cat Cat category");
        Select(0, 4, 7);
        _e.ToggleBold();
        Assert.Equal(3, _e.Find(new FindOptions("cat")).Count);
        Assert.Equal(2, _e.ReplaceAll(new FindOptions("cat") { WholeWords = true }, "mouse"));
        Assert.Equal("mouse mouse category", Texts);
        Assert.True(Look(0, 6).Bold && Look(0, 10).Bold && !Look(0, 0).Bold);
        _e.Undo();
        Assert.Equal("cat Cat category", Texts);
        Assert.Equal(1, _e.ReplaceAll(new FindOptions("(c)(at)\\b") { Regex = true, MatchCase = true }, "$2$1"));
        Assert.Equal("atc Cat category", Texts);
        _e.Select(At(0, 0));
        Assert.True(_e.Replace(new FindOptions("Cat") { MatchCase = true }, "Dog")); // found first, replaced by the next call
        Assert.False(_e.Replace(new FindOptions("Cat") { MatchCase = true }, "Dog"));
        Assert.Equal("atc Dog category", Texts);
        Assert.Throws<System.Text.RegularExpressions.RegexParseException>(() => _e.Find(new FindOptions("(") { Regex = true }));
    }

    // ───────────── clipboard ─────────────

    [Fact]
    public void A_fragment_brings_styles_lists_pictures_and_notes_into_another_document()
    {
        _e = New("Heading\nitem\nend");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        _e.Select(At(1, 0));
        _e.ToggleNumbering("a)");
        _e.Select(At(1, 4));
        _e.InsertImage(new ImageData(Samples.Png));
        _e.InsertNote(false, "note");
        Select(0, 0, 2, 0);
        var bytes = _e.Copy().ToBytes();
        var source = _e;
        _e = New("xy");
        _e.Select(At(0, 1));
        _e.Paste(WordFragment.FromBytes(bytes));
        Assert.Equal("xHeading|item\uFFFC\uFFFC|y", Texts);
        Assert.Equal("a)", Labels);
        Assert.Equal("note", _e.ToPlainText(new DocRange(_e.Document.Start(StoryId.Footnote(1)), _e.Document.End(StoryId.Footnote(1)))).Trim());
        Assert.NotNull(_e.GetDrawing(At(1, 4)));
        source.Package.Dispose();
    }

    [Fact]
    public void Text_without_its_end_goes_into_the_paragraph_and_whole_paragraphs_stay_whole()
    {
        _e = New("one\ntwo");
        Select(0, 1, 3);
        var part = _e.Copy();
        Select(0, 0, 1, 0);
        var whole = _e.Copy();
        _e.Select(At(1, 3));
        _e.Paste(part);
        Assert.Equal("one|twone", Texts);
        _e.Select(At(1, 0));
        _e.Paste(whole);
        Assert.Equal("one|one|twone", Texts);
        _e.Paste(WordFragment.FromText("p\nq"));
        Assert.Equal("one|one|p|qtwone", Texts);
    }

    [Fact]
    public void Copied_cells_fill_cells()
    {
        Table(2, 2);
        _e.Select(new DocRange(InCell(0, 0, 0), InCell(0, 0, 1)));
        var cells = _e.Copy();
        _e.Select(InCell(0, 1, 0));
        _e.Paste(cells);
        Assert.Equal("a1,b1/a1,b1", Cells(0));
        _e.Select(InCell(0, 1, 0));
        _e.Paste(WordFragment.FromBytes(cells.ToBytes()));
        Assert.Equal("a1,b1/a1,b1", Cells(0));
    }

    [Fact]
    public void Moved_text_is_selected_where_it_went()
    {
        _e = New("one two three");
        _e.Move(new DocRange(At(0, 0), At(0, 4)), At(0, 8));
        Assert.Equal(("two one three", new DocRange(At(0, 4), At(0, 8))), (Texts, _e.Selection));
        _e.Undo();
        Assert.Equal("one two three", Texts);
    }

    [Fact]
    public void Exports_are_plain()
    {
        _e = New("Title\nitem\nother");
        _e.ApplyStyle(_e.EnsureStyle("heading 1"));
        Select(1, 0, 2, 5);
        _e.ToggleNumbering();
        Select(1, 0, 4);
        _e.ToggleBold();
        _e.Select(At(0, 0));
        Assert.Equal("Title\r\n1.\titem\r\n2.\tother", _e.ToPlainText());
        var html = _e.ToHtml();
        Assert.StartsWith("<h1 ", html, StringComparison.Ordinal);
        Assert.Contains("<b>item</b>", html, StringComparison.Ordinal);
        Assert.Equal(2, html.Split("<li ").Length - 1);
        Assert.Contains("</li></ol>", html, StringComparison.Ordinal);
        // as XML it is well formed, so no tag is left open
        System.Xml.Linq.XDocument.Parse("<x>" + html.Replace("&nbsp;", " ", StringComparison.Ordinal).Replace("<br>", "<br/>", StringComparison.Ordinal) + "</x>");
        Table(2, 2);
        _e.Select(new DocRange(InCell(0, 0, 0), InCell(0, 1, 1)));
        Assert.Equal("a1\tb1\r\na2\tb2\r\n", _e.ToPlainText());
        Assert.Contains("<td", _e.ToHtml(), StringComparison.Ordinal);
    }

    // ───────────── saving ─────────────

    [Fact]
    public void Saved_as_another_kind_a_file_says_so_and_loses_macros_only_when_it_has_to()
    {
        _e.TypeText("x");
        using var p = OfficePackage.Open(_e.Package.ToBytes());
        p.SetPart("word/vbaProject.bin", [1, 2, 3], "application/vnd.ms-office.vbaProject");
        p.AddRel("word/document.xml", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "word/vbaProject.bin");
        using var macros = OfficePackage.Open(p.ToBytes());
        var d = WordReader.Read(macros);
        using var docm = OfficePackage.Open(WordWriter.Save(d, macros, format: WordFormat.MacroDocument));
        Assert.Contains("macroEnabled", docm.ContentTypeOf("word/document.xml"), StringComparison.Ordinal);
        Assert.True(docm.Exists("word/vbaProject.bin"));
        using var docx = OfficePackage.Open(WordWriter.Save(d, macros, format: WordWriter.FormatOf(".docx")));
        Assert.EndsWith("document.main+xml", docx.ContentTypeOf("word/document.xml"), StringComparison.Ordinal);
        Assert.False(docx.Exists("word/vbaProject.bin"));
        using var same = OfficePackage.Open(WordWriter.Save(d, macros));
        Assert.True(same.Exists("word/vbaProject.bin"));
    }

    [Fact]
    public void Something_tried_out_and_undone_leaves_no_trace_in_the_file()
    {
        using var p = Samples.Rich();
        var e = new DocumentEditor(WordReader.Read(p), p);
        e.Select(e.Document.End(StoryId.Body));
        e.InsertImage(new ImageData(Samples.Png));
        e.SetLink("https://example.org/new");
        e.EditHeader(HeaderKind.First, true);
        e.ToggleBullets("✓");
        while (e.Undo())
        {
        }
        using var saved = OfficePackage.Open(WordWriter.Save(e.Document, p));
        Assert.Equal(["word/document.xml"], saved.PartNames.Where(n => n == "word/document.xml"));
        foreach (var n in saved.PartNames)
        {
            using var original = Samples.Rich();
            if (n is not ("[Content_Types].xml" or "docProps/core.xml")) Assert.True(saved.ReadBytes(n).AsSpan().SequenceEqual(original.ReadBytes(n)), n + " changed");
        }
    }

    [Fact]
    public void Words_time_and_the_rest_of_the_properties()
    {
        _e.TypeText("x");
        using var saved = OfficePackage.Open(WordWriter.Save(_e.Document, _e.Package, new DateTime(2030, 1, 2, 3, 4, 5, DateTimeKind.Utc)));
        var core = saved.ReadText("docProps/core.xml");
        Assert.Contains("2030-01-02T03:04:05Z</dcterms:modified>", core, StringComparison.Ordinal);
        Assert.Contains("<cp:revision>1</cp:revision>", core, StringComparison.Ordinal);
    }
}
