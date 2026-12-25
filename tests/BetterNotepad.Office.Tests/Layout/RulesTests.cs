using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using static BetterNotepad.Office.Tests.Layout.Pages;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>Rules of Word's layout, each one measured with small documents in Word. All places in points.</summary>
public sealed class RulesTests
{
    private const double Exact = 0.02;

    private static double Width(string text, double size = 11, string font = "Calibri")
    {
        var f = FontLibrary.Get(font);
        return text.Sum(c => f.Advance(f.GlyphOf(c))) * size;
    }

    // ───────────── breaking lines ─────────────

    [Fact]
    public void A_line_fits_exactly_when_its_design_width_does()
    {
        const string text = "abcdefghijklmnoprst uwxyzabcdefghijklm";
        var spare = (int)Math.Floor((TextWidth - Width(text)) * 20);
        Assert.Single(Of(P(text, $"<w:ind w:right=\"{spare}\"/>")).Pages[0].Lines);
        Assert.Equal(2, Of(P(text, $"<w:ind w:right=\"{spare + 1}\"/>")).Pages[0].Lines.Count);
    }

    /// <summary>Justified text of Word 2013: spaces give up to a quarter, but only when the line without the word would be stretched at least twice as much.</summary>
    [Theory]
    [InlineData(0.20, 12, true)]
    [InlineData(0.24, 12, true)]
    [InlineData(0.27, 12, false)] // more than a quarter
    [InlineData(0.05, 1, true)]
    [InlineData(0.20, 1, false)] // leaving out one letter changes less
    public void Justified_lines_squeeze_their_spaces(double part, int lastWord, bool taken)
    {
        var words = string.Join(' ', Enumerable.Repeat("nnnnnn", 9)) + " " + new string('m', lastWord);
        var space = Width(" ");
        var indent = (int)Math.Round((TextWidth - Width(words) + 9 * space * part) * 20);
        var first = Of(P(words + " and then some more words follow here to make a second line of it", $"<w:ind w:right=\"{indent}\"/><w:jc w:val=\"both\"/>")).Pages[0].Lines[0];
        Assert.Equal(taken, first.ToString().TrimEnd() == words);
        Assert.Equal(TextWidth - indent / 20.0, first.Right - Left, Exact);
        // not in older documents, and not in text aligned left
        Assert.NotEqual(words, Of(P(words + " more", $"<w:ind w:right=\"{indent}\"/><w:jc w:val=\"both\"/>"), compatibility: 14).Pages[0].Lines[0].ToString().TrimEnd());
        Assert.NotEqual(words, Of(P(words + " more", $"<w:ind w:right=\"{indent}\"/>")).Pages[0].Lines[0].ToString().TrimEnd());
    }

    [Theory]
    [InlineData("xxxxxxxxxx-yyyyyyyyyy", "xxxxxxxxxx-")]
    [InlineData("xxxxxxxxxx\u2013yyyyyyyyyy", "xxxxxxxxxx\u2013")]
    [InlineData("xxxxxxxxxx\u2014yyyyyyyyyy", "xxxxxxxxxx\u2014")]
    [InlineData("xxxxxxxxxx-\u00A0yyyyyyyy", "xxxxxxxxxx-\u00A0yyy")] // cut as a last resort: no break before a no-break space
    [InlineData("xxxxxxxxxx/yyyyyyyyyy", "xxxxxxxxxx/yyyy")]
    [InlineData("xxxxxxxxxx yyyyyyyyyy", "xxxxxxxxxx")]
    public void Lines_break_after_spaces_and_dashes_only(string text, string first)
    {
        var indent = (int)((TextWidth - 15.2 * Width("x", 10, "Courier New")) * 20);
        Assert.Equal(first, Of(P(text, $"<w:ind w:right=\"{indent}\"/>", Font("Courier New", 10))).Texts()[0]);
    }

    // ───────────── tabs ─────────────

    [Theory]
    [InlineData("a\tb", "", 36)] // default stops
    [InlineData("a\tb", "<w:tabs><w:tab w:val=\"left\" w:pos=\"1000\"/></w:tabs>", 50)]
    [InlineData("a\tb", "<w:ind w:left=\"1000\" w:hanging=\"1000\"/>", 50)] // the hanging indent is a stop
    [InlineData("a\tb", "<w:tabs><w:tab w:val=\"left\" w:pos=\"700\"/></w:tabs><w:ind w:left=\"1000\" w:hanging=\"1000\"/>", 35)]
    [InlineData("a\tb", "<w:ind w:left=\"-1000\"/>", -36)] // default stops go on left of the margin
    public void Tabs_go_to_the_next_stop(string text, string ppr, double at) => Assert.Equal(Left + at, Of(P(text, ppr)).Pages[0].Lines[0].XOf(2), Exact);

    [Fact]
    public void Right_center_and_decimal_tabs_align_what_follows()
    {
        static LineBox Line(string text, string kind) => Of(P(text, $"<w:tabs><w:tab w:val=\"{kind}\" w:pos=\"3000\"/></w:tabs>")).Pages[0].Lines[0];
        Assert.Equal(Left + 150, Line("a\tright", "right").Right, Exact);
        var c = Line("a\tcentered", "center");
        Assert.Equal(Left + 150, (c.XOf(2) + c.Right) / 2, Exact);
        Assert.Equal(Left + 150, Line("a\t123.45", "decimal").XOf(5), Exact);
    }

    /// <summary>Word 2013: a right tab beyond the margin aligns at the margin; before, it stood where it was set.</summary>
    [Fact]
    public void Right_tabs_beyond_the_margin_come_in()
    {
        const string ppr = "<w:tabs><w:tab w:val=\"right\" w:pos=\"9500\"/></w:tabs>";
        Assert.Equal(Left + TextWidth, Of(P("a\tright", ppr)).Pages[0].Lines[0].Right, Exact);
        Assert.Equal(Left + 475, Of(P("a\tright", ppr), compatibility: 14).Pages[0].Lines[0].Right, Exact);
    }

    // ───────────── line height ─────────────

    [Theory]
    [InlineData("<w:spacing w:line=\"240\" w:lineRule=\"auto\"/>", 0.9521, 1.2207)]
    [InlineData("<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>", 0.9521, 2.4414)] // the extra hangs below
    [InlineData("<w:spacing w:line=\"192\" w:lineRule=\"auto\"/>", 0.7617, 0.97656)] // less than one takes from both
    [InlineData("<w:spacing w:line=\"440\" w:lineRule=\"exact\"/>", 1.6, 2)] // four fifths above the baseline
    [InlineData("<w:spacing w:line=\"440\" w:lineRule=\"atLeast\"/>", 1.7314, 2)] // the extra goes above
    public void Line_spacing(string ppr, double baseline, double height)
    {
        var l = Of(P("A", ppr) + P("B", ppr)).Pages[0].Lines;
        Assert.Equal(Top + baseline * 11, l[0].Baseline, Exact);
        Assert.Equal(height * 11, l[1].Top - l[0].Top, Exact);
    }

    [Fact]
    public void Spaces_and_the_paragraph_mark_do_not_make_a_line_higher()
    {
        string big = Font("Calibri", 30), plain = Font("Calibri", 11);
        Assert.Equal(LineHeight, Of($"<w:p>{R("a", plain)}{R(" ", big)}{R("b", plain)}</w:p>").Pages[0].Lines[0].Height, Exact);
        Assert.Equal(LineHeight, Of($"<w:p><w:pPr><w:rPr>{big}</w:rPr></w:pPr>{R("a", plain)}</w:p>").Pages[0].Lines[0].Height, Exact);
        Assert.Equal(LineHeight * 30 / 11, Of($"<w:p><w:pPr><w:rPr>{big}</w:rPr></w:pPr></w:p>").Pages[0].Lines[0].Height, Exact);
    }

    [Fact]
    public void Superscript_and_small_capitals_round_to_half_points()
    {
        var l = Of($"<w:p>{R("H", "<w:vertAlign w:val=\"superscript\"/>")}{R("h", "<w:smallCaps/>")}</w:p>").Pages[0].Lines[0];
        Assert.Equal(Width("H", 7), l.XOf(1) - l.XOf(0), Exact); // 65 % of 11 = 7.15
        Assert.Equal(Width("H", 9), l.XOf(2) - l.XOf(1), Exact); // 80 % = 8.8
        Assert.Equal(LineHeight, l.Height, Exact);
    }

    [Fact]
    public void The_document_grid_rounds_lines_up_and_centers_text_in_them()
    {
        var l = Of(P("A") + P("B"), Section("<w:docGrid w:type=\"lines\" w:linePitch=\"360\"/>")).Pages[0].Lines;
        Assert.Equal(18, l[1].Top - l[0].Top, Exact);
        Assert.Equal(Top + (18 - LineHeight) / 2 + 0.9521 * 11, l[0].Baseline, Exact);
        // without a type the pitch is only written there
        Assert.Equal(LineHeight, Of(P("A") + P("B"), Section("<w:docGrid w:linePitch=\"360\"/>")).Pages[0].Lines[0].Height, Exact);
    }

    // ───────────── paragraphs ─────────────

    [Fact]
    public void The_larger_of_two_spaces_counts()
    {
        Assert.Equal(LineHeight + 12, Gap(Space(240, 120), Space(240, 120)), Exact);
        Assert.Equal(LineHeight + 6, Gap(Space(240, 120), Space(60, 120)), Exact);
        Assert.Equal(LineHeight + 18, Gap(Space(240, 120), Space(240, 120), "<w:doNotUseHTMLParagraphAutoSpacing/>"), Exact);

        static double Gap(string above, string below, string flags = "")
        {
            var l = Of(P("A", above) + P("B", below), flags: flags).Pages[0].Lines;
            return l[1].Top - l[0].Top;
        }
    }

    /// <summary>"No space between paragraphs of the same style" takes away only the part of the paragraph that has it.</summary>
    [Fact]
    public void Contextual_spacing()
    {
        const string c = "<w:contextualSpacing/>";
        Assert.Equal(LineHeight, Gap(Space(240, 120, c), Space(240, 120, c)), Exact);
        Assert.Equal(LineHeight, Gap(Space(240, 120, c), Space(60, 120)), Exact);
        Assert.Equal(LineHeight + 6, Gap(Space(60, 120), Space(60, 120, c)), Exact);
        Assert.Equal(LineHeight + 9, Gap(Space(60, 120, c), Space(300, 120)), Exact); // 15 − 6

        static double Gap(string above, string below)
        {
            var l = Of(P("A", above) + P("B", below)).Pages[0].Lines;
            return l[1].Top - l[0].Top;
        }
    }

    [Fact]
    public void Space_before_counts_at_the_start_of_the_document_but_not_of_a_page()
    {
        Assert.Equal(Top + 24, Of(P("A", Space(480, 0))).Pages[0].Lines[0].Top, Exact);
        Assert.Equal(Top, Of(Lines(51) + P("X", Space(480, 0))).Pages[1].Lines[0].Top, Exact);
        Assert.Equal(Top, Of(P("A") + P("X", "<w:pageBreakBefore/>" + Space(480, 0))).Pages[1].Lines[0].Top, Exact);
        // a new section keeps what goes beyond the space after the paragraph above
        var section = $"<w:p><w:pPr>{Space(0, 160)}{Section()}</w:pPr>{R("A")}</w:p>";
        Assert.Equal(Top + 24 - 8, Of(section + P("X", Space(480, 0))).Pages[1].Lines[0].Top, Exact);
    }

    // ───────────── pages ─────────────

    [Theory]
    [InlineData(48, 3, 51)]
    [InlineData(48, 4, 50)] // no single last line on the next page
    [InlineData(49, 3, 49)] // three lines cannot be parted
    [InlineData(49, 4, 51)]
    [InlineData(50, 4, 50)] // no single first line left
    public void No_line_of_a_paragraph_stands_alone(int before, int lines, int onFirst) =>
        Assert.Equal(onFirst, Of(Lines(before) + P(string.Join('\n', Enumerable.Range(0, lines).Select(i => "x" + i))) + P("Z")).Pages[0].Lines.Count);

    [Fact]
    public void Paragraphs_kept_together_move_together()
    {
        const string next = "<w:keepNext/>";
        Assert.Equal(48, Of(Lines(48) + P("H", next) + P("B", next) + P("C", next) + P("a\nb\nc\nd")).Pages[0].Lines.Count);
        Assert.Equal(48, Of(Lines(48) + P("a\nb\nc\nd\ne", "<w:keepLines/>")).Pages[0].Lines.Count);
        // a long paragraph kept with the next one is not parted to follow it, only when it does not fit itself
        Assert.Equal(44, Of(Lines(44) + P("a\nb\nc\nd", next) + P("e\nf\ng\nh", "<w:keepLines/>")).Pages[0].Lines.Count);
        Assert.Equal(51, Of(Lines(48) + P("a\nb\nc\nd\ne\nf", next) + P("g")).Pages[0].Lines.Count);
        // everything held together over more than a page: broken where the page is full
        Assert.Equal(51, Of(Lines(80, next)).Pages[0].Lines.Count);
    }

    [Fact]
    public void Extra_line_spacing_hangs_over_the_end_of_a_page_but_not_into_notes()
    {
        Assert.Equal(26, Of(Lines(40, "<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>")).Pages[0].Lines.Count);
        const string note = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";
        var notes = ("footnotes", $"<w:footnote w:id=\"1\">{P("note", rpr: Font("Calibri", 10))}</w:footnote>");
        Assert.Equal(50, Body(Of($"<w:p>{R("a")}{note}</w:p>" + Lines(48) + P("last") + P("next"), parts: notes)));
        Assert.Equal(49, Body(Of($"<w:p>{R("a")}{note}</w:p>" + Lines(48) + P("last", Space(0, 100)) + P("next"), parts: notes)));

        static int Body(DocumentLayout l) => l.Pages[0].Lines.Count(x => x.Paragraph.Story.Kind == StoryKind.Body);
    }

    [Fact]
    public void Notes_stand_at_the_bottom_of_the_page_of_their_reference()
    {
        var l = Of(Lines(60) + $"<w:p>{R("text")}<w:r><w:footnoteReference w:id=\"7\"/></w:r></w:p>", parts: ("footnotes", $"<w:footnote w:id=\"7\"><w:p><w:r><w:footnoteRef/></w:r>{R(" the note")}</w:p></w:footnote>"));
        Assert.DoesNotContain(l.Pages[0].Lines, x => x.Paragraph.Story.Kind == StoryKind.Footnote);
        var note = Assert.Single(l.Pages[1].Lines, x => x.Paragraph.Story == StoryId.Footnote(7));
        Assert.Equal(Top + TextHeight, note.Bottom, Exact);
        Assert.Equal(Width("1", 11), note.XOf(1) - note.XOf(0), Exact); // the first note of the document, whatever its id
    }

    [Fact]
    public void A_long_note_goes_on_on_the_next_page()
    {
        var note = string.Concat(Enumerable.Range(0, 40).Select(i => P("n" + i)));
        var l = Of(Lines(30) + $"<w:p>{R("text")}<w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>" + Lines(30), parts: ("footnotes", $"<w:footnote w:id=\"1\">{note}</w:footnote>"));
        var all = l.Pages.SelectMany(p => p.Lines).Where(x => x.Paragraph.Story.Kind == StoryKind.Footnote).Select(x => x.ToString()).ToArray();
        Assert.Equal(Enumerable.Range(0, 40).Select(i => "n" + i), all);
        Assert.Contains(l.Pages[1].Lines, x => x.Paragraph.Story.Kind == StoryKind.Footnote);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    /// <summary>Since Word 2013 the notes of a page are spread over its columns under one line; before, each column has its own.</summary>
    [Theory]
    [InlineData(15)]
    [InlineData(14)]
    public void Notes_in_columns(int compatibility)
    {
        static string Ref(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        var body = Raw(R("x") + Ref(1) + Ref(2) + Ref(3) + Ref(4)) + Lines(99);
        var l = Of(body, Section("<w:cols w:num=\"2\"/>"), compatibility, parts: ("footnotes", string.Concat(Enumerable.Range(1, 4).Select(i => $"<w:footnote w:id=\"{i}\">{P("n" + i)}</w:footnote>"))));
        double[] left = [.. Enumerable.Range(1, 4).Select(i => l.Line_("n" + i).Left)];
        Assert.Equal(compatibility == 15 ? [left[0], left[0], left[3], left[3]] : Enumerable.Repeat(left[0], 4), left);
        Assert.Equal(compatibility == 15, left[3] > left[0]);
        // both columns of text end above the shared notes; in old documents the second one is full
        int first = l.Pages[0].Lines.Count(q => q.Paragraph.Story.Kind == StoryKind.Body && q.Left < 250), second = l.Pages[0].Lines.Count(q => q.Paragraph.Story.Kind == StoryKind.Body && q.Left > 250);
        Assert.Equal(compatibility == 15, first == second);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    [Fact]
    public void Notes_of_all_sections_on_a_page_share_the_columns_of_the_first_note()
    {
        const string first = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>", second = "<w:r><w:footnoteReference w:id=\"2\"/></w:r>";
        var body = $"<w:p><w:pPr>{Section()}</w:pPr>{R("one")}{first}</w:p><w:p>{R("two")}{second}</w:p>" + Lines(80);
        var l = Of(body, Section("<w:cols w:num=\"2\"/>", "<w:type w:val=\"continuous\"/>"), parts: ("footnotes", $"<w:footnote w:id=\"1\">{P("n1")}</w:footnote><w:footnote w:id=\"2\">{P("n2")}</w:footnote>"));
        LineBox one = l.Line_("n1"), two = l.Line_("n2");
        Assert.Equal(Top + TextHeight, two.Bottom, Exact);
        Assert.Equal(two.Top, one.Bottom, Exact);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    /// <summary>Numbers begin anew on every page, in the text and in the notes; sections have formats of their own.</summary>
    [Fact]
    public void Note_numbers_by_page_and_by_section()
    {
        static string Ref(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        static string Note(int id) => $"<w:footnote w:id=\"{id}\"><w:p><w:r><w:footnoteRef/></w:r>{R(" n" + id)}</w:p></w:footnote>";
        static string Pr(string inner) => $"<w:footnotePr>{inner}</w:footnotePr>";
        var parts = ("footnotes", string.Concat(Enumerable.Range(1, 4).Select(Note)));
        var body = Raw(R("a") + Ref(1)) + Raw(R("b") + Ref(2) + "<w:r><w:br w:type=\"page\"/></w:r>") + Raw(R("c") + Ref(3)) + Raw(R("d") + Ref(4));
        Assert.Equal(["1", "2", "1", "2"], Marks(Of(body, Section(start: Pr("<w:numRestart w:val=\"eachPage\"/>")), parts: parts)));
        // where numbers do not begin anew all notes before count
        var sections = Raw(R("a") + Ref(1)) + $"<w:p><w:pPr>{Section(start: Pr(""))}</w:pPr>{R("b") + Ref(2)}</w:p>"
            + $"<w:p><w:pPr>{Section(start: Pr("<w:numFmt w:val=\"upperRoman\"/><w:numStart w:val=\"4\"/><w:numRestart w:val=\"eachSect\"/>"))}</w:pPr>{R("c") + Ref(3)}</w:p>" + Raw(R("d") + Ref(4));
        Assert.Equal(["1", "2", "IV", "4"], Marks(Of(sections, parts: parts)));

        // what the note itself shows is the number of its reference
        static string[] Marks(DocumentLayout l)
        {
            string[] text = [.. "abcd".Select(c => Shown(l.Line_(c.ToString())))], notes = [.. Enumerable.Range(1, 4).Select(i => Shown(l.Pages.SelectMany(p => p.Lines).First(q => q.Paragraph.Story == StoryId.Footnote(i))))];
            Assert.Equal(text, notes);
            return text;
        }

        static string Shown(LineBox l) => l.Paragraph.Shaped.Pieces.First(q => q.Shown is not null).Shown!.Text;
    }

    [Fact]
    public void Endnotes_going_on_on_the_next_page_stand_below_a_line()
    {
        var parts = ("endnotes", "<w:endnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>"
            + $"<w:endnote w:id=\"1\">{Lines(70)}</w:endnote>");
        var l = Of(Lines(20) + Raw(R("x") + "<w:r><w:endnoteReference w:id=\"1\"/></w:r>"), parts: parts);
        Assert.Equal(2, l.Pages.Count);
        Assert.Equal(l.Line_("x").Bottom + LineHeight, l.Pages[0].Lines.First(q => q.Paragraph.Story.Kind == StoryKind.Endnote).Top, Exact);
        Assert.Equal(Top + LineHeight, l.Pages[1].Lines[0].Top, Exact);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    // ───────────── sections and columns ─────────────

    [Fact]
    public void Columns_before_a_continuous_section_are_made_equally_long()
    {
        var two = $"<w:p><w:pPr>{Section("<w:cols w:num=\"2\" w:space=\"720\"/>")}</w:pPr></w:p>";
        var l = Of(Lines(10) + two + P("below"), Section(start: "<w:type w:val=\"continuous\"/>"));
        Assert.Single(l.Pages);
        Assert.Equal(5, l.Pages[0].Lines.Count(x => x.ToString().StartsWith('L') && x.Left < 200));
        Assert.Equal(Top + 5 * LineHeight, l.Line_("below").Top, Exact); // the empty paragraph with the section takes no room
    }

    /// <summary>The spacing of a last line may hang over the edge of a column; that must not end the search for the shortest columns, wherever on the page they begin.</summary>
    [Fact]
    public void Columns_are_equally_long_wherever_they_begin()
    {
        const string wide = "<w:spacing w:line=\"360\" w:lineRule=\"auto\" w:after=\"0\"/>";
        var two = $"<w:p><w:pPr>{Section("<w:cols w:num=\"2\" w:space=\"720\"/>", "<w:type w:val=\"continuous\"/>")}</w:pPr></w:p>";
        for (var above = 1; above <= 25; above++)
        {
            var before = string.Concat(Enumerable.Range(0, above).Select(i => P("above", $"<w:spacing w:after=\"{i * 7}\"/>")));
            var l = Of(before + $"<w:p><w:pPr>{Section("")}</w:pPr></w:p>" + string.Concat(Enumerable.Range(0, 10).Select(i => P("L" + i, wide))) + two + P("below"), Section(start: "<w:type w:val=\"continuous\"/>"));
            Assert.Equal((above, 5), (above, l.Pages[0].Lines.Count(x => x.ToString().StartsWith('L') && x.Left < 200)));
        }
    }

    /// <summary>The rest of a paragraph that goes on in a column of another width gets lines of its own.</summary>
    [Fact]
    public void Nothing_is_lost_between_columns_of_different_width()
    {
        var cols = "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"2000\" w:space=\"500\"/><w:col w:w=\"6500\"/></w:cols>";
        var words = string.Join(' ', Enumerable.Range(0, 900).Select(i => "word" + i));
        var l = Of(P(words), Section(cols));
        Assert.Equal(words, string.Concat(l.Pages.SelectMany(p => p.Lines)));
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    [Fact]
    public void A_tall_header_pushes_the_text_down_unless_the_margin_is_exact()
    {
        var header = ("header1", string.Concat(Enumerable.Range(0, 8).Select(i => P("h" + i))));
        const string reference = "<w:headerReference w:type=\"default\" r:id=\"r_header1\"/>";
        Assert.Equal(35.4 + 8 * LineHeight, Of(P("A"), Section(start: reference), parts: header).Line_("A").Top, Exact);
        Assert.Equal(72, Of(P("A"), Section(start: reference).Replace("w:top=\"1440\"", "w:top=\"-1440\"", StringComparison.Ordinal), parts: header).Line_("A").Top, Exact);
    }

    /// <summary>The empty paragraph that carries a section break has no height, but the spacing around it is not taken together.</summary>
    [Theory]
    [InlineData(0, 20)]
    [InlineData(10, 10)]
    public void An_empty_section_paragraph_separates_the_spacing(int after, double gap)
    {
        static string S(int before, int after) => $"<w:spacing w:before=\"{before * 20}\" w:after=\"{after * 20}\"/>";
        var l = Of(P("title", S(0, 8)) + $"<w:p><w:pPr>{S(0, after)}{Section()}</w:pPr></w:p>" + P("heading", S(12, 0)) + P("x"), Section("<w:cols w:num=\"2\"/>", "<w:type w:val=\"continuous\"/>"));
        Assert.Equal(l.Line_("title").Bottom + gap, l.Line_("heading").Top, Exact);
    }

    /// <summary>At the top of a further column the space before counts when the columns begin below other text, not at the top of a page.</summary>
    [Theory]
    [InlineData("continuous", 4)]
    [InlineData("nextPage", 0)]
    public void Space_before_at_the_top_of_the_second_column(string start, double gap)
    {
        const string after = "<w:spacing w:after=\"160\"/>";
        var title = $"<w:p><w:pPr>{after}{Section()}</w:pPr>{R("title")}</w:p>";
        var l = Of(title + P("a", after) + Raw(R("b\v"), after) + P("heading", "<w:spacing w:before=\"240\"/>"), Section("<w:cols w:num=\"2\"/>", $"<w:type w:val=\"{start}\"/>"));
        LineBox first = l.Line_("a"), heading = l.Line_("heading");
        Assert.True(heading.Left > first.Left + 100);
        // the mark of the paragraph with the column break stands at the top, the heading under it
        Assert.Equal(first.Top + LineHeight + 8 + 4, heading.Top, Exact);
        l = Of(title + Lines(start == "continuous" ? 50 : 51) + P("heading", "<w:spacing w:before=\"240\"/>"), Section("<w:cols w:num=\"2\"/>", $"<w:type w:val=\"{start}\"/>"));
        first = l.Line_("L0");
        Assert.Equal(first.Top + (gap > 0 ? 12 : 0), l.Line_("heading").Top, Exact);
    }

    /// <summary>A drawing with text above and below pushes only the columns it reaches into.</summary>
    [Fact]
    public void Top_and_bottom_in_columns()
    {
        var l = Of(Raw(R("x ") + Anchor(100, 60, 10, 0, "<wp:wrapTopAndBottom/>")) + Lines(100), Section("<w:cols w:num=\"2\"/>"));
        Assert.Equal(Top + 60, l.Line_("x").Top, Exact);
        Assert.Equal(Top, l.Pages[0].Lines.First(q => q.Left > 280).Top, Exact);
    }

    [Fact]
    public void A_section_for_an_odd_page_leaves_an_empty_page_in_front()
    {
        string End(string start) => $"<w:p><w:pPr>{Section(start: start)}</w:pPr>{R("end")}</w:p>";
        var l = Of(P("one") + End("") + P("two") + End("<w:type w:val=\"oddPage\"/>") + P("three"), Section(start: "<w:type w:val=\"evenPage\"/>"));
        Assert.Equal(["one", "", "two", "three"], l.Pages.Select(p => p.Lines.Count == 0 ? "" : p.Lines[0].ToString()));
        Assert.Equal([1, 2, 3, 4], l.Pages.Select(p => p.Number));
    }

    [Fact]
    public void Pages_aligned_in_the_middle_at_the_end_and_justified()
    {
        double free = TextHeight - 3 * LineHeight;
        Assert.Equal(Top + free / 2, Of(Lines(3), Section("<w:vAlign w:val=\"center\"/>")).Pages[0].Lines[0].Top, 0.1);
        Assert.Equal(Top + free, Of(Lines(3), Section("<w:vAlign w:val=\"bottom\"/>")).Pages[0].Lines[0].Top, 0.1);
        Assert.Equal([Top, Top + LineHeight + free / 2, Top + 2 * LineHeight + free], Of(Lines(3), Section("<w:vAlign w:val=\"both\"/>")).Pages[0].Lines.Select(l => l.Top), (a, b) => Math.Abs(a - b) < 0.1);
    }

    /// <summary>w:start counts from zero; every fifth line shows its number, all are counted.</summary>
    [Fact]
    public void Line_numbers()
    {
        var n = Of(Lines(12) + P("x", "<w:suppressLineNumbers/>") + P("y"), Section("<w:lnNumType w:countBy=\"5\" w:start=\"4\" w:distance=\"400\"/>")).Pages[0];
        Assert.Equal(["5", "10", "15"], n.Numbers.Select(x => x.Text));
        Assert.Equal(n.Lines[0].Baseline, n.Numbers[0].Baseline);
        Assert.Equal(Left - 20, n.Numbers[0].Right, Exact);
    }

    [Fact]
    public void Page_fields_show_their_page()
    {
        const string field = "<w:p><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:t xml:space=\"preserve\"> of </w:t></w:r><w:fldSimple w:instr=\" NUMPAGES \"/></w:p>";
        var l = Of(Lines(120), Section(start: "<w:footerReference w:type=\"default\" r:id=\"r_footer1\"/>", more: "<w:pgNumType w:fmt=\"lowerRoman\" w:start=\"4\"/>"), parts: ("footer1", field));
        Assert.Equal(["iv", "v", "vi"], l.Pages.Select(p => p.NumberText));
        foreach (var p in l.Pages)
        {
            var shown = p.Lines.Where(x => x.Paragraph.Story.Kind == StoryKind.Footer).SelectMany(x => x.Paragraph.Shaped.Pieces).Where(x => x.Shown is not null).Select(x => x.Shown!.Text);
            Assert.Equal([p.NumberText, "3"], shown);
        }
    }

    /// <summary>Only a field without any result gets one when it is read; a number that is there stays as it is.</summary>
    [Theory]
    [InlineData("<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>7</w:t></w:r></w:fldSimple>", "a7b")]
    [InlineData("<w:fldSimple w:instr=\" PAGE \"/>", "a1b")]
    [InlineData("<w:fldSimple w:instr=\" DATE \"/>", "ab")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", "a1b")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", "a12b")]
    public void Fields_keep_the_result_they_have(string field, string text)
    {
        using var p = Pack($"<w:p>{R("a")}{field}{R("b")}</w:p>");
        Assert.Equal(text, ((Paragraph)BetterNotepad.Word.Reading.WordReader.Read(p).Body.Blocks[0]).Text);
    }

    /// <summary>Centered on a grid of 15.6 pt, with 1.5 lines: the gap under the last line hangs over the end of the page.</summary>
    [Fact]
    public void Only_the_text_of_the_last_grid_line_has_to_fit()
    {
        var l = Of(Lines(60, "<w:spacing w:line=\"360\" w:lineRule=\"auto\"/>"), Section("<w:docGrid w:type=\"lines\" w:linePitch=\"312\"/>"));
        var last = l.Pages[0].Lines[^1];
        Assert.Equal(30, l.Pages[0].Lines.Count);
        Assert.Equal(23.4, last.Height, Exact);
        Assert.True(last.Bottom > Top + TextHeight && last.Baseline + 2.97 <= Top + TextHeight);
    }

    /// <summary>The place of a drawing is kept once it is found: what it pushes down does not take it along, and every column flows around it.</summary>
    [Fact]
    public void Drawings_reach_into_other_columns_and_push_the_paragraph_above()
    {
        var wide = Of(Raw(Anchor(150, 60, 140, 30) + R(Words(60))) + string.Concat(Enumerable.Repeat(P(Words(60)), 12)), Section("<w:cols w:num=\"2\" w:space=\"708\"/>"));
        var page = wide.Pages[0];
        var drawing = page.Floats[0].Bounds;
        Assert.True(drawing.Right > page.Columns[1].Left);
        Assert.DoesNotContain(page.Lines, l => l.Top < drawing.Bottom - 0.1 && l.Bottom > drawing.Top + 0.1 && l.Left < drawing.Right - 0.1 && l.Right > drawing.Left + 0.1);
        // a drawing whose distance reaches into the line above moves that line under it and stays itself
        var above = Of(P("a") + Raw(R("b") + Anchor(200, 50, 20, 0, "<wp:wrapTopAndBottom/>", 6)));
        Assert.Equal(Top + LineHeight, above.Pages[0].Floats[0].Bounds.Top, Exact);
        Assert.Equal(above.Pages[0].Floats[0].Bounds.Bottom + 6, above.Line_("a").Top, Exact);
    }

    /// <summary>Below a drawing across the whole width a paragraph begins with its space before it.</summary>
    [Theory]
    [InlineData(0, 40)]
    [InlineData(0, 4)]
    [InlineData(5, 20)]
    public void The_space_before_counts_below_a_drawing(double y, double height)
    {
        var l = Of(P("a") + Raw(R("b") + Anchor(100, height, 0, y, "<wp:wrapTopAndBottom/>"), "<w:spacing w:before=\"240\"/>"));
        Assert.Equal(Top + LineHeight + y + height + 12, l.Line_("b").Top, Exact);
    }

    // ───────────── tables ─────────────

    /// <summary>Columns of a table from right to left begin at the right margin.</summary>
    [Fact]
    public void Tables_from_right_to_left()
    {
        static string Cell(string text, int width) => $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/></w:tcPr>{P(text)}</w:tc>";
        var l = Of($"<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{Cell("a", 1000)}{Cell("b", 3000)}</w:tr></w:tbl>" + P());
        var cells = l.Pages[0].Tables[0].Rows[0].Cells;
        Assert.Equal([Left + TextWidth - 50, Left + TextWidth - 200], cells.Select(c => c.Bounds.Left), (a, b) => Math.Abs(a - b) < 0.1);
        Assert.Equal([50, 150], cells.Select(c => c.Bounds.Width), (a, b) => Math.Abs(a - b) < 0.1);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
    }

    [Fact]
    public void A_paragraph_hidden_with_its_mark_takes_no_room()
    {
        const string hidden = "<w:vanish/>";
        var l = Of(P("a") + P("secret", rpr: hidden) + P("b") + $"<w:p>{R("only the text", hidden)}</w:p>" + P("c"));
        Assert.Equal(l.Line_("a").Bottom, l.Line_("b").Top, Exact);
        Assert.Equal(l.Line_("b").Bottom + LineHeight, l.Line_("c").Top, Exact);
    }

    /// <summary>Endnotes of a section stand behind its text when the document says so, before the next section.</summary>
    [Fact]
    public void Endnotes_at_the_end_of_each_section()
    {
        static string Ref(int id) => $"<w:r><w:endnoteReference w:id=\"{id}\"/></w:r>";
        var body = Raw(R("one") + Ref(1)) + $"<w:p><w:pPr>{Section()}</w:pPr>{R("two")}</w:p>" + Raw(R("three") + Ref(2)) + P("four");
        var parts = ("endnotes", $"<w:endnote w:id=\"1\">{P("n1")}</w:endnote><w:endnote w:id=\"2\">{P("n2")}</w:endnote>");
        string[] Order(string settings) => Of(body, Section(start: "<w:type w:val=\"continuous\"/>"), settings: settings, parts: parts).Texts();
        Assert.Equal(["one\uFFFC", "two", "n1", "three\uFFFC", "four", "n2"], Order("<w:endnotePr><w:pos w:val=\"sectEnd\"/></w:endnotePr>"));
        Assert.Equal(["one\uFFFC", "two", "three\uFFFC", "four", "n1", "n2"], Order(""));
    }

    /// <summary>All rows marked as header behind the first one look like it; bands begin below them.</summary>
    [Fact]
    public void Header_rows_all_look_like_the_first_row()
    {
        static string Row(string mark) => $"<w:tr><w:trPr>{mark}</w:trPr><w:tc>{P("c")}</w:tc></w:tr>";
        const string look = "<w:tblLook w:val=\"04A0\"/>", head = "<w:tblHeader/>";
        const string style = "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/><w:tblStylePr w:type=\"firstRow\"><w:tcPr><w:shd w:val=\"clear\" w:fill=\"FF0000\"/></w:tcPr></w:tblStylePr>"
            + "<w:tblStylePr w:type=\"band1Horz\"><w:tcPr><w:shd w:val=\"clear\" w:fill=\"00FF00\"/></w:tcPr></w:tblStylePr></w:style>";
        var l = Of($"<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/>{look}</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{Row("")}{Row(head)}{Row("")}{Row(head)}{Row("")}</w:tbl>" + P(), styles: style);
        Assert.Equal(["FFFF0000", "FFFF0000", "FF00FF00", null, "FF00FF00"], l.Pages[0].Tables[0].Placed.Plan.Cells.Select(r => r[0].Fill is { } f ? $"{f.A:X2}{f.R:X2}{f.G:X2}{f.B:X2}" : null));
    }

    /// <summary>The place of a table outside of the flow is that of its outer line; one that does not fit goes to the next page with the text behind it.</summary>
    [Fact]
    public void Floating_tables()
    {
        const string table = "<w:tbl><w:tblPr><w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\" w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpX=\"1\" w:tblpY=\"60\"/><w:tblW w:w=\"2000\" w:type=\"dxa\"/>"
            + "<w:tblBorders><w:left w:val=\"single\" w:sz=\"24\"/><w:right w:val=\"single\" w:sz=\"24\"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>";
        var l = Of(P("a", "<w:spacing w:after=\"160\"/>") + table + P("t") + "</w:tc></w:tr></w:tbl>" + P(Words(80)));
        var box = l.Pages[0].Tables[0].Bounds;
        Assert.Equal(Top + LineHeight + 8 + 3, box.Top, Exact);
        Assert.Equal(Left + 0.05 + 1.5, box.Left, Exact);
        Assert.Equal(box.Right + 1.5 + 9, l.Line_("alpha").Left, Exact);
        l = Of(Lines(51) + table + P("t") + P("t") + "</w:tc></w:tr></w:tbl>" + P("behind"));
        Assert.Empty(l.Pages[0].Tables);
        Assert.Equal(51, l.Pages[0].Lines.Count);
        Assert.Single(l.Pages[1].Tables);
    }

    [Fact]
    public void The_edge_of_a_table_stands_on_the_margin_since_Word_2013_and_the_text_before()
    {
        string[][] rows = [["a", "b"]];
        var now = Of(Table(rows, [3000, 3000], Borders) + P()).Pages[0];
        Assert.Equal(Left + 0.25, now.Tables[0].ColumnEdges[0], Exact);
        Assert.Equal(Left + 0.25 + 5.4, now.Lines[0].Left, Exact);
        Assert.Equal(Left, Of(Table(rows, [3000, 3000], Borders) + P(), compatibility: 14).Pages[0].Lines[0].Left, Exact);
    }

    [Fact]
    public void Row_heights()
    {
        string Height(int v, string rule) => $"<w:trHeight w:val=\"{v}\" w:hRule=\"{rule}\"/>";
        var r = Of(Table([["a"], ["b"], ["c"], ["d"]], [3000], Borders, i => i switch { 1 => Height(600, "atLeast"), 2 => Height(600, "exact"), 3 => Height(100, "exact"), _ => "" }) + P()).Pages[0].Tables[0].Rows;
        Assert.Equal([LineHeight + 0.5, 30.5, 30, 5], r.Select(x => Math.Round(x.Bottom - x.Top, 2)), (a, b) => Math.Abs(a - b) < 0.02);
    }

    [Fact]
    public void Columns_fit_between_the_longest_word_and_the_longest_line()
    {
        const string text = "Lorem ipsum dolor sit amet consectetur adipiscing elit";
        const string auto = "<w:tblW w:w=\"0\" w:type=\"auto\"/>";
        string body = "<w:tbl><w:tblPr>" + auto + Borders + "</w:tblPr><w:tblGrid><w:gridCol w:w=\"100\"/><w:gridCol w:w=\"100\"/><w:gridCol w:w=\"100\"/></w:tblGrid><w:tr>"
            + string.Concat(new[] { "one", text, $"{text} {text} {text}" }.Select(t => $"<w:tc><w:tcPr><w:tcW w:w=\"0\" w:type=\"auto\"/></w:tcPr>{P(t)}</w:tc>")) + "</w:tr></w:tbl>" + P();
        var e = Of(body).Pages[0].Tables[0].ColumnEdges;
        Assert.Equal(27.87, e[1] - e[0], 0.15);
        Assert.Equal(128.4, e[2] - e[1], 0.3);
        Assert.Equal(TextWidth - 0.5, e[3] - e[0], Exact);
    }

    [Fact]
    public void Header_rows_come_again_and_rows_are_cut_at_the_page_end()
    {
        var rows = new[] { new[] { "head" } }.Concat(Enumerable.Range(0, 45).Select(i => new[] { P($"r{i}a") + P($"r{i}b") + P($"r{i}c") })).ToArray();
        var l = Of(Table(rows, [5000], Borders, i => i == 0 ? "<w:tblHeader/>" : "") + P());
        Assert.Equal(3, l.Pages.Count);
        foreach (var p in l.Pages) Assert.Equal("head", p.Lines[0].ToString());
        Assert.True(l.Pages[1].Tables[0].Rows[0].Repeated && l.Pages[1].Lines[0].Paragraph.Repeated);
        Assert.Contains(l.Pages[0].Tables[0].Rows, r => !r.HasEnd);
        Assert.Empty(OfficeCompare.LayoutCheck.Problems(l));
        // not to be cut: the row goes to the next page as a whole
        var whole = Of(Table(rows, [5000], Borders, i => i == 0 ? "<w:tblHeader/>" : "<w:cantSplit/>") + P());
        Assert.All(whole.Pages.SelectMany(p => p.Tables[0].Rows), r => Assert.True(r.HasEnd));
    }

    [Fact]
    public void The_empty_paragraph_after_a_nested_table_takes_no_room()
    {
        var inner = Table([["x"]], [2000], Borders) + P();
        Assert.Equal(LineHeight + 1.5, Of(Table([[inner]], [5000], Borders) + P()).Pages[0].Tables[0].Rows[0] is var r ? r.Bottom - r.Top : 0, Exact);
    }

    // ───────────── text in boxes ─────────────

    private const string Marks = "<w:p><w:r><w:t>L</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>R</w:t></w:r></w:p>";

    /// <summary>Left, top, right and bottom distance of the text to the edges of a box of 120 x 80 points.</summary>
    private static double[] Edges(string drawing)
    {
        using var p = Pack(Raw(drawing));
        var page = Of(p).Pages[0];
        var lines = page.AllLines.Where(l => l.Paragraph.Story.Kind == StoryKind.TextBox).ToList();
        Assert.Equal(["L", "R"], lines.Select(l => l.ToString()));
        var box = page.Floats[0].Bounds;
        return [lines[0].Left - box.Left, lines[0].Top - box.Top, box.Right - lines[1].Right, box.Bottom - lines[1].Bottom];
    }

    private static string Box(string shape, double outline, string body) => Anchor(120, 80, 100, 50, "<wp:wrapNone/>").Replace("prst=\"rect\"", $"prst=\"{shape}\"", StringComparison.Ordinal)
        .Replace("</a:prstGeom>", "</a:prstGeom><a:ln" + (outline > 0 ? $" w=\"{outline * 12700}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln>" : "><a:noFill/></a:ln>"), StringComparison.Ordinal)
        .Replace("<wps:bodyPr/>", $"<wps:txbx><w:txbxContent>{Marks}</w:txbxContent></wps:txbx>{body}", StringComparison.Ordinal);

    /// <summary>Word keeps the text off half of the outline on every side, in every shape and for every anchor (measured with outlines up to 6 pt).</summary>
    [Theory]
    [InlineData("rect", "t")]
    [InlineData("rect", "b")]
    [InlineData("roundRect", "t")]
    [InlineData("ellipse", "t")]
    [InlineData("triangle", "t")]
    public void Text_in_a_box_keeps_off_the_inner_half_of_its_outline(string shape, string anchor)
    {
        var body = $"<wps:bodyPr anchor=\"{anchor}\"/>";
        var none = Edges(Box(shape, 0, body));
        if (shape == "rect") Assert.Equal(7.2, none[0], Exact);
        foreach (var outline in new[] { 0.5, 3, 6 })
        {
            var some = Edges(Box(shape, outline, body));
            Assert.Equal(none[0] + outline / 2, some[0], Exact);
            Assert.Equal(none[2] + outline / 2, some[2], Exact);
            var (near, far) = anchor == "t" ? (1, 3) : (3, 1);
            Assert.Equal(none[near] + outline / 2, some[near], Exact);
            Assert.Equal(none[far] - outline / 2, some[far], Exact);
        }
    }

    [Fact]
    public void Text_in_a_box_of_the_old_kind_does_so_too()
    {
        static string Old(string tag, string line) => $"<w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><{tag} id=\"b\" style=\"position:absolute;margin-left:50pt;margin-top:20pt;width:120pt;height:80pt;z-index:2\" {line}><v:textbox><w:txbxContent>{Marks}</w:txbxContent></v:textbox></{tag}></w:pict></w:r>";
        double[] none = Edges(Old("v:rect", "stroked=\"f\"")), some = Edges(Old("v:rect", "strokeweight=\"6pt\""));
        Assert.Equal([7.2, 3.6], none[..2].Select(v => Math.Round(v, 2)));
        for (var i = 0; i < 3; i++) Assert.Equal(none[i] + 3, some[i], Exact);
        // in an oval the text has the place it has in one that ends where the outline begins
        double round = Edges(Old("v:oval", "stroked=\"f\""))[0], thick = Edges(Old("v:oval", "strokeweight=\"6pt\""))[0];
        Assert.Equal(3 + (round - 7.2) * 114 / 120, thick - 7.2, 0.01);
    }

    /// <summary>A box that does not wrap is as wide as its text, also when that stands on the right or in the middle.</summary>
    [Fact]
    public void A_box_that_does_not_wrap_is_as_wide_as_its_text()
    {
        using var p = Pack(Raw(Box("rect", 6, "<wps:bodyPr wrap=\"none\"/>")));
        var page = Of(p).Pages[0];
        Assert.InRange(page.Floats[0].Bounds.Width, 14.4 + 6 + 4, 14.4 + 6 + 12);
    }
}
