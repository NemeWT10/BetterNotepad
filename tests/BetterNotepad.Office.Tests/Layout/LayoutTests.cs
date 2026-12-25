using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Word;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;
using OfficeCompare;
using static BetterNotepad.Office.Tests.Layout.Pages;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>What an editor relies on: places found both ways, passes after an edit equal to fresh ones, pages before the rest, cancelling, drawing.</summary>
public sealed class LayoutTests
{
    /// <summary>Lists, a table over pages, notes, two columns, a drawing cap, page fields: about ten pages.</summary>
    private static OfficePackage Mixed()
    {
        const string list = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
        var words = string.Join(' ', Enumerable.Range(0, 70).Select(i => i % 7 == 0 ? "consectetur" : "word" + i));
        var body = P("Title", "<w:keepNext/>" + Space(240, 120), Font("Cambria", 20));
        for (var i = 0; i < 12; i++)
        {
            body += P($"{i} " + words, "<w:jc w:val=\"both\"/>" + Space(0, 160)) + P("item one", list) + P("item two " + words, list);
            if (i % 3 == 0) body += $"<w:p>{R("A note")}<w:r><w:footnoteReference w:id=\"{i / 3 + 1}\"/></w:r>{R(" in the text. " + words)}</w:p>";
            if (i == 4) body += Table([.. Enumerable.Range(0, 60).Select(r => new[] { "cell " + r, r % 9 == 0 ? words : "value" })], [3000, 5000], Borders, r => r == 0 ? "<w:tblHeader/>" : "") + P();
            if (i == 7) body += $"<w:p><w:pPr>{Section()}</w:pPr>{R("End of the first section")}</w:p>";
            if (i == 9) body += $"<w:p><w:pPr>{Section("<w:cols w:num=\"2\" w:space=\"500\"/>", "<w:type w:val=\"continuous\"/>")}</w:pPr></w:p>";
        }
        const string page = "<w:p><w:r><w:t xml:space=\"preserve\">Page </w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space=\"preserve\"> / </w:t></w:r><w:fldSimple w:instr=\" NUMPAGES \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>";
        return Pack(body, Section(start: "<w:footerReference w:type=\"default\" r:id=\"r_footer1\"/><w:type w:val=\"continuous\"/>"),
            numbering: "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>",
            parts: [("footer1", page), ("footnotes", string.Concat(Enumerable.Range(1, 4).Select(i => $"<w:footnote w:id=\"{i}\"><w:p><w:r><w:footnoteRef/></w:r>{R(" note " + i + " " + words)}</w:p></w:footnote>")))]);
    }

    public static TheoryData<string> Documents => ["mixed", "rich", "long", "notes"];

    /// <summary>Sections with columns, footnotes numbered by page, endnotes at the end of each section, drawings reaching into other columns.</summary>
    private static OfficePackage Notes()
    {
        static string Foot(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        static string End(int id) => $"<w:r><w:endnoteReference w:id=\"{id}\"/></w:r>";
        static string Kind(string kind, int count, int words) => $"<w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}><w:{kind} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>"
            + string.Concat(Enumerable.Range(1, count).Select(i => $"<w:{kind} w:id=\"{i}\"><w:p><w:r><w:{kind}Ref/></w:r>{Pages.R(" " + kind + i + " " + Pages.Words(words * (i % 3 + 1)))}</w:p></w:{kind}>"));
        const string two = "<w:cols w:num=\"2\" w:space=\"600\"/>";
        int foot = 0, end = 0;
        var body = new System.Text.StringBuilder();
        for (var s = 0; s < 6; s++)
        {
            for (var i = 0; i < 9; i++)
            {
                var runs = Pages.R($"s{s}p{i} " + Pages.Words(20 + 17 * i % 60));
                if (i % 3 == 1) runs += Foot(++foot);
                if (i % 4 == 2) runs += End(++end);
                if (i == 5) runs += Pages.Anchor(150, 50, 100, 10, s % 2 == 0 ? "<wp:wrapSquare wrapText=\"bothSides\"/>" : "<wp:wrapTopAndBottom/>", 4);
                body.Append(Pages.Raw(runs));
            }
            body.Append($"<w:p><w:pPr>{Pages.Section(s % 2 == 0 ? two : "", $"<w:footnotePr><w:numRestart w:val=\"eachPage\"/></w:footnotePr><w:type w:val=\"{(s % 3 == 0 ? "nextPage" : "continuous")}\"/>")}</w:pPr></w:p>");
        }
        body.Append(Pages.P("the end"));
        return Pages.Pack(body.ToString(), null, 15, "<w:endnotePr><w:pos w:val=\"sectEnd\"/></w:endnotePr>", parts: [("footnotes", Kind("footnote", foot, 8)), ("endnotes", Kind("endnote", end, 15))]);
    }

    private static OfficePackage Open(string name) => name switch { "rich" => Samples.Rich(), "long" => Samples.Long(300), "notes" => Notes(), _ => Mixed() };

    [Theory]
    [MemberData(nameof(Documents))]
    public void Every_place_is_found_from_the_text_and_from_the_page(string name)
    {
        using var p = Open(name);
        Assert.Empty(LayoutCheck.Problems(Of(p)));
    }

    /// <summary>Random edits: the pass that takes over old pages must give what a new engine gives for the same document.</summary>
    [Theory]
    [InlineData("mixed", 1)]
    [InlineData("mixed", 2)]
    [InlineData("mixed", 3)]
    [InlineData("mixed", 4)]
    [InlineData("rich", 5)]
    [InlineData("rich", 6)]
    [InlineData("notes", 9)]
    [InlineData("notes", 10)]
    [InlineData("notes", 11)]
    [InlineData("long", 7)]
    [InlineData("long", 8)]
    public void A_pass_after_an_edit_equals_a_fresh_one(string name, int seed)
    {
        using var p = Open(name);
        var random = new Random(seed);
        var editor = new DocumentEditor(WordReader.Read(p), p);
        var engine = new LayoutEngine(p);
        var layout = engine.Layout(editor.Document);
        var log = new List<string>();
        for (var i = 0; i < 60; i++)
        {
            log.Add(Edit(editor, random));
            layout = engine.Layout(editor.Document, layout);
            if (LayoutCheck.Difference(layout, new LayoutEngine(p).Layout(editor.Document)) is { } d) Assert.Fail($"after {i + 1} edits ({string.Join(", ", log.TakeLast(4))}): {d}");
        }
        Assert.Empty(LayoutCheck.Problems(layout));
    }

    private static string Edit(DocumentEditor e, Random random)
    {
        var story = StoryId.Body;
        var others = e.Document.Stories.Keys.Where(k => k.Kind is StoryKind.Footnote or StoryKind.Endnote or StoryKind.Footer && e.Document.Stories[k].NoteType is null).ToArray();
        if (others.Length > 0 && random.Next(8) == 0) story = others[random.Next(others.Length)];
        var all = e.Document.Paragraphs(story).ToList();
        var (path, p) = all[random.Next(all.Count)];
        var at = new DocPosition(story, path, random.Next(p.Text.Length + 1));
        var what = random.Next(15);
        try
        {
            e.Select(what is 3 or 4 or 5 ? new DocRange(at, at.At(random.Next(p.Text.Length + 1))) : new DocRange(at));
            switch (what)
            {
                case 0 or 1: e.TypeText("x"); break;
                case 2: e.TypeText("several words typed at once, enough for a new line now and then "); break;
                case 3: e.DeleteSelection(); break;
                case 4: e.ToggleBold(); break;
                case 5: e.FormatParagraphs(f => f with { SpaceBefore = random.Next(3) * 200, KeepNext = random.Next(4) == 0 }); break;
                case 6: e.Backspace(); break;
                case 7: e.DeleteForward(); break;
                case 8: e.InsertPageBreak(); break;
                case 9: e.ToggleNumbering(); break;
                case 10 when story == StoryId.Body: e.InsertTable(3, 2); break;
                case 11: e.Undo(); break;
                case 12 when story == StoryId.Body: e.InsertNote(random.Next(2) == 0); break;
                case 13 when story == StoryId.Body && random.Next(3) == 0: e.InsertSectionBreak(random.Next(2) == 0 ? SectionStart.Continuous : SectionStart.NextPage); break;
                default: e.TypeText("\n"); break;
            }
        }
        catch (InvalidOperationException)
        {
            // not possible there (a break in a note…): the document stays as it was
        }
        return $"{what} at {at}";
    }

    [Fact]
    public void An_edit_leaves_the_other_pages_as_they_are()
    {
        using var p = Samples.Long(600);
        var document = WordReader.Read(p);
        var editor = new DocumentEditor(document, p);
        var engine = new LayoutEngine(p);
        var before = engine.Layout(document);
        editor.Select(before.Pages[before.Pages.Count / 2].Lines[3].Paragraph.At(5));
        editor.TypeText("x");
        var after = engine.Layout(editor.Document, before);
        var same = after.Pages.Count(q => before.Pages.Any(o => ReferenceEquals(o.Picture, q.Picture)));
        Assert.True(same >= before.Pages.Count - 3, $"{same} of {before.Pages.Count} pages kept");
        // a new paragraph moves the blocks behind it, not the look of their pages
        editor.TypeText("\n");
        var moved = engine.Layout(editor.Document, after);
        Assert.Null(LayoutCheck.Difference(moved, new LayoutEngine(p).Layout(editor.Document)));
    }

    [Fact]
    public void The_first_page_comes_before_the_rest_and_a_pass_can_be_stopped()
    {
        using var p = Samples.Long(600);
        var document = WordReader.Read(p);
        var engine = new LayoutEngine(p);
        var seen = new List<int>();
        var whole = engine.Layout(document, null, l =>
        {
            Assert.False(l.Complete);
            seen.Add(l.Pages.Count);
        });
        Assert.True(whole.Complete);
        Assert.Equal(1, seen[0]);
        Assert.True(seen.SequenceEqual(seen.Order()) && seen[^1] < whole.Pages.Count);
        using var stop = new CancellationTokenSource();
        Assert.Throws<OperationCanceledException>(() => new LayoutEngine(p).Layout(document, null, _ => stop.Cancel(), stop.Token));
        // the stopped engine still works
        Assert.Null(LayoutCheck.Difference(engine.Layout(document), whole));
    }

    [Fact]
    public void End_of_a_wrapped_line_and_start_of_the_next_are_told_apart()
    {
        var l = Of(P(string.Join(' ', Enumerable.Repeat("word", 40))));
        LineBox a = l.Pages[0].Lines[0], b = l.Pages[0].Lines[1];
        var at = a.Paragraph.At(a.End);
        Assert.Same(b, l.CaretAt(at)!.Value.Line);
        Assert.Same(a, l.CaretAt(at, lineEnd: true)!.Value.Line);
        var hit = l.HitTest(0, new Point(Left + TextWidth + 20, a.Top + 3));
        Assert.True(hit is { Kind: HitKind.Text, LineEnd: true } && hit.Position == at);
        Assert.Equal(new CaretMove(at, true, 0), l.LineEdge(a.Paragraph.At(2), end: true));
        Assert.Equal(a.Paragraph.At(0), l.LineEdge(a.Paragraph.At(2), end: false)!.Value.Position);
    }

    [Fact]
    public void Arrow_down_keeps_its_place_over_shorter_lines()
    {
        var l = Of(P("a long first line of text") + P("ab") + P("another long line of text"));
        double? x = null;
        var one = l.Vertical(l.Pages[0].Lines[0].Paragraph.At(15), true, ref x)!.Value;
        Assert.Equal(2, one.Position.Offset);
        var two = l.Vertical(one.Position, true, ref x)!.Value;
        Assert.InRange(two.Position.Offset, 10, 15);
        Assert.Null(l.Vertical(two.Position, true, ref x));
    }

    [Fact]
    public void Arrow_down_goes_through_a_table_column()
    {
        var l = Of(P("above") + Table([["a1", "b1"], ["a2", "b2"]], [3000, 3000], Borders) + P("below"));
        double? x = Left + 170;
        var at = l.Pages[0].Lines[0].Paragraph.At(0);
        var seen = new List<string>();
        while (l.Vertical(at, true, ref x) is { } next)
        {
            seen.Add(next.Position.Paragraph(l.Document)!.Text);
            at = next.Position;
        }
        Assert.Equal(["b1", "b2", "below"], seen);
    }

    [Fact]
    public void Clicks_in_headers_count_only_while_they_are_edited()
    {
        var l = Of(P("body"), Section(start: "<w:headerReference w:type=\"default\" r:id=\"r_header1\"/>"), parts: ("header1", P("header")));
        var on = new Point(Left + 5, 40);
        Assert.Equal(StoryKind.Body, l.HitTest(0, on).Position.Story.Kind);
        Assert.True(l.HitTest(0, on).InHeaderArea);
        Assert.Equal(StoryKind.Header, l.HitTest(0, on, HitScope.HeaderFooter).Position.Story.Kind);
    }

    [Fact]
    public void Pages_are_recorded_frozen_on_any_thread()
    {
        using var p = Mixed();
        var layout = Of(p);
        var drawings = layout.Pages.AsParallel().WithDegreeOfParallelism(3).Select(q => PageRenderer.Record(q)).ToList();
        Assert.All(drawings, d => Assert.True(d.IsFrozen && d.Children.Count > 0));
        // everything stays on the paper
        Assert.All(drawings, d => Assert.True(new Rect(0, 0, 11906 / 20.0, 16838 / 20.0).Contains(d.Bounds), d.Bounds.ToString()));
    }

    [Fact]
    public void Right_to_left_text_starts_on_the_right()
    {
        var l = Of(P("שלום עולם abc", "<w:bidi/>")).Pages[0].Lines[0];
        Assert.Equal(Left + TextWidth, l.Right, 0.02);
        Assert.True(l.XOf(0) > l.XOf(4) && l.XOf(10) < l.XOf(12)); // Hebrew runs leftwards, Latin letters inside of it rightwards
        for (var i = 0; i < l.CaretEnd; i++) Assert.InRange(l.OffsetAt(l.XOf(i)), Math.Max(0, i - 4), i + 4);
    }
}
