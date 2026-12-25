using System.Windows;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Typesetting;
using static BetterNotepad.Office.Tests.Slides.TextSamples;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Lines of slide text: where they break, how high they are, where they stand. The expected numbers were measured in PowerPoint.</summary>
public class TextLayoutTests
{
    private const string Fox = "The quick brown fox jumps over the lazy dog while seven wizards quietly mix a strong potion for the old king, and nobody in the village knows why the bells keep ringing after midnight.";

    [Fact]
    public void Lines_break_where_PowerPoint_breaks_them()
    {
        Assert.Equal(["The quick brown fox jumps over the ", "lazy dog while seven wizards quietly ", "mix a strong potion for the old king, ", "and nobody in the village knows why ", "the bells keep ringing after midnight."], TextsOf(Lay(P(Fox), 285.6)));
        Assert.Equal(["well-known ", "state-of-the-", "art mother-in-", "law twenty-", "one"], TextsOf(Lay(P("well-known state-of-the-art mother-in-law twenty-one"), 105.6)));
        Assert.Equal(["and/or ", "either/or ", "http://www.e", "xample.com/p", "ath/to/some/", "very/long/pag", "e.html"], TextsOf(Lay(P("and/or either/or http://www.example.com/path/to/some/very/long/page.html"), 105.6)));
        Assert.Equal(["n", "a", "r", "r", "o", "w"], TextsOf(Lay(P("narrow"), 5.6)));
    }

    [Fact]
    public void Without_wrapping_only_breaks_end_a_line() =>
        Assert.Equal(["one two three four", "five"], TextsOf(Lay("<a:p><a:r><a:t>one two three four</a:t></a:r><a:br/><a:r><a:t>five</a:t></a:r></a:p>", 20, look: new BodyLook { Wrap = false })));

    [Theory]
    [InlineData("Calibri", 18, 21.6, 16.85)]
    [InlineData("Arial", 18, 21.6, 17.50)]
    [InlineData("Calibri", 40, 48, 37.44)]
    public void A_line_is_twelve_tenths_of_the_size_high(string font, double size, double height, double baseline)
    {
        var line = Lay($"<a:p><a:r><a:rPr sz=\"{size * 100}\"><a:latin typeface=\"{font}\"/></a:rPr><a:t>Hxgp</a:t></a:r></a:p>").Lines[0];
        Assert.Equal(height, line.Box.Height, 2);
        Assert.Equal(baseline, line.Baseline, 1);
    }

    [Theory]
    [InlineData("<a:spcPct val=\"90000\"/>", 19.44, 14.69, 19.44)]
    [InlineData("<a:spcPct val=\"50000\"/>", 10.8, 8.1, 12.85)]
    [InlineData("<a:spcPct val=\"200000\"/>", 43.2, 32.4, 37.15)]
    [InlineData("<a:spcPts val=\"2000\"/>", 20, 15.25, 20)]
    [InlineData("<a:spcPts val=\"4000\"/>", 40, 30, 34.75)]
    public void Line_spacing_stands_mostly_above_the_text(string spacing, double height, double baseline, double last)
    {
        var flow = Lay(P("Last one", $"<a:pPr><a:lnSpc>{spacing}</a:lnSpc></a:pPr>"));
        Assert.Equal(height, flow.Lines[0].Box.Height, 2);
        Assert.Equal(baseline, flow.Lines[0].Baseline, 2);
        // what lies below the last line does not count
        Assert.Equal(last + 7.2, flow.NeededHeight, 2);
    }

    [Fact]
    public void Space_between_paragraphs_does_not_count_at_the_edges()
    {
        const string spaced = "<a:pPr><a:spcBef><a:spcPts val=\"1000\"/></a:spcBef><a:spcAft><a:spcPct val=\"50000\"/></a:spcAft></a:pPr>";
        var flow = Lay(P("one", spaced) + P("two", spaced));
        Assert.Equal(3.6, flow.Lines[0].Box.Top, 3);
        Assert.Equal(3.6 + 21.6 + 10.8 + 10, flow.Lines[1].Box.Top, 3);
        Assert.Equal(7.2 + 2 * 21.6 + 20.8, flow.NeededHeight, 3);
        Assert.Equal(7.2 + 2 * (21.6 + 20.8), Lay(P("one", spaced) + P("two", spaced), look: new BodyLook { KeepsOuterSpacing = true }).NeededHeight, 3);
    }

    [Fact]
    public void A_bullet_hangs_and_pushes_the_text_only_when_it_is_too_wide()
    {
        static string Bulleted(int margin, int indent) => $"<a:pPr marL=\"{margin}\" indent=\"{indent}\"><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr>";
        var flow = Lay(P("text that goes on", Bulleted(342900, -342900)) + P("narrow", Bulleted(57150, -57150)) + P("behind", Bulleted(0, 228600)), 100);
        Assert.Equal(7.2 + 27, flow.Lines[0].Box.Left, 2);
        Assert.Equal(7.2 + 27, flow.Lines[1].Box.Left, 2);
        // the bullet is 6.3 pt wide in the font; PowerPoint counts letters in eighths of a point: 6.25
        Assert.Equal(7.2 + 6.25, flow.Lines[2].Box.Left, 3);
        Assert.Equal(7.2 + 18, flow.Lines[3].Box.Left, 2);
        Assert.Equal(7.2, flow.BoxOf(0, 0).Left, 2);
    }

    [Fact]
    public void Text_stands_where_it_is_anchored_even_when_it_is_too_high()
    {
        var four = string.Concat(Enumerable.Range(0, 4).Select(i => P("over " + i)));
        Assert.Equal(3.6, Lay(four, 285.6, 32.8).Lines[0].Box.Top, 2);
        Assert.Equal(-23.2, Lay(four, 285.6, 32.8, new BodyLook { Anchor = "ctr" }).Lines[0].Box.Top, 2);
        Assert.Equal(-50, Lay(four, 285.6, 32.8, new BodyLook { Anchor = "b" }).Lines[0].Box.Top, 2);
        Assert.True(Lay(four, 285.6, 32.8).Overflows);
    }

    [Fact]
    public void Alignment_leaves_the_spaces_at_the_end_out()
    {
        double WidthOf(string s) => Lay(P(s)).Lines[0].Box.Width;
        Assert.Equal(WidthOf("One"), WidthOf("One   "), 3);
        Assert.Equal(7.2 + (300 - WidthOf("One")) / 2, Lay(P("One  ", "algn=\"ctr\"")).Lines[0].Box.Left, 2);
        Assert.Equal(307.2, Lay(P("One  ", "algn=\"r\"")).Lines[0].Box.Right, 2);
        var justified = Lay(P(Fox, "algn=\"just\""), 285.6);
        // and the width of a line too: 285.5 of 285.6
        Assert.Equal(7.2 + 285.5, justified.Lines[0].Box.Right, 2);
        Assert.True(justified.Lines[^1].Box.Right < 290);
    }

    [Fact]
    public void Fitted_sizes_are_whole_points()
    {
        var flow = new TextLayouter().Make(Request(Body(P("eighteen") + P("twenty", rPr: "sz=\"2000\"")), 300) with { Fit = (0.925, 0.2) });
        Assert.Equal([17, 19], flow.Paragraphs.Select(p => p.Shaped.Pieces[0].Full));
        Assert.Equal(17 * 1.2 * 0.8, flow.Lines[0].Box.Height, 3);
    }

    // ───────────── caret ─────────────

    [Fact]
    public void Every_place_of_the_caret_is_found_again()
    {
        var flow = Lay(P(Fox) + "<a:p/>" + "<a:p><a:r><a:t>break</a:t></a:r><a:br/><a:r><a:t>after it</a:t></a:r></a:p>" + "<a:p><a:r><a:t>last</a:t></a:r><a:br/></a:p>", 200);
        for (var p = 0; p < flow.Paragraphs.Count; p++)
            for (var i = 0; i <= flow.Paragraphs[p].Shaped.Text.Length; i++)
            {
                var caret = flow.CaretAt(new TextPoint(p, i));
                var found = flow.HitTest(new Point(caret.X + caret.Width / 2, caret.Y + caret.Height / 2));
                Assert.Equal((p, i), (found.Paragraph, found.Offset));
            }
    }

    [Fact]
    public void At_a_wrapped_end_the_caret_stands_on_either_line()
    {
        var flow = Lay(P(Fox), 200);
        var end = flow.Lines[0].End;
        Assert.True(flow.CaretAt(new TextPoint(0, end)).Top > flow.CaretAt(new TextPoint(0, end, true)).Top);
        Assert.Equal(new TextPoint(0, end, true), flow.HitTest(new Point(5000, flow.Lines[0].Box.Top + 5)));
    }

    [Fact]
    public void Moving_by_lines_keeps_the_place_and_stops_at_the_ends()
    {
        var flow = Lay(P(Fox), 200);
        var from = new TextPoint(0, 5);
        var x = flow.CaretAt(from).X;
        var down = flow.MoveLine(from, 1, x)!.Value;
        Assert.InRange(down.Offset, flow.Lines[1].Start, flow.Lines[1].End);
        Assert.Equal(from, flow.MoveLine(down, -1, x));
        Assert.Null(flow.MoveLine(from, -1, x));
        Assert.Null(flow.MoveLine(from, 100, x));
    }

    [Fact]
    public void A_selection_covers_whole_lines_and_shows_empty_paragraphs()
    {
        var flow = Lay(P("first") + "<a:p/>" + P("third"));
        var boxes = flow.BoxesOf(new TextPoint(0, 2), new TextPoint(2, 3));
        Assert.Equal(4, boxes.Count); // "rst", its end, the empty paragraph, "thi"
        Assert.All(boxes, b => Assert.True(b.Width > 0 && b.Height > 20));
    }

    [Fact]
    public void In_columns_lines_go_on_beside()
    {
        var flow = Lay(string.Concat(Enumerable.Range(0, 5).Select(i => P("line " + i))), 300, 70, new BodyLook { Columns = 2, ColumnGap = 20 });
        Assert.Equal([0, 0, 0, 1, 1], flow.Lines.Select(l => l.Box.Left > 100 ? 1 : 0));
        Assert.Equal(7.2 + 140 + 20, flow.Lines[3].Box.Left, 2);
        Assert.Equal(new TextPoint(3, 0), flow.HitTest(flow.CaretAt(new TextPoint(3, 0)).TopLeft));
        Assert.Equal(3, flow.MoveLine(new TextPoint(2, 0), 1, 7.2)!.Value.Paragraph);
    }

    [Theory]
    [InlineData("vert")]
    [InlineData("vert270")]
    [InlineData("eaVert")]
    [InlineData("mongolianVert")]
    [InlineData("wordArtVert")]
    public void Turned_text_answers_in_the_measures_of_the_room(string direction)
    {
        var flow = Lay(P("Vertical text") + P("two"), 140, 200, new BodyLook { Direction = direction });
        var room = new Rect(flow.Request.Room);
        foreach (var l in flow.Lines) Assert.True(room.Contains(l.Box) || direction == "wordArtVert", l.Box.ToString());
        Assert.True(flow.Lines[0].Box.Height > flow.Lines[0].Box.Width);
        for (var i = 0; i <= 3; i++)
        {
            var caret = flow.CaretAt(new TextPoint(1, i));
            Assert.True(caret.Width > caret.Height);
            Assert.Equal((1, i), flow.HitTest(new Point(caret.X + caret.Width / 2, caret.Y + caret.Height / 2)) is var found ? (found.Paragraph, found.Offset) : default);
        }
    }

    [Fact]
    public void Right_to_left_text_begins_at_the_right()
    {
        var flow = Lay(P("שלום ABC", "algn=\"r\" rtl=\"1\""));
        double start = flow.CaretAt(new TextPoint(0, 0)).X, after = flow.CaretAt(new TextPoint(0, 2)).X;
        Assert.Equal(307.2 - 0.5, start, 1);
        Assert.True(after < start);
        Assert.Equal(2, flow.HitTest(new Point(after + 0.5, 15)).Offset);
    }

    // ───────────── keeping ─────────────

    [Fact]
    public void Typing_lays_out_only_the_paragraph_that_changed()
    {
        var layouter = new TextLayouter();
        var body = Body(string.Concat(Enumerable.Range(0, 200).Select(i => P(Fox + i))));
        var before = layouter.Make(Request(body, 300));
        var after = layouter.Make(Request(body.With(100, Body(P("typed")).Paragraphs[0]), 300));
        for (var i = 0; i < 200; i++) Assert.Equal(i != 100, ReferenceEquals(before.Paragraphs[i].Lines, after.Paragraphs[i].Lines));
        layouter.Release();
        Assert.NotSame(before.Paragraphs[0].Lines, layouter.Make(Request(body, 300)).Paragraphs[0].Lines);
    }

    [Fact]
    public void Fitting_goes_down_step_by_step()
    {
        var body = Body(string.Concat(Enumerable.Repeat(P(Fox), 3)));
        var layouter = new TextLayouter();
        Assert.Equal((1, 0), layouter.FindFit(Request(body, 300, 400)));
        var last = 1.0;
        foreach (var height in new[] { 300, 200, 150, 100, 60 })
        {
            var fit = layouter.FindFit(Request(body, 300, height));
            Assert.True(fit.FontScale <= last);
            Assert.False(layouter.Make(Request(body, 300, height) with { Fit = fit }).Overflows && fit.FontScale > 0.25);
            last = fit.FontScale;
        }
        Assert.Equal((0.9, 0), layouter.FindFit(Request(body, 300, 100) with { IsTitle = true }));
    }
}
