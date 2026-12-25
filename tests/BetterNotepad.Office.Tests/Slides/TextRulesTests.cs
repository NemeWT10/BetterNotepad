using System.Diagnostics;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Typesetting;
using Xunit.Abstractions;
using static BetterNotepad.Office.Tests.Slides.TextSamples;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Finer rules of slide text, each with the numbers PowerPoint gave for the same text.</summary>
public class TextRulesTests(ITestOutputHelper output)
{
    private static string Run(string text, string attributes = "", string inside = "") => $"<a:r><a:rPr lang=\"en-US\" {attributes}>{inside}</a:rPr><a:t>{text}</a:t></a:r>";

    private static string Font(string name) => $"<a:latin typeface=\"{name}\"/><a:ea typeface=\"{name}\"/><a:cs typeface=\"{name}\"/>";

    private static double WidthOf(string runs) => Lay($"<a:p>{runs}</a:p>", 900).Lines[0].Box.Width;

    // ───────────── widths ─────────────

    [Theory]
    [InlineData("Arial", 1600, "well-", 32.75)]
    [InlineData("Arial", 1600, "twenty-", 51.625)]
    [InlineData("Calibri", 1800, "two", 28.21)]
    [InlineData("Calibri", 1800, "bottom", 54.45)]
    [InlineData("Times New Roman", 4000, "Hxgp Gh", 147.75)]
    public void Letters_count_in_eighths_of_a_point(string font, int size, string text, double width) => Assert.Equal(width, WidthOf(Run(text, $"sz=\"{size}\"", Font(font))), 1);

    [Fact]
    public void Kerning_begins_at_its_size_and_zero_means_none()
    {
        double none = WidthOf(Run("AVAToWaTe", "kern=\"0\"")), later = WidthOf(Run("AVAToWaTe", "kern=\"4000\"")), kerned = WidthOf(Run("AVAToWaTe"));
        Assert.Equal(91.67, none, 0);
        Assert.Equal(none, later, 3);
        Assert.True(kerned < none - 5);
        // over the border of two runs too, not before a hyphen
        Assert.Equal(WidthOf(Run("AV")), WidthOf(Run("A") + Run("V", "u=\"sng\"")), 3);
        Assert.Equal(WidthOf(Run("r")) + WidthOf(Run("-")), WidthOf(Run("r-")), 3);
    }

    [Fact]
    public void The_last_letter_of_a_line_is_not_kerned_with_the_next_line()
    {
        var flow = Lay(P("AVAVAVAVAVAV"), 60);
        Assert.True(flow.Lines.Count > 1);
        Assert.Equal(WidthOf(Run(TextsOf(flow)[0])), flow.Lines[0].Box.Width, 3);
    }

    // ───────────── heights ─────────────

    [Fact]
    public void Fonts_of_one_line_share_its_height()
    {
        // twice the height, last line: what is below the baseline comes out exactly
        const string twice = "<a:pPr><a:lnSpc><a:spcPct val=\"200000\"/></a:lnSpc></a:pPr>";
        var flow = Lay($"<a:p>{twice}{Run("Aa", "", Font("Arial"))}{Run("Bb", "", Font("Calibri"))}</a:p>");
        double a = 21.6 * 1854 / (1854 + 434), d = 21.6 * 550 / (1950 + 550);
        Assert.Equal(43.2 * 0.75 + 21.6 * d / (a + d), flow.NeededHeight - 7.2, 2);
        // the break lends its font, but not its size
        var broken = Lay($"<a:p>{Run("x")}<a:br><a:rPr sz=\"4000\"/></a:br>{Run("y")}</a:p>");
        Assert.Equal(21.6, broken.Lines[0].Box.Height, 3);
        Assert.Equal(48, Lay($"<a:p>{Run("x")}{Run(" ", "sz=\"4000\"")}</a:p>").Lines[0].Box.Height, 3);
        Assert.Equal(48, Lay("<a:p><a:endParaRPr sz=\"4000\"/></a:p>").Lines[0].Box.Height, 3);
    }

    /// <summary>Lines of 24 points between two normal ones: how high the middle one is and how far its baseline is below the first one's.</summary>
    [Theory]
    [InlineData(30, "", 19.2, 21.36)]
    [InlineData(60, "", 19.2, 21.36)]
    [InlineData(-25, "", 19.2, 21.24)]
    [InlineData(10, "", 19.2, 21.36)]
    [InlineData(0, "", 28.8, 28.8)]
    [InlineData(30, "<a:spcPct val=\"150000\"/>", 28.8, 32.4)]
    [InlineData(30, "<a:spcPct val=\"90000\"/>", 17.28, 19.44)]
    [InlineData(30, "<a:spcPts val=\"3000\"/>", 30, 30)]
    [InlineData(30, "<a:spcPts val=\"1800\"/>", 18, 18.24)]
    public void Raised_and_lowered_lines_are_two_thirds_as_high(int raised, string spacing, double height, double down)
    {
        var look = spacing.Length == 0 ? "" : $"<a:pPr><a:lnSpc>{spacing}</a:lnSpc></a:pPr>";
        string Line(int baseline) => $"<a:p>{look}{Run("Hamburg", $"sz=\"2400\" baseline=\"{baseline * 1000}\"", Font("Calibri"))}</a:p>";
        var flow = Lay(Line(0) + Line(raised) + Line(0));
        Assert.Equal(height, flow.Lines[1].Box.Height, 2);
        double At(int line) => flow.Lines[line].Box.Top + flow.Lines[line].Baseline;
        Assert.InRange(At(1) - At(0), down - 0.3, down + 0.3);
    }

    [Fact]
    public void One_letter_that_is_not_raised_makes_the_line_whole()
    {
        double Height(string inside) => Lay($"<a:p>{inside}</a:p>").Lines[0].Box.Height;
        const string up = "sz=\"2400\" baseline=\"30000\"";
        Assert.Equal(28.8, Height(Run("up", up) + Run("down", "sz=\"2400\" baseline=\"-25000\"") + Run(" ", "sz=\"2400\"")), 3);
        Assert.Equal(19.2, Height(Run("up", up) + Run("base", "sz=\"1200\"")), 3);
        Assert.Equal(32, Height(Run("up", "sz=\"4000\" baseline=\"30000\"") + Run("up", up)), 3);
        // the end of a paragraph and a break count as they are themselves, in the size of the text before them
        Assert.Equal(28.8, Height(Run("up", up) + "<a:endParaRPr sz=\"4000\"/>"), 3);
        Assert.Equal(28.8, Height(Run("up", up) + "<a:br><a:rPr sz=\"2400\"/></a:br>" + Run("x")), 3);
        Assert.Equal(19.2, Height($"<a:endParaRPr {up}/>"), 3);
    }

    [Fact]
    public void Space_before_does_not_count_at_the_top_of_a_column()
    {
        const string spaced = "<a:pPr><a:spcBef><a:spcPts val=\"1200\"/></a:spcBef></a:pPr>";
        var flow = Lay(P("one", spaced) + P("two", spaced) + P("three", spaced), 200, 60, new BodyLook { Columns = 2 });
        Assert.Equal([3.6, 3.6 + 33.6, 3.6], flow.Lines.Select(l => Math.Round(l.Box.Top, 3)));
    }

    // ───────────── places ─────────────

    [Fact]
    public void Tabs_stop_at_the_margin_and_at_the_edge()
    {
        double XOf(TextFlow f, int offset) => f.CaretAt(new TextPoint(0, offset)).X + 0.5 - 7.2;
        var hanging = Lay(P("a\tb\tc", "marL=\"685800\" indent=\"-685800\""));
        Assert.Equal(54, XOf(hanging, 2), 2);
        Assert.Equal(72, XOf(hanging, 4), 2);
        var right = Lay(P("r\tend", "<a:pPr><a:tabLst><a:tab pos=\"3048000\" algn=\"r\"/></a:tabLst></a:pPr>"), 205.5);
        Assert.Single(right.Lines);
        Assert.Equal(205.5, XOf(right, 5), 2);
        Assert.Equal(["l", "\t", "beyond"], TextsOf(Lay(P("l\tbeyond", "<a:pPr><a:tabLst><a:tab pos=\"3048000\" algn=\"l\"/></a:tabLst></a:pPr>"), 205.5)));
        var number = Lay(P("a\t12.5", "<a:pPr><a:tabLst><a:tab pos=\"1828800\" algn=\"dec\"/></a:tabLst></a:pPr>"));
        Assert.Equal(144, XOf(number, 4), 2);
    }

    [Fact]
    public void Numbers_keep_the_font_of_the_text()
    {
        var flow = Lay(P("x", "<a:pPr marL=\"57150\" indent=\"-57150\"><a:buFont typeface=\"Arial\"/><a:buAutoNum type=\"romanUcPeriod\" startAt=\"8\"/></a:pPr>"));
        Assert.Equal("Calibri", flow.Paragraphs[0].Shaped.Bullet!.Pieces[0].Face.Family);
        Assert.Equal(7.2 + 28.25, flow.Lines[0].Box.Left, 2);
    }

    [Fact]
    public void Insets_that_leave_no_room_share_what_is_there()
    {
        var flow = new TextLayouter().Make(Request(Body(P("ab c")), 0) with { Look = new BodyLook { Left = 7.2, Right = 100 }, Room = new Size(100, 100) });
        Assert.Equal(["a", "b ", "c"], TextsOf(flow));
        Assert.Equal(3.6, flow.Lines[0].Box.Left, 3);
    }

    [Fact]
    public void Distributed_text_opens_its_spaces_first()
    {
        var line = Lay(P("First part of the text", "algn=\"dist\""), 285.6).Placed[0].Line;
        Assert.Equal(9 - 4.125, line.SpaceAdd, 2);
        Assert.Equal(5.76, line.CharAdd, 0.06);
        Assert.Equal(285.5, line.Width, 2);
    }

    // ───────────── scripts ─────────────

    [Fact]
    public void Asian_signs_hang_at_the_edge()
    {
        static string Asian(string text, string pPr) => $"<a:p><a:pPr {pPr}/><a:r><a:rPr lang=\"ja-JP\"/><a:t>{text}</a:t></a:r></a:p>";
        Assert.Equal(["日本語の文章", "はどこでも改", "行できますが、", "句読点「。」", "は行頭に来ま", "せん。"], TextsOf(Lay(Asian("日本語の文章はどこでも改行できますが、句読点「。」は行頭に来ません。", "hangingPunct=\"1\""), 115.6)));
        Assert.Equal(["한국어 ", "문장은 ", "띄어쓰기", "에서 줄을 "], TextsOf(Lay(Asian("한국어 문장은 띄어쓰기에서 줄을 ", ""), 80.6)));
    }

    [Fact]
    public void Emoji_are_one_place_and_colored()
    {
        if (Emoji.Font is null) return;
        const string text = "a👩‍💻b";
        var flow = Lay(P(text));
        var shaped = flow.Paragraphs[0].Shaped;
        Assert.Equal([ShapedParagraph.Joined, ShapedParagraph.Joined, ShapedParagraph.Joined, ShapedParagraph.Joined], shaped.Glyphs[2..6]);
        // clicks fall before or behind the picture, never into it
        for (var x = 0.0; x < 60; x += 0.5) Assert.Contains(flow.HitTest(new Point(7.2 + x, 14)).Offset, new[] { 0, 1, 6, 7 });
        Assert.Contains(Pixels(flow), static c => c.R - c.B > 60 || c.B - c.R > 60);
    }

    [Fact]
    public void Hebrew_spaces_and_brackets_follow_their_letters()
    {
        var flow = Lay("<a:p><a:pPr algn=\"r\" rtl=\"1\"/><a:r><a:rPr lang=\"he-IL\"/><a:t>עברית (א)</a:t></a:r></a:p>");
        var shaped = flow.Paragraphs[0].Shaped;
        Assert.All(shaped.Pieces, static p => Assert.Equal("Arial", p.Face.Family));
        Assert.Equal(shaped.Pieces[0].Face.GlyphOf(')'), shaped.Glyphs[6]);
    }

    // ───────────── equations ─────────────

    private static string Equation(string inside, int size = 2400) =>
        "<a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" + inside.Replace("[", $"<m:r><a:rPr lang=\"en-US\" sz=\"{size}\" i=\"1\"><a:latin typeface=\"Cambria Math\"/></a:rPr><m:t>").Replace("]", "</m:t></m:r>") + "</m:oMath></a14:m>";

    [Theory]
    [InlineData("<m:sSup><m:e>[e]</m:e><m:sup>[iπ]</m:sup></m:sSup>[+1=0]", 1400, 69.4, 17.3)]
    [InlineData("<m:sSup><m:e>[e]</m:e><m:sup>[iπ]</m:sup></m:sSup>[+1=0]", 5400, 267.1, 66.9)]
    [InlineData("<m:rad><m:deg>[3]</m:deg><m:e>[27]</m:e></m:rad>[=3]", 2400, 89.4, 32.2)]
    [InlineData("[1+]<m:f><m:num>[1]</m:num><m:den>[1+]<m:f><m:num>[1]</m:num><m:den>[1+x]</m:den></m:f></m:den></m:f>", 2400, 138.9, 77.8)]
    [InlineData("<m:d><m:dPr><m:begChr m:val=\"{\"/><m:endChr m:val=\"\"/></m:dPr><m:e><m:eqArr><m:e>[2x+y=7]</m:e><m:e>[x-3y=-7]</m:e></m:eqArr></m:e></m:d>", 2400, 143.3, 64.2)]
    [InlineData("[a,  b]", 2400, 79.8, 28.8)]
    public void An_equation_alone_is_as_large_as_in_PowerPoint(string math, int size, double width, double height)
    {
        var flow = Lay($"<a:p>{Equation(math, size)}</a:p>", 600);
        var piece = Assert.IsType<MathPiece>(flow.Placed[0].Line.Fitted);
        Assert.Equal(width, piece.ContentWidth, 0.6);
        Assert.Equal(height, flow.Lines[0].Box.Height, 0.1);
        Assert.Equal(300, piece.ContentLeft + piece.ContentWidth / 2, 1.0);
    }

    [Fact]
    public void An_equation_in_a_sentence_raises_its_line_and_breaks_at_operators()
    {
        var fraction = Equation("<m:f><m:num>[1]</m:num><m:den>[2]</m:den></m:f>", 1800);
        var flow = Lay($"<a:p>{Run("A fraction ")}{fraction}{Run(" stands here, then the text goes on for a while")}</a:p>" + P("next"), 285.6);
        Assert.Equal([30.5, 21.6, 21.6], flow.Lines.Select(l => Math.Round(l.Box.Height, 1)));
        Assert.Equal(21.5, flow.Lines[0].Baseline, 0.1);
        var longer = Lay($"<a:p>{Run("Inline ")}{Equation("[a+b+c+d+e+f+g+h+i+j+k+l+m+n+o+p+q+r+s+t+u+v+w+x+y+z=0]", 1800)}{Run(" after")}</a:p>", 285.6);
        Assert.Equal(4, longer.Lines.Count);
        Assert.Equal([0, 1, 1, 1], longer.Placed.ToArray().Select(l => l.Line.Lead is null ? 0 : 1));
        Assert.All(longer.Lines, l => Assert.True(l.Box.Right <= 292.8));
        // behind a bullet it stands like text
        Assert.Null(Lay($"<a:p><a:pPr marL=\"342900\" indent=\"-342900\"><a:buChar char=\"•\"/></a:pPr>{fraction}</a:p>").Placed[0].Line.Fitted);
    }

    // ───────────── drawing ─────────────

    [Fact]
    public void Everything_can_be_drawn()
    {
        const string effects = "<a:effectLst><a:glow rad=\"63500\"><a:srgbClr val=\"FF0000\"/></a:glow><a:innerShdw blurRad=\"38100\" dist=\"25400\" dir=\"0\"><a:srgbClr val=\"000000\"/></a:innerShdw><a:outerShdw blurRad=\"38100\" dist=\"38100\" dir=\"2700000\"><a:srgbClr val=\"0000FF\"/></a:outerShdw><a:reflection stA=\"50000\" endPos=\"50000\"/></a:effectLst>";
        foreach (var u in new[] { "none", "sng", "dbl", "heavy", "dotted", "dottedHeavy", "dash", "dashHeavy", "dashLong", "dashLongHeavy", "dotDash", "dotDashHeavy", "dotDotDash", "dotDotDashHeavy", "wavy", "wavyHeavy", "wavyDbl", "words" })
            Assert.Contains(Pixels(Lay($"<a:p>{Run("gjy text", $"u=\"{u}\" strike=\"dblStrike\"")}</a:p>")), static c => c.A > 200);
        foreach (var direction in new[] { "horz", "vert", "vert270", "wordArtVert", "eaVert", "mongolianVert", "wordArtVertRtl" })
            Assert.Contains(Pixels(Lay($"<a:p>{Run("日本 text", "", "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"00FF00\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>" + effects)}</a:p>", 180, 180, new BodyLook { Direction = direction })), static c => c.A > 100);
    }

    [Fact]
    public void A_shadow_lies_beside_its_letters()
    {
        var plain = Bounds(Lay(P("Shadow", rPr: "sz=\"4000\"")));
        var shaded = Bounds(Lay($"<a:p>{Run("Shadow", "sz=\"4000\"", "<a:effectLst><a:outerShdw blurRad=\"0\" dist=\"63500\" dir=\"0\"><a:srgbClr val=\"FF0000\"/></a:outerShdw></a:effectLst>")}</a:p>"));
        Assert.Equal(plain.Left, shaded.Left, 1.0);
        Assert.Equal(plain.Right + 5, shaded.Right, 1.5);

        static Rect Bounds(TextFlow flow)
        {
            var d = new DrawingGroup();
            using (var dc = d.Open()) flow.Draw(dc);
            return d.Bounds;
        }
    }

    private static List<Color> Pixels(TextFlow flow)
    {
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen()) flow.Draw(dc);
        var bmp = new RenderTargetBitmap(220, 220, 96, 96, PixelFormats.Pbgra32);
        bmp.Render(v);
        var bytes = new byte[220 * 220 * 4];
        bmp.CopyPixels(bytes, 880, 0);
        return [.. Enumerable.Range(0, 220 * 220).Select(i => Color.FromArgb(bytes[i * 4 + 3], bytes[i * 4 + 2], bytes[i * 4 + 1], bytes[i * 4]))];
    }

    // ───────────── speed ─────────────

    [Fact]
    public void A_letter_in_a_long_text_costs_little()
    {
        var body = Body(string.Concat(Enumerable.Range(0, 200).Select(static i => P($"Paragraph {i} goes on for a while so that it needs a second line in this box, and then it ends here", "marL=\"342900\" indent=\"-342900\""))));
        double first = double.MaxValue, letter = double.MaxValue, fit = double.MaxValue;
        for (var round = 0; round < 6; round++)
        {
            var layouter = new TextLayouter();
            first = Math.Min(first, Time(() => layouter.Make(Request(body, 500, 400))));
            for (var i = 0; i < 20; i++)
            {
                var typed = body.With(100, Body(P("Paragraph 100 goes on for a while and gets one more letter" + new string('x', i))).Paragraphs[0]);
                letter = Math.Min(letter, Time(() => layouter.Make(Request(typed, 500, 400))));
            }
            fit = Math.Min(fit, Time(() => layouter.FindFit(Request(body, 500, 400))));
        }
        output.WriteLine($"200 paragraphs: first {first:0.00} ms, one letter {letter:0.000} ms, finding the fit {fit:0.00} ms");
        Assert.True(letter < first / 3, $"{letter} of {first} ms");

        static double Time(Action action)
        {
            var clock = Stopwatch.StartNew();
            action();
            return clock.Elapsed.TotalMilliseconds;
        }
    }

    /// <summary>Widths of ten letters at 60 points in PowerPoint, bold asked of families that have none.</summary>
    [Theory]
    [InlineData("Calibri Light", 'H', 37.125, 36.5)]
    [InlineData("Calibri Light", 'a', 28.25, 27.75)]
    [InlineData("Calibri Light", 'i', 13.25, 13.0)]
    [InlineData("Calibri Light", 'o', 31.25, 30.75)]
    [InlineData("Corbel Light", 'H', 38.375, 37.625)]
    [InlineData("Corbel Light", 'g', 31.125, 30.5)]
    // these say nothing of hints, or bring the widths along
    [InlineData("Impact", 'H', null, null)]
    [InlineData("Segoe UI Light", 'm', null, null)]
    [InlineData("Franklin Gothic Medium", 'H', null, null)]
    public void Imitated_bold_is_never_wider(string family, char letter, double? plain, double? bold)
    {
        if (!FontLibrary.Has(family)) return;
        double Wide(bool b) => LineRules.Advance(FontLibrary.Get(family, b), FontLibrary.Get(family, b).GlyphOf(letter), 60);
        Assert.Equal(plain ?? Wide(false), Wide(false), 0.001);
        Assert.Equal(bold ?? Wide(false), Wide(true), 0.001);
    }
}
