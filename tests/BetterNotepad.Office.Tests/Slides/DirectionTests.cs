using System.Globalization;
using System.Text;
using System.Windows;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>
/// Text of both directions in the order PowerPoint shows it. H1, H2, H3 stand for Hebrew words, A1 and A2 for Arabic ones; "I:", "A:" and "M:" begin a
/// run marked as Hebrew, Arabic or English, "-:" one without a language, "*" makes it bold. The mixes and their order come from PowerPoint's own PDF.
/// </summary>
public class DirectionTests
{
    private static readonly (string Name, string Word)[] Words = [("H1", "\u05e9\u05dc\u05d5\u05dd"), ("H2", "\u05d1\u05d9\u05ea"), ("H3", "\u05d9\u05dc\u05d3"), ("A1", "\u0645\u0631\u062d\u0628\u0627"), ("A2", "\u0628\u064a\u062a")];

    private static ITextFlow Lay(bool rightToLeft, string runs, out string text)
    {
        var (xml, all) = (new StringBuilder($"<a:p><a:pPr algn=\"l\" rtl=\"{(rightToLeft ? 1 : 0)}\"/>"), new StringBuilder());
        foreach (var run in runs.Split('|'))
        {
            var said = Words.Aggregate(run[(run.IndexOf(':') + 1)..], static (t, w) => t.Replace(w.Name, w.Word));
            var language = run[0] switch { 'I' => "lang=\"he-IL\"", 'A' => "lang=\"ar-SA\"", 'M' => "lang=\"en-US\"", _ => "" };
            xml.Append(CultureInfo.InvariantCulture, $"<a:r><a:rPr {language} sz=\"2000\" b=\"{(run[1] == '*' ? 1 : 0)}\"/><a:t>{said}</a:t></a:r>");
            all.Append(said);
        }
        text = all.ToString();
        return new TextLayouter().Layout(TextSamples.Request(TextSamples.Body(xml.Append("</a:p>").ToString()), 600));
    }

    private static Rect Box(ITextFlow flow, int at) => Assert.Single(flow.BoxesOf(new TextPoint(0, at), new TextPoint(0, at + 1)));

    /// <summary>What is read from left to right, every word as its name.</summary>
    private static string Seen(bool rightToLeft, string runs)
    {
        var flow = Lay(rightToLeft, runs, out var text);
        var seen = string.Concat(Enumerable.Range(0, text.Length).OrderBy(i => Box(flow, i).X).Select(i => text[i]));
        return Words.Aggregate(seen, static (t, w) => t.Replace(string.Concat(w.Word.Reverse()), w.Name));
    }

    /// <summary>"L" or "R" for the direction of the paragraph, the runs, and what is seen. Spaces count.</summary>
    private const string Mixes = """
        L > M:H1 A1 > A1 H1
        L > I:H1|M: |A:A1 > H1 A1
        L > I:H1 A1 > A1 H1
        L > M:H1 · H2 >  H1· H2
        L > I:H1 · H2 > H2 · H1
        L > I:H1|M: · |I:H2 > H1 · H2
        L > I:H1 · A1 > A1 · H1
        L > M:H1 H2 > H2 H1
        L > I:H1|M: |I:H2 > H1 H2
        L > M:H1, H2 > H1, H2
        L > I:H1, H2 > H2 ,H1
        L > I:H1|M:, |I:H2 > H1, H2
        L > M:H1 25 H2 >  H125 H2
        L > I:H1 25 H2 > H2 25 H1
        L > I:H1|M: 25 |I:H2 > H1 25 H2
        L > M:A H1 25 A1 B > A  H125  A1B
        L > M:H1 (H2) H3 >  H1(H2) H3
        L > I:H1 (H2) H3 > H3 )H2( H1
        L > I:H1 (AB) H2 > ( H1ABH2 )
        L > M:H1 – A1 >  H1– A1
        L > M:H1-H2 > H1-H2
        L > M:A1 / A2 >  A1/ A2
        L > M:H1. AB > H1. AB
        L > M:AB: H1, A1; H2 > AB: H1, A1; H2
        R > I:H1 AB H2 > H2 AB H1
        R > I:H1 · A1 > A1 · H1
        R > I:H1|M: · |I:H2 > H2 · H1
        R > I:H1 AB · CD H2 > H2 AB · CD H1
        R > I:H1 AB, CD H2 > H2 AB, CD H1
        R > I:H1 25 AB H2 > H2 AB 25 H1
        R > M:AB (H1) CD > ) CDH1AB (
        R > A:A1 AB. > .AB A1
        R > I:H1 – H2 > H2 – H1
        R > M:H1 · H2 · AB > · AB H2·  H1
        L > I:H1 • H2 • H3 > H3 • H2 • H1
        L > M:H1 … A1 A2 >  H1… A2 A1
        L > I:H1. > .H1
        L > M:H1! > H1!
        L > I:(H1) > )H1(
        L > I:H1 AB. >  H1AB.
        L > M:AB|I: H1 > ABH1 
        L > M:AB|I:, |M:CD > AB, CD
        L > I:H1 - AB >  - H1AB
        L > I:25 H1 > H1 25
        L > M:25 H1 > 25 H1
        L > I:H1 25% > 25% H1
        L > I:H1 10:30 H2 > H2 10:30 H1
        L > M:H1 10:30 H2 >  H110:30 H2
        L > M:H1 AB H2 >  H1AB H2
        L > I:H1 AB H2 >  H1ABH2 
        R > M:H1. > .H1
        R > M:AB. > AB.
        R > I:AB. > .AB
        R > M:H1 (AB) H2 > H2(AB)  H1
        R > I:H1 (AB) H2 > H2 )AB( H1
        R > I:(H1) > )H1(
        R > I:H1 $25 H2 > H2 25$ H1
        R > I:H1 3-5 H2 > H2 3-5 H1
        R > M:H1 25 H2 > H225  H1
        L > A:A1، A2؟ > ؟A2 ،A1
        L > M:The word |I:H1 H2|M: means peace. > The word H2 H1 means peace.
        L > M:The word H1 H2 means > The word  H2 H1means
        L > I:– H1 > H1 –
        L > I:H1-AB > -H1AB
        L > M:H1  H2 > H2  H1
        R > I:H1|M: |I:H2 > H2 H1
        L > I:AB (H1) > AB)H1( 
        L > I:AB, CD H1 > AB, CDH1 
        R > M:H1, H2 > H2, H1
        R > M:H1: 25, AB > : 25, ABH1
        L > A:A1 25 A2 > A2 25 A1
        L > I:H1 25-30 AB >  25-30 H1AB
        L > I:H1 1,5 H2 > H2 1,5 H1
        R > M:H1 25% H2 > H225%  H1
        L > I:H1 |M:AB >  H1AB
        L > -:H1 · H2 >  H1· H2
        L > -:H1. > H1.
        L > -:H1 A1 > A1 H1
        L > -:H1, H2 > H1, H2
        L > -:H1 25 H2 >  H125 H2
        L > -:AB H1, H2 CD > AB H1,  H2CD
        R > -:H1. > .H1
        R > -:H1, H2 > H2, H1
        R > -:H1 (AB) H2 > H2(AB)  H1
        R > -:AB. > AB.
        R > -:H1 25 AB > 25 AB H1
        R > -:H1 - 25 H2 > H2- 25  H1
        L > I:H1 AB, |M:CD >  H1AB ,CD
        L > I:H1 AB, |A:CD H2 >  H1AB ,CDH2 
        L > I:H1, |I:H2 > H2 ,H1
        L > M:H1, |M:H2 > H1, H2
        R > M:AB|I:. |M:CD > CD .AB
        L > I:H1 $25 > 25$ H1
        L > I:H1 %25 H2 > H2 %25 H1
        L > I:H1 25$ H2 > H2 $25 H1
        L > I:AB 25 H1 > AB H1 25
        L > I:MP3 H1 > MPH1 3
        L > I:H1 A4 H2 >  H1AH2 4
        L > I:H1 AB 25 H2 >  H1AB H2 25
        L > I:H1 AB-25 H2 >  H1AB-H2 25
        L > I:H1 AB25CD H2 >  H1AB25CDH2 
        L > I:25AB H1 > 25ABH1 
        L > I:H1 AB 25. >  H1AB .25
        L > I:H1 AB 25 >  H1AB 25
        L > I:H1 AB 25 CD H2 >  H1AB 25 CDH2 
        L > I:H1 25 CD H2 >  25 H1CDH2 
        L > I:H1 €25 H2 > H2 €25 H1
        L > I:H1 #7 H2 > H2 7# H1
        L > I:H1 25° H2 > H2 25° H1
        L > I:H1 AB/CD H2 >  H1AB/CDH2 
        L > I:H1 AB (CD) H2 >  H1AB (CD)H2 
        L > I:H1 www.ab.pl H2 >  H1www.ab.plH2 
        L > I:AB 25 > AB 25
        L > I:AB, CD > AB, CD
        L > I:H1 AB, H2 >  H1ABH2 ,
        R > I:MP3 H1 > H1 3MP
        R > I:H1 A4 H2 > H2 4A H1
        R > I:H1 AB 25 H2 > H2 25AB  H1
        R > I:H1 AB-25 H2 > H2 25AB- H1
        R > I:H1 AB25CD H2 > H2 CD25AB H1
        R > I:25AB H1 > H1 AB25
        R > I:H1 AB 25. > .25AB  H1
        R > I:H1 AB 25 > 25AB  H1
        R > I:H1 AB 25 CD H2 > H2 CD25 AB  H1
        R > I:H1 25 CD H2 > H2 CD 25 H1
        R > I:H1 €25 H2 > H2 €25 H1
        R > I:H1 #7 H2 > H2 7# H1
        R > I:H1 25° H2 > H2 25° H1
        R > I:H1 AB/CD H2 > H2 AB/CD H1
        R > I:H1 AB (CD) H2 > H2 AB (CD) H1
        R > I:H1 www.ab.pl H2 > H2 www.ab.pl H1
        R > I:AB 25 > 25AB 
        R > I:AB, CD > AB, CD
        R > I:H1 AB, H2 > H2 ,AB H1
        L > M*:H1|M: H2 > H2 H1
        L > M:H1 |M*:H2 > H2 H1
        L > M*:H1|M:, H2 > H1, H2
        L > M:H1 |M*:AB|M: H2 >  H1AB H2
        L > M*:AB|M:, CD H1 > AB, CD H1
        L > M:H1 AB, |M*:CD >  H1AB, CD
        L > M:H1 AB |M*:25|M: H2 >  H1AB 25 H2
        L > M:H1 2|M*:5|M: H2 >  H125 H2
        L > I*:H1|I: H2 > H2 H1
        L > I:H1 |I*:H2 > H2 H1
        L > I*:H1|I:, H2 > H2 ,H1
        L > I:H1 |I*:AB|I: H2 >  H1ABH2 
        L > I:H1 AB, |I*:CD >  H1AB, CD
        L > I:H1 AB |I*:25|I: H2 >  H1AB H2 25
        L > I:H1 2|I*:5|I: H2 > H2 25 H1
        R > M*:H1|M: H2 > H2 H1
        R > M:H1 |M*:H2 > H2 H1
        R > M*:H1|M:, H2 > H2, H1
        R > M:H1 |M*:AB|M: H2 > H2AB  H1
        R > M*:AB|M:, CD H1 > H1AB, CD 
        R > M:H1 AB, |M*:CD > AB, CD H1
        R > M:H1 AB |M*:25|M: H2 > H2AB 25  H1
        R > M:H1 2|M*:5|M: H2 > H225  H1
        R > I*:H1|I: H2 > H2 H1
        R > I:H1 |I*:H2 > H2 H1
        R > I*:H1|I:, H2 > H2 ,H1
        R > I:H1 |I*:AB|I: H2 > H2 AB H1
        R > I:H1 AB, |I*:CD > AB, CD H1
        R > I:H1 AB |I*:25|I: H2 > H2 25AB  H1
        R > I:H1 2|I*:5|I: H2 > H2 25 H1
        L > I:H1. |A:A1 > A1 .H1
        L > I:H1|I*:. > .H1
        L > I:H1 AB|I*:. >  H1AB.
        L > M:H1|I:. > .H1
        L > I:H1|M:. > H1.
        R > I:H1|M:. > .H1
        R > I:H1 |M:AB 25|I: H2 > H2 AB 25 H1
        """;

    private static IEnumerable<(bool RightToLeft, string Runs, string Seen)> All() => Mixes.Split('\n').Select(static l => l.TrimEnd('\r').Split(" > ", 3)).Select(static l => (l[0] == "R", l[1], l[2]));

    [Fact]
    public void MixedTextIsReadAsInPowerPoint()
    {
        var wrong = All().Select(static m => (m, Now: Seen(m.RightToLeft, m.Runs))).Where(static x => x.Now != x.m.Seen).Select(static x => $"{x.m}: {x.Now}").ToList();
        Assert.True(wrong.Count == 0, string.Join('\n', wrong));
    }

    [Fact]
    public void CaretClicksAndSelectionFollowTheOrder()
    {
        foreach (var (rightToLeft, runs, _) in All())
        {
            var flow = Lay(rightToLeft, runs, out var text);
            var boxes = Enumerable.Range(0, text.Length).Select(i => Box(flow, i)).ToList();
            var carets = Enumerable.Range(0, text.Length + 1).Select(i => flow.CaretAt(new TextPoint(0, i))).Select(static c => c.X + c.Width / 2).ToList();
            for (var i = 0; i < text.Length; i++)
            {
                var b = boxes[i];
                // the caret before a letter stands at one of its edges, or at the end of the letter before it
                Assert.True(new[] { b.Left, b.Right }.Concat(i > 0 ? [boxes[i - 1].Left, boxes[i - 1].Right] : []).Any(e => Math.Abs(e - carets[i]) < 1), $"{runs}: caret {i} at {carets[i]}");
                // a click puts the caret as near to the place as it can stand
                foreach (var x in new[] { b.X + b.Width * 0.2, b.X + b.Width * 0.8 })
                {
                    var at = flow.HitTest(new Point(x, b.Y + b.Height / 2)).Offset;
                    Assert.Equal(carets.Min(c => Math.Abs(c - x)), Math.Abs(carets[at] - x), 0.01);
                }
            }
            // selected as a whole nothing is left out and nothing covered twice
            var whole = flow.BoxesOf(new TextPoint(0, 0), new TextPoint(0, text.Length));
            Assert.Equal(boxes.Sum(static b => b.Width), whole.Sum(static b => b.Width), 0.5);
        }
    }

    [Fact]
    public void SignsAreSetInTheFontOfWhatTheyLeanOn()
    {
        // widths of Courier New (12 points at size 20) and Arial tell which font a sign or space got
        double Wide(string runs, int at)
        {
            var flow = new TextLayouter().Layout(TextSamples.Request(TextSamples.Body($"<a:p><a:r><a:rPr lang=\"he-IL\" sz=\"2000\"><a:latin typeface=\"Courier New\"/><a:cs typeface=\"Arial\"/></a:rPr><a:t>{runs.Replace("H1", Words[0].Word)}</a:t></a:r></a:p>"), 600));
            return Box(flow, at).Width;
        }

        Assert.Equal(12, Wide("AB, CD", 2), 0.1); // no Hebrew letter at all
        Assert.Equal(12, Wide("H1 25 CD", 7), 0.1); // between a number and a Latin word
        Assert.NotEqual(12, Wide("H1 25 H1", 7), 1.0);
        Assert.Equal(12, Wide("H1 (AB) H1", 5), 0.1); // the bracket opens before Latin letters
        Assert.NotEqual(12, Wide("H1 (H1) H1", 5), 1.0);
    }
}
