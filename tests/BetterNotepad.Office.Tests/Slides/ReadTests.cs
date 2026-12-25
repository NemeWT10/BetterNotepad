using System.Text;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class ReadTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void EveryPageReadsAndResolves(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            Assert.NotEmpty(p.Masters);
            var sb = new StringBuilder();
            foreach (var page in p.Slides.Cast<SlidePage>().Concat(p.Masters).Concat(p.Masters.SelectMany(static m => m.Layouts)).Concat(p.Slides.Select(static s => s.Notes).OfType<NotesPage>()))
            {
                Assert.Null(page.Problem);
                var look = PageResolver.Of(p, page);
                sb.AppendLine($"{page} \"{page.Name}\" {look.BackgroundOf(page)}");
                foreach (var s in page.AllShapes()) Describe(sb, look, s);
                // nothing was changed: the pieces put together are the part again
                Assert.Equal(PartNormalizer.Normalize(package.ReadText(page.Part)).TrimEnd(), page.Content.Compose().TrimEnd());
            }
            output.WriteLine(sb.ToString());
        }
    }

    private static void Describe(StringBuilder sb, PageResolver look, Shape s)
    {
        var l = look.LookOf(s);
        sb.AppendLine($"  {s} {s.Placeholder} {l.Box} {l.Preset} fill {l.Fill} line {l.Line.Fill} {l.Line.Width:0.##}");
        if (s is AutoShape { Text: { } text } a)
        {
            var styles = look.StylesOf(a);
            sb.AppendLine($"    {look.BodyOf(a)}");
            var numbers = Numbering.NumbersOf(text, styles);
            for (var i = 0; i < text.Paragraphs.Length; i++)
            {
                var p = text.Paragraphs[i];
                var pl = styles.Of(p);
                var rl = p.Spans.IsEmpty ? styles.OfEnd(p) : styles.Of(p, p.Spans[0].Props);
                Assert.Equal(p.Text.Length, p.Spans.IsEmpty ? 0 : p.Spans[^1].End);
                sb.AppendLine($"    [{p.Level}] {numbers[i]} {pl.Bullet} {pl.MarginLeft:0.#}/{pl.Indent:0.#} {pl.Align} | {rl.Latin} {rl.Size} {rl.Color.Hex} | {p.Text}");
            }
        }
        if (s is TableShape { Table: var t })
        {
            var tl = look.LookOf(t);
            for (var r = 0; r < t.Rows.Length; r++)
                sb.AppendLine("    " + string.Join(" | ", Enumerable.Range(0, t.Columns.Length).Select(c => $"{t[r, c].Text.PlainText} ({t[r, c].RowSpan}x{t[r, c].ColumnSpan}) {tl[r, c].Fill}")));
        }
    }
}
