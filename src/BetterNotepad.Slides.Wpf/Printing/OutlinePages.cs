using System.Text;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>The outline: every slide's number, title and the text of its placeholders by level, as PowerPoint's outline has it.</summary>
internal static class OutlinePages
{
    private const double Number = 34, Step = 16;

    public static ITextFlow Write(PrintSource source, int index, double width)
    {
        var p = source.Presentation;
        var slide = p.Slides[index];
        var look = PageResolver.Of(p, slide);
        var sb = new StringBuilder();
        // number and title on one line: the number hangs in front
        sb.Append(PrintSource.Paragraph(PrintSource.Run(source.NumberOf(index), 11, false, "595959") + "<a:r>" + PrintSource.Look(11) + "<a:t>\t</a:t></a:r>" + PrintSource.Run(slide.TitleText, 13, true), "l", Number, -Number));
        foreach (var shape in slide.AllShapes().OfType<AutoShape>())
        {
            if (shape.Placeholder is not { IsBody: true } || shape.Hidden || shape.Text is not { IsEmpty: false } text) continue;
            var styles = look.StylesOf(shape);
            foreach (var paragraph in text.Paragraphs)
            {
                if (paragraph.Length == 0) continue;
                var bullet = styles.Of(paragraph).Bullet switch
                {
                    NoBullet => "<a:buNone/>",
                    NumberBullet n => FormattableString.Invariant($"<a:buFontTx/><a:buAutoNum type=\"{n.Scheme}\" startAt=\"{Math.Max(1, n.StartAt)}\"/>"),
                    _ => "<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>",
                };
                var plain = bullet == "<a:buNone/>";
                sb.Append(PrintSource.Paragraph(Runs(paragraph, p, index), "l", Number + Step * (paragraph.Level + (plain ? 0 : 1)), plain ? 0 : -Step, 2, bullet));
            }
        }
        return source.Write(sb.ToString(), width);
    }

    /// <summary>The words with what is bold and italic in them, all of one size.</summary>
    private static string Runs(TextParagraph paragraph, Presentation p, int index)
    {
        const double size = 11;
        var sb = new StringBuilder();
        var at = 0;
        foreach (var span in paragraph.Spans)
        {
            var from = at;
            for (; at < span.End; at++)
            {
                if (paragraph.Text[at] != TextParagraph.Object) continue;
                Put(from, at);
                from = at + 1;
                switch (paragraph.ObjectAt(at))
                {
                    case FieldObject f: sb.Append(Run(f.IsSlideNumber ? p.NumberOf(index).ToString(System.Globalization.CultureInfo.InvariantCulture) : f.Shown)); break;
                    case EquationObject e: sb.Append(e.Xml); break;
                }
            }
            Put(from, span.End);

            void Put(int a, int b)
            {
                if (b > a) sb.Append(Run(paragraph.Text[a..b]));
            }

            string Run(string text) => PrintSource.Run(text, size, span.Props.Values.Bold == true, "000000", span.Props.Values.Italic == true);
        }
        return sb.ToString();
    }
}
