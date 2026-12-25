using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

// Whole paragraphs that change their place.
public sealed partial class PresentationEditor
{
    /// <summary>The paragraphs from <paramref name="first"/> to <paramref name="last"/> of the text the caret is in go up (−1) or down (1) over their neighbor; the selection goes along.</summary>
    public void MoveParagraphs(int first, int last, int by)
    {
        if (Selection.Text is not { } t || TextOf(t.Text) is not { } body) return;
        var other = by < 0 ? first - 1 : last + 1;
        if (first < 0 || last < first || last >= body.Paragraphs.Length || other < 0 || other >= body.Paragraphs.Length) return;
        var neighbor = body.Paragraphs[other];
        var moved = body.Paragraphs.RemoveAt(other).Insert(by < 0 ? last : first, neighbor);
        Apply(SlideEditKind.ParagraphFormat, WithText(Presentation, t.Text, body.With(moved)), Selection with { Text = new TextRange(Go(t.Anchor), Go(t.Focus)) });

        TextPosition Go(TextPosition p) => p with { Paragraph = Math.Clamp(p.Paragraph + Math.Sign(by), 0, body.Paragraphs.Length - 1) };
    }
}
