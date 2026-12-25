using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>
/// Where a picture goes in the text without disturbing it. A small one (an icon, a sign) stands in the line like a letter. A larger one
/// gets a line of its own between two paragraphs: no paragraph is torn apart and no line gets taller.
/// </summary>
/// <param name="At">In the line: before this character. On its own line: the start of the paragraph it goes in front of, or the end of the last one.</param>
internal readonly record struct PictureSpot(DocPosition At, bool OwnLine)
{
    /// <summary>Higher than this (points) is not a letter any more.</summary>
    public const double LetterHeight = 26;

    /// <summary>The spot for a picture at a caret place. <paramref name="before"/>: in front of the paragraph rather than behind it; null = where the caret is closer.</summary>
    public static PictureSpot For(WordDocument d, DocPosition at, double height, bool? before = null)
    {
        var p = d.ParagraphAt(at);
        // an empty paragraph is a line of its own already
        if (height <= LetterHeight || p.Text.Length == 0) return new PictureSpot(at, false);
        if (before ?? at.Offset == 0) return new PictureSpot(at.At(0), true);
        var next = Following(d, at);
        return next is { } n ? new PictureSpot(n, true) : new PictureSpot(at.At(p.Text.Length), true);
    }

    /// <summary>The paragraph right behind this one; null = a table or the end follows.</summary>
    private static DocPosition? Following(WordDocument d, DocPosition at)
    {
        var blocks = d.Container(at.Story, at.Path.Container);
        for (var i = at.Path.Last + 1; i < blocks.Count; i++)
            if (blocks[i] is Paragraph) return new DocPosition(at.Story, at.Path.WithLast(i), 0);
            else if (blocks[i] is Table) return null;
        return null;
    }

    /// <summary>Makes the empty, centered paragraph for a picture and gives its place.</summary>
    public DocPosition Open(DocumentEditor e)
    {
        if (!OwnLine) return At;
        e.Select(At);
        var text = e.Document.ParagraphAt(At).Text;
        var behind = At.Offset > 0 || text.Length == 0;
        e.InsertParagraph();
        var place = behind ? At with { Path = At.Path.WithLast(At.Path.Last + 1), Offset = 0 } : At;
        e.Select(place);
        // neither the heading or list around it nor its indents belong to a picture
        if (e.Document.Styles.DefaultParagraphStyle is { } plain) e.ApplyStyle(plain);
        e.FormatParagraphs(static _ => new ParaProps { Align = ParaAlign.Center });
        return place;
    }
}
