using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// What of a document does not belong to the result of any field: the text somebody wrote. Bringing fields up to date must not touch it, so
/// it is compared before a refreshed document is taken over; no refresh is worth a lost sentence.
/// </summary>
internal static class OutsideFields
{
    /// <summary>One paragraph, as far as it lies outside of fields.</summary>
    private sealed record Piece(StoryId Story, string Text, ParaProps Props);

    private sealed record Content(List<Piece> Pieces, List<InlineObject> Objects, List<SectionProps> Sections, HashSet<(MarkKind Kind, int Id)> Marks);

    /// <summary>Is everything outside of fields the same in both: texts in their order, their styles and numbering, objects, sections, both ends of bookmarks and comments?</summary>
    public static bool Same(WordDocument before, WordDocument after)
    {
        if (ReferenceEquals(before, after)) return true;
        Content was = Of(before), now = Of(after);
        // (a box is made anew when a field in its text is: that text is compared as a story of its own)
        return was.Pieces.SequenceEqual(now.Pieces) && was.Objects.Count == now.Objects.Count && was.Objects.Zip(now.Objects).All(static x => ReferenceEquals(x.First, x.Second) || x is { First: DrawingObject, Second: DrawingObject }) && was.Sections.SequenceEqual(now.Sections)
            && was.Marks.IsSubsetOf(now.Marks); // (headings may get a bookmark their entry leads to)
    }

    private static Content Of(WordDocument d)
    {
        var all = new Content([], [], [], []);
        foreach (var s in d.AllStories())
        {
            var paragraphs = BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(static x => x.Paragraph).ToList();
            // a field whose end is missing is none: all behind it is text
            var ends = paragraphs.SelectMany(static p => p.Marks).Where(static m => m.Mark.Kind == MarkKind.FieldEnd).Select(static m => m.Mark.Id).ToHashSet();
            var open = new HashSet<int>();
            foreach (var p in paragraphs)
            {
                if (p.Section is { } section) all.Sections.Add(section);
                var (at, inField, text) = (0, open.Count > 0, "");
                void To(int offset)
                {
                    if (open.Count == 0 && offset > at)
                    {
                        text += p.Text[at..offset];
                        foreach (var o in p.Objects)
                            if (o.Offset >= at && o.Offset < offset) all.Objects.Add(o.Object);
                    }
                    at = offset;
                }
                foreach (var m in p.Marks)
                {
                    To(m.Offset);
                    if (m.Mark.Kind == MarkKind.FieldStart && ends.Contains(m.Mark.Id))
                    {
                        open.Add(m.Mark.Id);
                        inField = true;
                    }
                    else if (m.Mark.Kind == MarkKind.FieldEnd) open.Remove(m.Mark.Id);
                    else if (open.Count == 0 && m.Mark.Kind is MarkKind.BookmarkStart or MarkKind.BookmarkEnd or MarkKind.CommentStart or MarkKind.CommentEnd or MarkKind.CommentReference) all.Marks.Add((m.Mark.Kind, m.Mark.Id));
                }
                To(p.Text.Length);
                // a paragraph with nothing but a field in it comes and goes with the field
                if (text.Length > 0 || !inField) all.Pieces.Add(new Piece(s.Id, text, p.Props));
            }
        }
        return all;
    }
}
