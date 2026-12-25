using BetterNotepad.Office;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View.Input;

/// <summary>Steps through a document the way the arrow keys do: characters, words and paragraphs, in and out of table cells.</summary>
internal static class CaretWalk
{
    public static DocPosition Right(WordDocument d, DocPosition p)
    {
        var text = d.ParagraphAt(p).Text;
        return p.Offset < text.Length ? p.At(TextNavigator.Next(text, p.Offset)) : NextParagraph(d, p) ?? p;
    }

    public static DocPosition Left(WordDocument d, DocPosition p) =>
        p.Offset > 0 ? p.At(TextNavigator.Previous(d.ParagraphAt(p).Text, p.Offset)) : PreviousParagraph(d, p) is { } q ? End(d, q) : p;

    public static DocPosition WordRight(WordDocument d, DocPosition p)
    {
        var text = d.ParagraphAt(p).Text;
        return p.Offset < text.Length ? p.At(TextNavigator.NextWord(text, p.Offset)) : NextParagraph(d, p) ?? p;
    }

    public static DocPosition WordLeft(WordDocument d, DocPosition p) =>
        p.Offset > 0 ? p.At(TextNavigator.PreviousWord(d.ParagraphAt(p).Text, p.Offset)) : PreviousParagraph(d, p) is { } q ? End(d, q) : p;

    /// <summary>Ctrl+Up: the start of the paragraph, then of the one before.</summary>
    public static DocPosition ParagraphUp(WordDocument d, DocPosition p) => p.Offset > 0 ? p.At(0) : PreviousParagraph(d, p) ?? p;

    public static DocPosition ParagraphDown(WordDocument d, DocPosition p) => NextParagraph(d, p) ?? End(d, p);

    public static DocPosition End(WordDocument d, DocPosition p) => p.At(d.ParagraphAt(p).Text.Length);

    /// <summary>The start of the paragraph after this one in reading order, null at the end of the story.</summary>
    public static DocPosition? NextParagraph(WordDocument d, DocPosition p) => Next(d, p, 1);

    public static DocPosition? PreviousParagraph(WordDocument d, DocPosition p) => Next(d, p, -1);

    private static DocPosition? Next(WordDocument d, DocPosition p, int by)
    {
        var container = p.Path.Container;
        var index = p.Path.Last + by;
        while (true)
        {
            var blocks = d.Container(p.Story, container);
            for (; index >= 0 && index < blocks.Count; index += by)
                switch (blocks[index])
                {
                    case Paragraph: return new DocPosition(p.Story, container.Block(index), 0);
                    case Table t when Edge(d, p.Story, container.Block(index), t, by) is { } inside: return inside;
                }
            if (container.Length == 0) return null;
            // out of the cell: the next cell of the row, the next row, or past the table
            var table = container.Take(container.Length - 2);
            var all = (Table)d.BlockAt(p.Story, table);
            int row = container[container.Length - 2], cell = container[container.Length - 1] + by;
            for (; row >= 0 && row < all.Rows.Length; row += by, cell = by > 0 || row < 0 ? 0 : all.Rows[Math.Max(0, row)].Cells.Length - 1)
                for (; cell >= 0 && cell < all.Rows[row].Cells.Length; cell += by)
                    if (all.Rows[row].Cells[cell].Props.Merge != VerticalMerge.Continue) return InCell(d, p.Story, table, row, cell, by);
            index = table.Last + by;
            container = table.Container;
        }
    }

    /// <summary>The first (or last) paragraph inside a table.</summary>
    private static DocPosition? Edge(WordDocument d, StoryId story, BlockPath path, Table t, int by)
    {
        for (var r = by > 0 ? 0 : t.Rows.Length - 1; r >= 0 && r < t.Rows.Length; r += by)
            for (var c = by > 0 ? 0 : t.Rows[r].Cells.Length - 1; c >= 0 && c < t.Rows[r].Cells.Length; c += by)
                if (t.Rows[r].Cells[c].Props.Merge != VerticalMerge.Continue) return InCell(d, story, path, r, c, by);
        return null;
    }

    private static DocPosition InCell(WordDocument d, StoryId story, BlockPath table, int row, int cell, int by) =>
        by > 0 ? d.FirstIn(story, table.CellOf(row, cell)) : d.LastIn(story, table.CellOf(row, cell)).At(0);

    /// <summary>The object that is the whole selection: a picture, shape or equation clicked on.</summary>
    public static (DocPosition At, InlineObject Object)? ObjectIn(WordDocument d, DocRange r)
    {
        if (r.IsEmpty || r.Start.Path != r.End.Path || r.End.Offset != r.Start.Offset + 1) return null;
        return d.ParagraphAt(r.Start).ObjectAtOffset(r.Start.Offset) is { } o and (DrawingObject or MathObject) ? (r.Start, o) : null;
    }
}
