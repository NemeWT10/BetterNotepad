using System.Collections.Immutable;
using System.Runtime.InteropServices;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Finds blocks by path and makes new document versions with some of them replaced; everything else is shared.</summary>
public static class BlockTree
{
    private static readonly Paragraph EmptyParagraph = new() { Text = "", Runs = [] };

    internal static Block[] BlocksOf(Story s) => ImmutableCollectionsMarshal.AsArray(s.Blocks) ?? [];

    /// <summary>The blocks of a story or cell.</summary>
    public static IReadOnlyList<Block> Container(this WordDocument d, StoryId story, BlockPath container) => ContainerArray(d, story, container);

    internal static Block[] ContainerArray(this WordDocument d, StoryId story, BlockPath container)
    {
        var blocks = BlocksOf(d.Get(story) ?? throw new ArgumentException($"The document has no {story.Kind} {story.Key}."));
        for (var i = 0; i + 2 < container.Length; i += 3) blocks = ((Table)blocks[container[i]]).Rows[container[i + 1]].Cells[container[i + 2]].Blocks;
        return blocks;
    }

    public static Block BlockAt(this WordDocument d, StoryId story, BlockPath path) => ContainerArray(d, story, path.Container)[path.Last];

    public static Paragraph ParagraphAt(this WordDocument d, DocPosition p) => (Paragraph)BlockAt(d, p.Story, p.Path);

    /// <summary>Between the two halves of an emoji or another rare character there is no place for the caret.</summary>
    private static bool SplitsPair(string text, int offset) => offset > 0 && offset < text.Length && char.IsLowSurrogate(text[offset]) && char.IsHighSurrogate(text[offset - 1]);

    /// <summary>Is this a real place in the document (a paragraph, and the offset inside of it)?</summary>
    public static bool IsValid(this WordDocument d, DocPosition p)
    {
        if (d.Get(p.Story) is not { } s || p.Path.Length % 3 != 1) return false;
        var blocks = BlocksOf(s);
        for (var i = 0;; i += 3)
        {
            if (p.Path[i] < 0 || p.Path[i] >= blocks.Length) return false;
            var b = blocks[p.Path[i]];
            if (i + 1 == p.Path.Length) return b is Paragraph q && p.Offset >= 0 && p.Offset <= q.Text.Length && !SplitsPair(q.Text, p.Offset);
            if (b is not Table t || p.Path[i + 1] < 0 || p.Path[i + 1] >= t.Rows.Length) return false;
            var cells = t.Rows[p.Path[i + 1]].Cells;
            if (p.Path[i + 2] < 0 || p.Path[i + 2] >= cells.Length) return false;
            blocks = cells[p.Path[i + 2]].Blocks;
        }
    }

    internal static WordDocument WithStory(this WordDocument d, Story s) =>
        s.Id.Kind switch { StoryKind.Body => d with { Body = s }, StoryKind.TextBox => d.WithBox(s), _ => d with { Stories = d.Stories.SetItem(s.Id, s) } };

    internal static WordDocument WithBlock(this WordDocument d, StoryId story, BlockPath path, Block with) => Splice(d, story, path.Container, path.Last, 1, [with]);

    /// <summary>Replaces blocks of a container. A cell or story always keeps a paragraph at its end.</summary>
    internal static WordDocument Splice(this WordDocument d, StoryId story, BlockPath container, int index, int count, ReadOnlySpan<Block> with)
    {
        var s = d.Get(story)!;
        return d.WithStory(s.With(Splice(BlocksOf(s), container.Span, index, count, with)));
    }

    private static Block[] Splice(Block[] blocks, ReadOnlySpan<int> path, int index, int count, ReadOnlySpan<Block> with)
    {
        if (path.Length > 0)
        {
            var copy = (Block[])blocks.Clone();
            var t = (Table)blocks[path[0]];
            var row = t.Rows[path[1]];
            var cell = row.Cells[path[2]];
            var cells = (TableCell[])row.Cells.Clone();
            cells[path[2]] = cell.With(blocks: Splice(cell.Blocks, path[3..], index, count, with));
            var rows = (TableRow[])t.Rows.Clone();
            rows[path[1]] = row.With(cells: cells);
            copy[path[0]] = t.With(rows: rows);
            return copy;
        }
        var n = blocks.Length - count + with.Length;
        var endsRight = n > 0 && (index + count < blocks.Length ? blocks[^1] : with.Length > 0 ? with[^1] : blocks[index - 1]) is Paragraph;
        var result = new Block[endsRight ? n : n + 1];
        Array.Copy(blocks, result, index);
        with.CopyTo(result.AsSpan(index));
        Array.Copy(blocks, index + count, result, index + with.Length, blocks.Length - index - count);
        if (!endsRight) result[^1] = EmptyParagraph.With();
        return result;
    }

    /// <summary>A block with every paragraph in it replaced by a function; the same block when none changes.</summary>
    internal static Block Map(Block b, Func<Paragraph, Paragraph> change)
    {
        if (b is Paragraph p) return change(p);
        if (b is not Table t) return b;
        TableRow[]? rows = null;
        for (var r = 0; r < t.Rows.Length; r++)
        {
            TableCell[]? cells = null;
            for (var c = 0; c < t.Rows[r].Cells.Length; c++)
            {
                var old = t.Rows[r].Cells[c].Blocks;
                Block[]? blocks = null;
                for (var i = 0; i < old.Length; i++)
                    if (Map(old[i], change) is var now && !ReferenceEquals(now, old[i])) (blocks ??= (Block[])old.Clone())[i] = now;
                if (blocks is not null) (cells ??= (TableCell[])t.Rows[r].Cells.Clone())[c] = t.Rows[r].Cells[c].With(blocks: blocks);
            }
            if (cells is not null) (rows ??= (TableRow[])t.Rows.Clone())[r] = t.Rows[r].With(cells: cells);
        }
        return rows is null ? t : t.With(rows: rows);
    }

    // ───────────── walking ─────────────

    /// <summary>Every paragraph of a container in document order, those in nested tables included.</summary>
    public static IEnumerable<(BlockPath Path, Paragraph Paragraph)> Paragraphs(IReadOnlyList<Block> blocks, BlockPath container)
    {
        for (var i = 0; i < blocks.Count; i++)
            switch (blocks[i])
            {
                case Paragraph p: yield return (container.Block(i), p); break;
                case Table t:
                    var path = container.Block(i);
                    for (var r = 0; r < t.Rows.Length; r++)
                        for (var c = 0; c < t.Rows[r].Cells.Length; c++)
                            foreach (var x in Paragraphs(t.Rows[r].Cells[c].Blocks, path.CellOf(r, c))) yield return x;
                    break;
            }
    }

    public static IEnumerable<(BlockPath Path, Paragraph Paragraph)> Paragraphs(this WordDocument d, StoryId story) =>
        d.Get(story) is { } s ? Paragraphs(BlocksOf(s), BlockPath.Root) : [];

    /// <summary>The stories in a fixed order: body, headers and footers, notes, comments; behind each one those of the text boxes in it.</summary>
    public static IEnumerable<Story> AllStories(this WordDocument d)
    {
        foreach (var s in d.Stories.Values.OrderBy(s => s.Id.Kind).ThenBy(s => s.Id.Key, StringComparer.Ordinal).Prepend(d.Body))
        {
            yield return s;
            foreach (var box in BoxTree.BoxesIn(s)) yield return box;
        }
    }

    public static DocPosition Start(this WordDocument d, StoryId story) => FirstIn(d, story, BlockPath.Root);

    public static DocPosition End(this WordDocument d, StoryId story) => LastIn(d, story, BlockPath.Root);

    /// <summary>The first place for the caret in a container.</summary>
    public static DocPosition FirstIn(this WordDocument d, StoryId story, BlockPath container)
    {
        var (path, _) = Paragraphs(ContainerArray(d, story, container), container).First();
        return new DocPosition(story, path, 0);
    }

    public static DocPosition LastIn(this WordDocument d, StoryId story, BlockPath container)
    {
        // the last block of a container is always a paragraph
        var blocks = ContainerArray(d, story, container);
        return new DocPosition(story, container.Block(blocks.Length - 1), ((Paragraph)blocks[^1]).Text.Length);
    }

    /// <summary>The nearest real place to one that may have been left without its paragraph.</summary>
    public static DocPosition Nearest(this WordDocument d, DocPosition p)
    {
        if (d.IsValid(p)) return p;
        if (d.Get(p.Story) is not { } s) return d.Start(StoryId.Body);
        var blocks = BlocksOf(s);
        var container = BlockPath.Root;
        for (var i = 0; i < p.Path.Length; i += 3)
        {
            var at = Math.Clamp(p.Path[i], 0, blocks.Length - 1);
            if (blocks[at] is Table t && i + 2 < p.Path.Length)
            {
                var r = Math.Clamp(p.Path[i + 1], 0, t.Rows.Length - 1);
                var c = Math.Clamp(p.Path[i + 2], 0, t.Rows[r].Cells.Length - 1);
                container = container.Block(at).CellOf(r, c);
                blocks = t.Rows[r].Cells[c].Blocks;
                continue;
            }
            for (var k = at; k < blocks.Length; k++)
                if (blocks[k] is Paragraph q)
                {
                    var offset = k == p.Path[i] ? Math.Clamp(p.Offset, 0, q.Text.Length) : 0;
                    return new DocPosition(p.Story, container.Block(k), SplitsPair(q.Text, offset) ? offset - 1 : offset);
                }
        }
        return d.LastIn(p.Story, container);
    }
}

/// <summary>Copies of model objects with something changed. A changed block has no <see cref="Block.Source"/> any more but keeps its origin.</summary>
internal static class ModelCopies
{
    public static Story With(this Story s, Block[] blocks) => new()
    {
        Id = s.Id, Part = s.Part, Blocks = ImmutableCollectionsMarshal.AsImmutableArray(blocks), Attributes = s.Attributes, Source = s.Source, NoteType = s.NoteType,
    };

    public static Paragraph With(this Paragraph p, string? text = null, RunSpan[]? runs = null, ObjectAt[]? objects = null, MarkAt[]? marks = null, ParaProps? props = null,
        RunProps? markProps = null) => new()
    {
        Text = text ?? p.Text, Runs = runs ?? p.Runs, Objects = objects ?? p.Objects, Marks = marks ?? p.Marks, Props = props ?? p.Props, MarkProps = markProps ?? p.MarkProps, Section = p.Section,
        Attributes = p.Attributes, Origin = p.Origin,
    };

    public static Paragraph WithSection(this Paragraph p, SectionProps? section) => new()
    {
        Text = p.Text, Runs = p.Runs, Objects = p.Objects, Marks = p.Marks, Props = p.Props, MarkProps = p.MarkProps, Section = section, Attributes = p.Attributes, Origin = p.Origin,
    };

    public static Paragraph WithAttributes(this Paragraph p, string? attributes) => new()
    {
        Text = p.Text, Runs = p.Runs, Objects = p.Objects, Marks = p.Marks, Props = p.Props, MarkProps = p.MarkProps, Section = p.Section, Attributes = attributes, Origin = p.Origin,
    };

    /// <summary>The same content as a new paragraph: no place in the file, no ids, no section.</summary>
    public static Paragraph Fresh(this Paragraph p) => new()
    {
        Text = p.Text, Runs = p.Runs, Objects = p.Objects, Marks = p.Marks, Props = p.Props, MarkProps = p.MarkProps,
    };

    public static Table With(this Table t, TableProps? props = null, int[]? grid = null, TableRow[]? rows = null) => new()
    {
        Props = props ?? t.Props, Grid = grid ?? t.Grid, Rows = rows ?? t.Rows, Origin = t.Origin,
    };

    public static TableRow With(this TableRow r, RowProps? props = null, TableCell[]? cells = null) => new()
    {
        Props = props ?? r.Props, Cells = cells ?? r.Cells, Attributes = r.Attributes, Origin = r.Origin,
    };

    public static TableCell With(this TableCell c, CellProps? props = null, Block[]? blocks = null) => new() { Props = props ?? c.Props, Blocks = blocks ?? c.Blocks, Origin = c.Origin };
}
