using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>A stretch of one paragraph inside a selection; <paramref name="Mark"/>: the end of the paragraph is selected too.</summary>
public readonly record struct RangePart(BlockPath Path, Paragraph Paragraph, int From, int To, bool Mark)
{
    public bool IsWhole => From == 0 && To == Paragraph.Text.Length && Mark;
}

/// <summary>What a selection covers.</summary>
public static class Ranges
{
    /// <summary>
    /// The level both ends share: the container and the indexes of the blocks holding each end. The ends themselves may be deeper, in
    /// tables standing at those indexes.
    /// </summary>
    internal static (BlockPath Container, int First, int Last) Common(DocPosition a, DocPosition b)
    {
        var k = 0;
        while (k + 3 < Math.Min(a.Path.Length, b.Path.Length) && a.Path.Take(k + 3) == b.Path.Take(k + 3)) k += 3;
        return (a.Path.Take(k), a.Path[k], b.Path[k]);
    }

    /// <summary>The rectangle of cells when the ends are in different cells of the same table, else null.</summary>
    public static (BlockPath Table, CellBlock Cells)? CellsOf(this WordDocument d, DocRange r)
    {
        DocPosition a = r.Start, b = r.End;
        var (container, i, j) = Common(a, b);
        if (i != j || a.Path.Length <= container.Length + 1 || b.Path.Length <= container.Length + 1) return null;
        var path = container.Block(i);
        if (d.BlockAt(r.Story, path) is not Table t) return null;
        var k = container.Length;
        return (path, new TableGrid(t).Between(a.Path[k + 1], a.Path[k + 2], b.Path[k + 1], b.Path[k + 2]));
    }

    /// <summary>
    /// Every paragraph a selection touches with the selected stretch. Where the selection runs into or out of a table, whole rows
    /// count as selected; an empty selection gives the paragraph of the caret with an empty stretch.
    /// </summary>
    public static List<RangePart> PartsOf(this WordDocument d, DocRange r)
    {
        var parts = new List<RangePart>();
        DocPosition a = r.Start, b = r.End;
        if (a.Path == b.Path)
        {
            parts.Add(new RangePart(a.Path, d.ParagraphAt(a), a.Offset, b.Offset, false));
            return parts;
        }
        if (d.CellsOf(r) is { } cells)
        {
            foreach (var c in cells.Cells.Cells) AddAll(cells.Table.CellOf(c.Row, c.Cell), cells.Cells.Grid.Table.Rows[c.Row].Cells[c.Cell].Blocks);
            return parts;
        }
        var (container, first, last) = Common(a, b);
        var blocks = d.ContainerArray(r.Story, container);
        var k = container.Length;
        for (var i = first; i <= last; i++)
        {
            var path = container.Block(i);
            if (blocks[i] is Paragraph p)
            {
                var from = i == first ? a.Offset : 0;
                // an end at the start of a paragraph only takes in the end of the one before
                if (i == last && b.Offset == 0) break;
                parts.Add(new RangePart(path, p, from, i == last ? b.Offset : p.Text.Length, i < last));
            }
            else if (blocks[i] is Table t)
            {
                int top = i == first && a.Path.Length > k + 1 ? a.Path[k + 1] : 0, bottom = i == last && b.Path.Length > k + 1 ? b.Path[k + 1] : t.Rows.Length - 1;
                if (i == last && IsFirst(b, k)) break;
                for (var row = top; row <= bottom; row++)
                    for (var c = 0; c < t.Rows[row].Cells.Length; c++) AddAll(path.CellOf(row, c), t.Rows[row].Cells[c].Blocks);
            }
        }
        return parts;

        void AddAll(BlockPath container, Block[] blocks)
        {
            foreach (var (path, p) in BlockTree.Paragraphs(blocks, container)) parts.Add(new RangePart(path, p, 0, p.Text.Length, true));
        }
    }

    /// <summary>Is the position the very first one inside the block at level <paramref name="k"/>?</summary>
    internal static bool IsFirst(DocPosition p, int k)
    {
        if (p.Offset != 0) return false;
        for (var i = k + 1; i < p.Path.Length; i++)
            if (p.Path[i] != 0) return false;
        return true;
    }
}

/// <summary>
/// Deletes a selection the way Word does: paragraphs grow together, cells are emptied (whole tables between paragraphs disappear),
/// and nothing is left half — a bookmark, link, comment, field or content control goes when all of it was selected, else both of
/// its ends stay around what is left.
/// </summary>
internal sealed class RangeDelete
{
    private readonly record struct Entry(object Mark, (char, int)? Key, bool Start, bool AtA, bool AtB);

    private readonly HashSet<InlineMark> _drop = new(ReferenceEqualityComparer.Instance);
    private readonly HashSet<MarkerBlock> _dropBlocks = new(ReferenceEqualityComparer.Instance);
    private readonly List<InlineMark> _moved = [];
    private readonly List<MarkerBlock> _starts = [], _ends = [];

    public static (WordDocument Document, DocPosition Caret) Run(WordDocument d, DocRange r) => r.IsEmpty ? (d, r.Focus) : new RangeDelete().Delete(d, r);

    private (WordDocument, DocPosition) Delete(WordDocument d, DocRange r)
    {
        DocPosition a = r.Start, b = r.End;
        var story = r.Story;
        if (a.Path == b.Path)
        {
            var p = d.ParagraphAt(a);
            Decide(p.Marks.Where(m => m.Offset >= a.Offset && m.Offset <= b.Offset).Select(m => EntryOf(m.Mark, m.Offset == a.Offset, m.Offset == b.Offset)));
            return (d.WithBlock(story, a.Path, ParaEdit.Remove(p, a.Offset, b.Offset, _drop)), a);
        }
        if (d.CellsOf(r) is { } cells) return ClearCells(d, story, cells.Table, cells.Cells.Cells);

        var (container, i, j) = Ranges.Common(a, b);
        var blocks = d.ContainerArray(story, container);
        var k = container.Length;
        bool startHere = a.Path.Length == k + 1, endHere = b.Path.Length == k + 1, beforeTable = !endHere && Ranges.IsFirst(b, k);
        Decide(Entries(blocks, container, i, beforeTable ? j - 1 : j, a, b, k));

        var result = new List<Block>();
        Paragraph? head = null, tail = null;
        if (startHere)
        {
            var p = (Paragraph)blocks[i];
            head = a.Offset == p.Text.Length && !p.Marks.Any(m => _drop.Contains(m.Mark)) ? p : ParaEdit.Remove(p, a.Offset, p.Text.Length, _drop);
        }
        if (endHere)
        {
            var p = (Paragraph)blocks[j];
            tail = b.Offset == 0 && !p.Marks.Any(m => _drop.Contains(m.Mark)) ? p : ParaEdit.Remove(p, 0, b.Offset, _drop);
        }
        if (!startHere && a.Path[k + 1] == 0) Keep(blocks[i]);
        for (var n = i + 1; n < j; n++) Keep(blocks[n]);
        if (!endHere && !beforeTable && b.Path[k + 1] == ((Table)blocks[j]).Rows.Length - 1) Keep(blocks[j]);

        if (head is not null && tail is not null && (_starts.Count == 0 || _ends.Count == 0))
        {
            Paragraph joined;
            var marks = _moved.Select(m => new MarkAt(head.Text.Length, m)).ToArray();
            if (head.Text.Length == 0)
                // nothing left of the first paragraph: the second one stays what it is
                joined = head.Marks.Length + marks.Length == 0 ? tail : tail.With(marks: [.. head.Marks, .. marks.Select(m => new MarkAt(0, m.Mark)), .. tail.Marks]);
            else joined = ParaEdit.Join(marks.Length == 0 ? head : head.With(marks: [.. head.Marks, .. marks]), tail).WithSection(tail.Section);
            result.AddRange(_starts);
            result.Add(joined);
            result.AddRange(_ends);
            return (d.Splice(story, container, i, j - i + 1, [.. result]), new DocPosition(story, container.Block(i + _starts.Count), a.Offset));
        }

        DocPosition? caret = null;
        if (head is not null)
        {
            // a paragraph selected as a whole in front of a table goes too
            var gone = tail is null && head.Text.Length == 0 && head.Marks.Length == 0 && _moved.Count == 0 && beforeTable;
            if (!gone)
            {
                caret = new DocPosition(story, container.Block(i), a.Offset);
                result.Add(_moved.Count == 0 ? head : head.With(marks: [.. head.Marks, .. _moved.Select(m => new MarkAt(head.Text.Length, m))]));
                _moved.Clear();
            }
        }
        else if (a.Path[k + 1] > 0)
        {
            var t = (Table)blocks[i];
            result.Add(Emptied(t, a.Path[k + 1], t.Rows.Length - 1));
            caret = new DocPosition(story, container.Block(i).InCell(a.Path[k + 1], 0), 0);
        }
        result.AddRange(_ends);
        result.AddRange(_starts);
        if (tail is not null)
        {
            caret ??= new DocPosition(story, container.Block(i + result.Count), 0);
            result.Add(_moved.Count == 0 ? tail : tail.With(marks: [.. _moved.Select(m => new MarkAt(0, m)), .. tail.Marks]));
        }
        else
        {
            var t = (Table)blocks[j];
            var last = b.Path[k + 1];
            if (beforeTable || last < t.Rows.Length - 1)
            {
                if (_moved.Count > 0) result.Add(Holder());
                caret ??= new DocPosition(story, container.Block(i + result.Count).InCell(0, 0), 0);
                result.Add(beforeTable ? t : Emptied(t, 0, last));
            }
            else if (_moved.Count > 0 || caret is null)
            {
                // everything went: one empty paragraph remains for the caret and for what could not go
                caret ??= new DocPosition(story, container.Block(i + result.Count), 0);
                result.Add(Holder());
            }
        }
        var after = d.Splice(story, container, i, j - i + 1, [.. result]);
        return (after, after.Nearest(caret!.Value));

        Paragraph Holder() => new() { Text = "", Runs = [], Marks = [.. _moved.Select(m => new MarkAt(0, m))] };
    }

    // ───────────── what goes and what stays ─────────────

    private static Entry EntryOf(object mark, bool atA, bool atB) => mark switch
    {
        InlineMark m => new Entry(m, ParaEdit.KeyOf(m), ParaEdit.IsStart(m), atA, atB),
        MarkerBlock b => new Entry(b, KeyOf(b), !b.IsEnd, false, false),
        _ => throw new ArgumentException("Not a mark."),
    };

    internal static (char, int)? KeyOf(MarkerBlock b) =>
        b.Pair != 0 ? ('s', b.Pair) : b.Kind switch { "bookmarkStart" or "bookmarkEnd" => ('b', b.Id), "commentRangeStart" or "commentRangeEnd" => ('c', b.Id), _ => null };

    /// <summary>All marks from <paramref name="a"/> to <paramref name="b"/>; in tables that hold an end, whole rows count.</summary>
    private static IEnumerable<Entry> Entries(Block[] blocks, BlockPath container, int first, int last, DocPosition a, DocPosition b, int k)
    {
        for (var i = first; i <= last; i++)
        {
            if (blocks[i] is Table t)
            {
                int top = i == first && a.Path.Length > k + 1 ? a.Path[k + 1] : 0, bottom = i == b.Path[k] && b.Path.Length > k + 1 ? b.Path[k + 1] : t.Rows.Length - 1;
                foreach (var e in Inside(t, top, bottom)) yield return e;
                continue;
            }
            if (blocks[i] is MarkerBlock m) yield return EntryOf(m, false, false);
            if (blocks[i] is not Paragraph p) continue;
            bool isA = i == first && a.Path.Length == k + 1, isB = i == b.Path[k] && b.Path.Length == k + 1;
            foreach (var x in p.Marks)
                if ((!isA || x.Offset >= a.Offset) && (!isB || x.Offset <= b.Offset)) yield return EntryOf(x.Mark, isA && x.Offset == a.Offset, isB && x.Offset == b.Offset);
        }
    }

    private static IEnumerable<Entry> Inside(Table t, int top, int bottom)
    {
        for (var r = top; r <= bottom; r++)
            foreach (var c in t.Rows[r].Cells)
                foreach (var e in Inside(c.Blocks)) yield return e;
    }

    private static IEnumerable<Entry> Inside(Block[] blocks)
    {
        foreach (var b in blocks)
            switch (b)
            {
                case Paragraph p:
                    foreach (var x in p.Marks) yield return EntryOf(x.Mark, false, false);
                    break;
                case MarkerBlock m: yield return EntryOf(m, false, false); break;
                case Table t:
                    foreach (var e in Inside(t, 0, t.Rows.Length - 1)) yield return e;
                    break;
            }
    }

    private void Decide(IEnumerable<Entry> entries)
    {
        var all = entries.ToList();
        var open = new Dictionary<(char, int), Entry>();
        var comments = new HashSet<int>();
        var ranged = new HashSet<int>();
        foreach (var e in all)
        {
            if (e.Key is not { } key) continue;
            if (key.Item1 == 'c') ranged.Add(key.Item2);
            if (e.Start)
            {
                open[key] = e;
                continue;
            }
            if (!open.Remove(key, out var start)) continue;
            // collapsed right at an edge: not inside the selection
            if ((start.AtA && e.AtA) || (start.AtB && e.AtB)) continue;
            // a content control whose text is replaced stays and is filled again
            if (key.Item1 == 'w' && start.AtA && e.AtB && start.Mark is InlineMark { Value: "sdt" }) continue;
            Drop(start);
            Drop(e);
            if (key.Item1 == 'c') comments.Add(key.Item2);
        }
        foreach (var e in all)
        {
            var edge = e.AtA || e.AtB;
            switch (e.Mark)
            {
                case InlineMark { Kind: MarkKind.CommentReference } m when comments.Contains(m.Id) || (!edge && !ranged.Contains(m.Id)): _drop.Add(m); break;
                case InlineMark { Kind: MarkKind.Raw, Value: not "field" } m when !edge: _drop.Add(m); break;
                case MarkerBlock b when e.Key is null: _dropBlocks.Add(b); break;
            }
        }

        void Drop(Entry e)
        {
            if (e.Mark is InlineMark m) _drop.Add(m);
            else _dropBlocks.Add((MarkerBlock)e.Mark);
        }
    }

    /// <summary>Saves what must outlive a block that is deleted whole.</summary>
    private void Keep(Block b)
    {
        switch (b)
        {
            case Paragraph p: _moved.AddRange(p.Marks.Select(m => m.Mark).Where(m => !_drop.Contains(m))); break;
            case MarkerBlock m when !_dropBlocks.Contains(m):
                if (Inline(m) is { } mark) _moved.Add(mark);
                else (m.IsEnd ? _ends : _starts).Add(m);
                break;
            case Table t:
                foreach (var r in t.Rows)
                    foreach (var c in r.Cells)
                        foreach (var x in c.Blocks) Keep(x);
                break;
        }
    }

    /// <summary>A bookmark or comment marker between blocks can also stand inside a paragraph.</summary>
    private static InlineMark? Inline(MarkerBlock m) => m.Kind switch
    {
        "bookmarkStart" => new InlineMark { Kind = MarkKind.BookmarkStart, Raw = m.Raw, Id = m.Id, Value = m.Name },
        "bookmarkEnd" => new InlineMark { Kind = MarkKind.BookmarkEnd, Raw = m.Raw, Id = m.Id },
        "commentRangeStart" => new InlineMark { Kind = MarkKind.CommentStart, Raw = m.Raw, Id = m.Id },
        "commentRangeEnd" => new InlineMark { Kind = MarkKind.CommentEnd, Raw = m.Raw, Id = m.Id },
        _ => null,
    };

    // ───────────── cells ─────────────

    private (WordDocument, DocPosition) ClearCells(WordDocument d, StoryId story, BlockPath path, IEnumerable<GridCell> cells)
    {
        var t = (Table)d.BlockAt(story, path);
        var list = cells.ToList();
        Decide(list.SelectMany(c => Inside(t.Rows[c.Row].Cells[c.Cell].Blocks)));
        var rows = (TableRow[])t.Rows.Clone();
        foreach (var g in list.GroupBy(c => c.Row))
        {
            var row = (TableCell[])rows[g.Key].Cells.Clone();
            foreach (var c in g) row[c.Cell] = Emptied(row[c.Cell]);
            rows[g.Key] = rows[g.Key].With(cells: row);
        }
        return (d.WithBlock(story, path, t.With(rows: rows)), new DocPosition(story, path.InCell(list[0].Row, list[0].Cell), 0));
    }

    private Table Emptied(Table t, int top, int bottom)
    {
        var rows = (TableRow[])t.Rows.Clone();
        for (var r = top; r <= bottom; r++) rows[r] = rows[r].With(cells: [.. rows[r].Cells.Select(Emptied)]);
        return t.With(rows: rows);
    }

    private TableCell Emptied(TableCell c)
    {
        var first = (Paragraph)c.Blocks.First(b => b is Paragraph);
        if (c.Blocks.Length == 1 && first.Text.Length == 0 && first.Marks.Length == 0) return c;
        var outer = _moved.Count;
        foreach (var b in c.Blocks) Keep(b);
        var marks = _moved.Skip(outer).Select(m => new MarkAt(0, m)).ToArray();
        _moved.RemoveRange(outer, _moved.Count - outer);
        return c.With(blocks: [first.With("", [], [], marks)]);
    }
}
