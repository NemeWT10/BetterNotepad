using BetterNotepad.Office.Package;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Copying and pasting, moving text, export to HTML and plain text.
public sealed partial class DocumentEditor
{
    private readonly string _token = Guid.NewGuid().ToString("N");

    /// <summary>The selection (or a range) for the clipboard.</summary>
    public WordFragment Copy(DocRange? range = null)
    {
        var r = range is { } given ? Real(given) : Selection;
        var (blocks, inside, _) = Extraction.Run(Document, r);
        // links in the text of a header or note lead from that part
        var part = Document.Get(r.Story)!.Part;
        var body = new Story { Id = StoryId.Body, Part = part, Blocks = [.. blocks] };
        if (part != Document.Part)
        {
            // as a document of its own it has to start in the main part
            var package = Package.Fork();
            var editor = new DocumentEditor(Document, package);
            var import = new Import(editor, Document, Document, Package, true);
            body = new Story { Id = StoryId.Body, Part = Document.Part, Blocks = [.. import.Blocks(blocks, part, Document.Part)] };
            return new WordFragment(import.Document with { Body = body, LastSection = new SectionProps() }, package, inside, _token);
        }
        return new WordFragment(Document with { Body = body, LastSection = new SectionProps() }, Package, inside, _token);
    }

    /// <summary>Copies and deletes the selection.</summary>
    public WordFragment Cut()
    {
        var fragment = Copy();
        DeleteSelection(EditKind.Cut);
        return fragment;
    }

    private Block[] CopyBlocks(ref WordDocument d, Story like, string part)
    {
        var import = new Import(this, d, d, Package, true, like.Id.Kind);
        var blocks = import.Blocks(like.Blocks, like.Part, part);
        d = import.Document;
        return blocks;
    }

    private (Step Step, WordFragment Fragment, PasteMode Mode)? _lastPaste;

    /// <summary>
    /// Puts a fragment in place of the selection; the caret goes behind it. Without a <paramref name="mode"/> text from elsewhere takes
    /// the looks of this document, text of this document keeps its own.
    /// </summary>
    public void Paste(WordFragment fragment, PasteMode? mode = null)
    {
        var how = mode ?? (fragment.Token == _token ? PasteMode.Keep : PasteMode.Match);
        var before = Document;
        if (how == PasteMode.TextOnly) InsertPlainText(TextExport.Of([.. fragment.Blocks], fragment.EndsInside, fragment.Labels(), fragment.Document));
        else Paste(fragment, EditKind.Paste, how == PasteMode.Match);
        if (_group == 0 && _undo.Count > 0 && !ReferenceEquals(before, Document)) _lastPaste = (_undo[^1], fragment, how);
    }

    /// <summary>How the last step pasted, null when it was no paste: while this has a value the way can still be changed.</summary>
    public PasteMode? LastPasteMode => _lastPaste is { } l && _undo.Count > 0 && ReferenceEquals(_undo[^1], l.Step) && ReferenceEquals(l.Step.After, Document) ? l.Mode : null;

    /// <summary>Pastes the same again in another way, in place of the first time (one step remains). False when something else was done meanwhile.</summary>
    public bool ChangePaste(PasteMode mode)
    {
        if (LastPasteMode is null) return false;
        var fragment = _lastPaste!.Value.Fragment;
        Undo();
        Paste(fragment, mode);
        return true;
    }

    private void Paste(WordFragment fragment, EditKind kind, bool match = false) => Group(kind, () =>
    {
        // cells over cells: contents are replaced, the table stays one table
        if (fragment.Blocks is [Table cells] && !fragment.EndsInside && TableAtSelection() is var (table, target) && FillCells(fragment, cells, table, target)) return;
        if (!Selection.IsEmpty) DeleteSelection();
        var at = Caret;
        var part = Document.Get(at.Story)!.Part;
        var (source, styled) = (fragment.Blocks, Document);
        if (match) (source, styled) = PasteMatch.Run(fragment, Document, at, TypingFormat(at));
        var import = new Import(this, styled, fragment.Document, fragment.Package, fragment.Token == _token, at.Story.Kind, match);
        var blocks = import.Blocks(source, fragment.Document.Body.Part, part, at.Story.Kind == StoryKind.Body && !at.Path.InTable);
        var d = import.Document;
        if (blocks.Length == 0) return;
        var room = RoomAt(at);
        for (var i = 0; i < blocks.Length; i++)
            if (blocks[i] is Table t) blocks[i] = Fitted(t, room);
        var p = d.ParagraphAt(at);
        if (blocks is [Paragraph one] && fragment.EndsInside)
        {
            var into = ParaEdit.InsertContent(p, at.Offset, one);
            // an empty paragraph takes over the looks of what is pasted into it
            if (p.Text.Length == 0 && p.Props.Style is null && one.Props.NumId is null) into = into.With(props: one.Props with { PageBreakBefore = p.Props.PageBreakBefore });
            Apply(kind, d.WithBlock(at.Story, at.Path, into), at.At(at.Offset + one.Text.Length));
            return;
        }
        var (first, second) = ParaEdit.Split(p, at.Offset);
        second = second.Fresh().WithSection(p.Section);
        var result = new List<Block>();
        var rest = blocks.AsSpan();
        if (at.Offset > 0 || first.Marks.Length > 0)
        {
            first = first.WithSection(null);
            if (rest[0] is Paragraph head)
            {
                result.Add(ParaEdit.Join(first.Text.Length == 0 ? first.With(props: head.Props, markProps: head.MarkProps) : first, head).WithSection(head.Section));
                rest = rest[1..];
            }
            else result.Add(first);
        }
        result.AddRange(rest);
        DocPosition caret;
        var index = at.Path.Last;
        if (fragment.EndsInside && result[^1] is Paragraph tail)
        {
            var end = tail.Text.Length;
            result[^1] = second.Text.Length == 0 && second.Marks.Length == 0 ? tail.WithSection(second.Section) : ParaEdit.Join(tail.With(props: second.Props, markProps: second.MarkProps),
                second).WithSection(second.Section);
            caret = new DocPosition(at.Story, at.Path.WithLast(index + result.Count - 1), end);
        }
        else
        {
            caret = new DocPosition(at.Story, at.Path.WithLast(index + result.Count), 0);
            result.Add(at.Offset == 0 && first.Marks.Length == 0 ? p : second);
        }
        // two tables must not touch
        var before = d.ContainerArray(at.Story, at.Path.Container);
        if (result[0] is Table && index > 0 && before[index - 1] is Table)
        {
            result.Insert(0, new Paragraph { Text = "", Runs = [] });
            caret = new DocPosition(at.Story, at.Path.WithLast(caret.Path.Last + 1), caret.Offset);
        }
        Apply(kind, d.Splice(at.Story, at.Path.Container, index, 1, [.. result]), caret);
    });

    /// <summary>Puts copied cells over those from the selected one on, adding rows when needed. False when they do not fit side by side.</summary>
    private bool FillCells(WordFragment fragment, Table cells, BlockPath path, CellBlock target)
    {
        var t = target.Grid.Table;
        int row = target.Top, cell = target.Cells.First().Cell;
        if (cells.Rows.Any(r => r.Cells.Any(c => c.Props.Span > 1 || c.Props.Merge != VerticalMerge.None))) return false;
        var wide = cells.Rows.Max(r => r.Cells.Length);
        for (var r = row; r < Math.Min(t.Rows.Length, row + cells.Rows.Length); r++)
            if (t.Rows[r].Cells.Length < cell + wide || t.Rows[r].Cells.Skip(cell).Take(wide).Any(c => c.Props.Merge != VerticalMerge.None)) return false;
        var import = new Import(this, Document, fragment.Document, fragment.Package, fragment.Token == _token, Selection.Story.Kind);
        var with = (Table)import.Blocks([cells], fragment.Document.Body.Part, Document.Get(Selection.Story)!.Part)[0];
        var missing = row + cells.Rows.Length - t.Rows.Length;
        if (missing > 0) t = WithRows(t, new CellBlock(target.Grid, t.Rows.Length - 1, t.Rows.Length, 0, int.MaxValue), true, missing);
        var rows = (TableRow[])t.Rows.Clone();
        for (var r = 0; r < with.Rows.Length; r++)
        {
            var now = (TableCell[])rows[row + r].Cells.Clone();
            for (var c = 0; c < with.Rows[r].Cells.Length; c++) now[cell + c] = now[cell + c].With(blocks: with.Rows[r].Cells[c].Blocks);
            rows[row + r] = rows[row + r].With(cells: now);
        }
        var d = import.Document.WithBlock(Selection.Story, path, t.With(rows: rows));
        Apply(EditKind.Paste, d, d.LastIn(Selection.Story, path.CellOf(row + with.Rows.Length - 1, cell + with.Rows[^1].Cells.Length - 1)));
        return true;
    }

    /// <summary>A table that is wider than the room it gets, narrowed with all its columns in proportion; tables in its cells too.</summary>
    internal static Table Fitted(Table t, int room)
    {
        var grid = new TableGrid(t);
        var widths = grid.Widths(room);
        var total = widths.Sum();
        if (total > room + 20)
        {
            var boxes = new TableBoxes(grid, widths);
            boxes.Scale(room / (double)total);
            t = boxes.ToTable() ?? t;
            t = t.With(t.Props with
            {
                Indent = t.Props.Indent is > 0 or < -200 ? null : t.Props.Indent, Width = t.Props.Width is { Type: "pct", Value: > 5000 } ? new WWidth(5000, "pct") : t.Props.Width,
            });
            grid = new TableGrid(t);
            widths = grid.Widths(room);
        }
        if (!t.Rows.Any(r => r.Cells.Any(c => c.Blocks.Any(b => b is Table)))) return t;
        return WithCells(t, AllCells(grid), (g, c) => !c.Blocks.Any(b => b is Table) ? c
            : c.With(blocks: [.. c.Blocks.Select(b => b is Table inner ? Fitted(inner, Math.Max(600, widths.Skip(g.Column).Take(g.Span).Sum() - 216)) : b)]));
    }

    /// <summary>Moves (or copies) a range to another place, as dragging with the mouse does; the moved text is selected.</summary>
    public void Move(DocRange range, DocPosition to, bool copy = false)
    {
        (range, to) = (Real(range), Document.Nearest(to));
        if (range.IsEmpty || (range.Story == to.Story && to >= range.Start && to <= range.End)) return;
        // nor into a box that is part of what is moved
        for (var host = to; host.Story.Kind == StoryKind.TextBox && Document.HostOf(host.Story) is { } h;)
        {
            host = h;
            if (host.Story == range.Story && host >= range.Start && host < range.End) return;
        }
        Group(EditKind.Move, () =>
        {
            var fragment = Copy(range);
            // a mark remembers the place while the text in front of it goes away
            var mark = new InlineMark { Kind = MarkKind.Raw, Raw = "", Value = "field" };
            Apply(EditKind.Move, Document.WithBlock(to.Story, to.Path, ParaEdit.AddMark(Document.ParagraphAt(to), to.Offset, mark, true)), Selection);
            if (!copy)
            {
                var (d, at) = RangeDelete.Run(Document, range);
                Apply(EditKind.Move, d, at);
            }
            var place = Document.Paragraphs(to.Story).Select(x => (x.Path, Mark: x.Paragraph.Marks.FirstOrDefault(m => ReferenceEquals(m.Mark, mark)))).First(x => x.Mark.Mark is not null);
            var start = new DocPosition(to.Story, place.Path, place.Mark.Offset);
            Apply(EditKind.Move, Document.WithBlock(to.Story, place.Path, ParaEdit.RemoveMarks(Document.ParagraphAt(start), m => ReferenceEquals(m, mark))), start);
            Paste(fragment, EditKind.Move);
            var moved = new DocRange(start, Caret);
            // a caption goes with its picture or table, also at its new place
            if (start.Path.Container == Caret.Path.Container)
                Apply(EditKind.Move, Tied(Document, to.Story, start.Path.Container, start.Path.Last - 1, Caret.Path.Last + 1), moved);
            Select(moved);
        });
    }

    /// <summary>The range (or the whole story of the caret, when nothing is selected) as plain text: list numbers included, cells divided by tabs.</summary>
    public string ToPlainText(DocRange? range = null)
    {
        var (blocks, inside, labels) = Extraction.Run(Document, Range(range));
        return TextExport.Of(blocks, inside, labels, Document);
    }

    /// <summary>The same as clean HTML: a fragment without html and body tags, formatting inline, pictures inside of it.</summary>
    public string ToHtml(DocRange? range = null)
    {
        var r = Range(range);
        var (blocks, _, labels) = Extraction.Run(Document, r);
        return new HtmlExport(Document, Package, Document.Get(r.Story)!.Part, labels).Of(blocks);
    }

    /// <summary>A range given from outside, with its ends at places that exist.</summary>
    private DocRange Real(DocRange r) => new(Document.Nearest(r.Anchor), Document.Nearest(r.Focus));

    private DocRange Range(DocRange? range) => range is { } r ? Real(r) : (Selection.IsEmpty ? new DocRange(Document.Start(Selection.Story), Document.End(Selection.Story)) : Selection);
}
