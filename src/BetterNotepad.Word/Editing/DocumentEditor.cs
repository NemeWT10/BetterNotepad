using BetterNotepad.Office.Package;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>What a step did, for the texts of undo and redo (the app names them).</summary>
public enum EditKind
{
    Typing, Delete, Paste, Cut, Move, Format, ParagraphFormat, Style, List, Table, Image, Break, PageSetup, HeaderFooter, Link, Bookmark, Note, Comment, Caption, Reference, Contents, Equation,
    Field, Replace, Insert, AutoCorrect,
}

public enum ChangeCause { Edit, Undo, Redo }

public enum StoryChangeKind { Changed, Added, Removed }

/// <summary>
/// The top level blocks of a story that are different now: <paramref name="OldCount"/> blocks from <paramref name="Start"/> on became
/// <paramref name="NewCount"/>. All others are the same objects as before.
/// </summary>
public readonly record struct StoryChange(StoryId Story, int Start, int OldCount, int NewCount, StoryChangeKind Kind = StoryChangeKind.Changed);

/// <summary>One change of the document as the layout needs to know it.</summary>
public sealed class DocumentChange
{
    public required WordDocument Before { get; init; }
    public required WordDocument After { get; init; }
    public required IReadOnlyList<StoryChange> Stories { get; init; }
    public required EditKind Kind { get; init; }
    public ChangeCause Cause { get; init; }

    /// <summary>A style, a list definition or a setting changed: everything may look different.</summary>
    public bool Formatting => !ReferenceEquals(Before.Styles, After.Styles) || !ReferenceEquals(Before.Numbering, After.Numbering) || Before.Settings != After.Settings;

    /// <summary>The last section changed (page size, margins, headers). Other sections end with a paragraph and show up in <see cref="Stories"/>.</summary>
    public bool LastSection => !ReferenceEquals(Before.LastSection, After.LastSection);
}

/// <summary>
/// Edits a document: holds the current version, the selection and the way back. Every public operation is one undo step and raises
/// <see cref="Changed"/> once. Meant for one thread (the UI's); the versions it hands out are immutable and safe anywhere.
/// </summary>
public sealed partial class DocumentEditor
{
    private const int MaxSteps = 1000, TypingPauseMs = 2000, TypingRun = 80;

    private sealed class Step
    {
        public required WordDocument Before { get; set; }
        public required DocRange SelectionBefore { get; init; }
        public required WordDocument After { get; set; }
        public required DocRange SelectionAfter { get; set; }
        public required EditKind Kind { get; init; }
        /// <summary>More of the same may join: typed text, deleted characters.</summary>
        public string? Joins { get; set; }
        public long Time { get; set; }
        public int Count { get; set; }
    }

    private readonly List<Step> _undo = [], _redo = [];
    private readonly TimeProvider _clock;
    private WordDocument _saved;
    private RunProps? _pending;
    private int _group;
    private EditKind _groupKind;
    private Step? _groupStep;

    public DocumentEditor(WordDocument document, OfficePackage package, TimeProvider? clock = null)
    {
        Document = _saved = document;
        Package = package;
        _clock = clock ?? TimeProvider.System;
        Selection = new DocRange(document.Start(StoryId.Body));
    }

    /// <summary>The current version. Immutable: keep it to lay it out or save it in the background.</summary>
    public WordDocument Document { get; private set; }

    /// <summary>The file it came from. New pictures and links are put in at once (saving leaves out what is not used in the end).</summary>
    public OfficePackage Package { get; }

    public DocRange Selection { get; private set; }

    public DocPosition Caret => Selection.Focus;

    /// <summary>Formatting chosen without a selection, for the next typed text; null = as the text around.</summary>
    public RunProps? PendingFormat => _pending;

    /// <summary>After every step, also undone ones, with what changed.</summary>
    public event Action<DocumentChange>? Changed;

    /// <summary>The selection or the pending formatting is another one (after <see cref="Changed"/> when both happen).</summary>
    public event Action? SelectionChanged;

    // ───────────── selection ─────────────

    public void Select(DocPosition at) => Select(new DocRange(at));

    /// <summary>Moves the selection; places that do not exist are moved to the nearest one that does.</summary>
    public void Select(DocRange range)
    {
        var anchor = Document.Nearest(range.Anchor);
        var focus = range.Focus.Story == range.Anchor.Story ? Document.Nearest(range.Focus) : anchor;
        range = new DocRange(anchor, focus);
        if (range == Selection) return;
        Selection = range;
        _pending = null;
        Seal();
        SelectionChanged?.Invoke();
    }

    /// <summary>The next typed text starts a new undo step.</summary>
    public void Seal()
    {
        if (_undo.Count > 0) _undo[^1].Joins = null;
    }

    // ───────────── history ─────────────

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;
    public EditKind? UndoKind => _undo.Count > 0 ? _undo[^1].Kind : null;
    public EditKind? RedoKind => _redo.Count > 0 ? _redo[^1].Kind : null;

    /// <summary>Is the document different from the one last saved (or opened)? Undoing back to it makes it unmodified again.</summary>
    public bool IsModified => !ReferenceEquals(Document, _saved);

    public void MarkSaved() => MarkSaved(Document);

    /// <summary>The version that was written to disk (saving in the background may finish after more was typed).</summary>
    public void MarkSaved(WordDocument version)
    {
        _saved = version;
        Seal();
    }

    public bool Undo() => Move(_undo, _redo, ChangeCause.Undo);

    public bool Redo() => Move(_redo, _undo, ChangeCause.Redo);

    private bool Move(List<Step> from, List<Step> to, ChangeCause cause)
    {
        if (from.Count == 0 || _group > 0) return false;
        var step = from[^1];
        from.RemoveAt(from.Count - 1);
        step.Joins = null;
        to.Add(step);
        var before = Document;
        (Document, Selection) = cause == ChangeCause.Undo ? (step.Before, step.SelectionBefore) : (step.After, step.SelectionAfter);
        _pending = null;
        Raise(before, step.Kind, cause);
        SelectionChanged?.Invoke();
        return true;
    }

    /// <summary>Several operations as one undo step and one change event.</summary>
    public void Group(EditKind kind, Action operations)
    {
        if (_group++ == 0)
        {
            _groupKind = kind;
            _groupStep = new Step { Before = Document, SelectionBefore = Selection, After = Document, SelectionAfter = Selection, Kind = kind };
        }
        try
        {
            operations();
        }
        catch
        {
            // half of a group must not stay behind
            if (_group == 1) (Document, Selection) = (_groupStep!.Before, _groupStep.SelectionBefore);
            throw;
        }
        finally
        {
            if (--_group == 0)
            {
                var step = _groupStep!;
                _groupStep = null;
                if (!ReferenceEquals(Document, step.Before))
                {
                    step.After = Document;
                    step.SelectionAfter = Selection;
                    Push(step);
                    Raise(step.Before, _groupKind, ChangeCause.Edit);
                    SelectionChanged?.Invoke();
                }
                else if (Selection != step.SelectionBefore) SelectionChanged?.Invoke();
            }
        }
    }

    /// <summary>
    /// What the operations change joins the last undo step: no step of its own, what can be redone stays. For corrections the layout
    /// makes after a change (a picture gets another anchor), which undo has to take back together with it. False when nothing
    /// changed — also when there is no step to join: a document that was only opened is not changed behind the user's back.
    /// </summary>
    public bool Amend(Action operations)
    {
        if (_group == 0 && _undo.Count == 0) return false;
        var (before, selection, pending) = (Document, Selection, _pending);
        if (_group > 0)
        {
            operations();
            return !ReferenceEquals(before, Document);
        }
        var last = _undo[^1];
        var joins = last.Joins;
        _group++;
        try
        {
            operations();
        }
        catch
        {
            (Document, Selection) = (before, selection);
            throw;
        }
        finally
        {
            _group--;
            last.Joins = joins; // typing goes on in the same step
        }
        if (Selection == selection) _pending = pending;
        var changed = !ReferenceEquals(before, Document);
        if (changed)
        {
            last.After = Document;
            last.SelectionAfter = Selection;
            if (_redo.Count > 0) _redo[^1].Before = Document;
            Raise(before, last.Kind, ChangeCause.Edit);
        }
        if (Selection != selection) SelectionChanged?.Invoke();
        return changed;
    }

    private void Push(Step step)
    {
        _redo.Clear();
        _lastPaste = null;
        _undo.Add(step);
        if (_undo.Count > MaxSteps) _undo.RemoveAt(0);
    }

    /// <summary>Makes a new version the current one. <paramref name="joins"/>: steps with the same word melt into one while the caret goes on from where it was.</summary>
    private void Apply(EditKind kind, WordDocument after, DocRange selection, string? joins = null)
    {
        var before = Document;
        if (ReferenceEquals(before, after))
        {
            if (selection != Selection)
            {
                Selection = selection;
                if (_group == 0) SelectionChanged?.Invoke();
            }
            return;
        }
        after = DropOrphans(before, after);
        if (selection.Anchor.Story != selection.Focus.Story) selection = new DocRange(selection.Focus);
        if (!after.IsValid(selection.Anchor) || !after.IsValid(selection.Focus)) selection = new DocRange(after.Nearest(selection.Anchor), after.Nearest(selection.Focus));
        var was = Selection;
        Document = after;
        Selection = selection;
        if (_group > 0) return;
        var now = _clock.GetTimestamp();
        if (joins is not null && _undo.Count > 0 && _undo[^1] is { Joins: { } j } last && j == joins && _redo.Count == 0 && last.SelectionAfter == was && last.Count < TypingRun
            && _clock.GetElapsedTime(last.Time, now).TotalMilliseconds < TypingPauseMs)
        {
            last.After = after;
            last.SelectionAfter = selection;
            last.Time = now;
            last.Count++;
        }
        else Push(new Step { Before = before, SelectionBefore = was, After = after, SelectionAfter = selection, Kind = kind, Joins = joins, Time = now, Count = 1 });
        Raise(before, kind, ChangeCause.Edit);
        if (selection != was) SelectionChanged?.Invoke();
    }

    private void Apply(EditKind kind, WordDocument after, DocPosition caret, string? joins = null) => Apply(kind, after, new DocRange(caret), joins);

    // ───────────── what changed ─────────────

    private void Raise(WordDocument before, EditKind kind, ChangeCause cause) =>
        Changed?.Invoke(new DocumentChange { Before = before, After = Document, Stories = Difference(before, Document), Kind = kind, Cause = cause });

    /// <summary>The changed blocks of every story: what is the same object at both ends did not change.</summary>
    internal static List<StoryChange> Difference(WordDocument before, WordDocument after)
    {
        var list = new List<StoryChange>();
        if (Between(before.Body, after.Body) is { } body) list.Add(body);
        if (ReferenceEquals(before.Stories, after.Stories))
        {
            AddBoxes(list, before, after);
            return list;
        }
        foreach (var (id, s) in after.Stories)
            if (!before.Stories.TryGetValue(id, out var was)) list.Add(new StoryChange(id, 0, 0, s.Blocks.Length, StoryChangeKind.Added));
            else if (Between(was, s) is { } c) list.Add(c);
        foreach (var (id, s) in before.Stories)
            if (!after.Stories.ContainsKey(id)) list.Add(new StoryChange(id, 0, s.Blocks.Length, 0, StoryChangeKind.Removed));
        AddBoxes(list, before, after);
        return list;
    }

    /// <summary>
    /// Text of boxes that is different in the changed blocks. A box is changed together with the paragraph it hangs on; one that came or
    /// went does so with that paragraph and is not named.
    /// </summary>
    private static void AddBoxes(List<StoryChange> list, WordDocument before, WordDocument after)
    {
        for (var i = 0; i < list.Count; i++)
        {
            var c = list[i];
            if (c.Kind != StoryChangeKind.Changed) continue;
            Dictionary<long, DrawingObject>? was = null;
            foreach (var g in Drawings(before.Get(c.Story)!, c.Start, c.OldCount)) (was ??= [])[g.Id] = g;
            if (was is null) continue;
            foreach (var g in Drawings(after.Get(c.Story)!, c.Start, c.NewCount))
            {
                if (!was.TryGetValue(g.Id, out var old) || ReferenceEquals(old, g)) continue;
                for (var k = 0; k < Math.Min(old.Boxes.Length, g.Boxes.Length); k++)
                    if (Between(StoryId.TextBox(g.Id, k), [.. old.Boxes[k].Blocks], [.. g.Boxes[k].Blocks]) is { } inside) list.Add(inside);
            }
        }

        static IEnumerable<DrawingObject> Drawings(Story s, int start, int count) =>
            BlockTree.Paragraphs(BlockTree.BlocksOf(s)[start..(start + count)], BlockPath.Root).SelectMany(static x => x.Paragraph.Objects).Select(static o => o.Object).OfType<DrawingObject>().Where(static g => g.Boxes.Length > 0);
    }

    private static StoryChange? Between(Story was, Story now)
    {
        if (ReferenceEquals(was, now)) return null;
        Block[] a = BlockTree.BlocksOf(was), b = BlockTree.BlocksOf(now);
        return a == b ? null : Between(now.Id, a, b);
    }

    private static StoryChange? Between(StoryId story, Block[] a, Block[] b)
    {
        var min = Math.Min(a.Length, b.Length);
        var start = 0;
        while (start < min && ReferenceEquals(a[start], b[start])) start++;
        if (start == a.Length && start == b.Length) return null;
        var end = 0;
        while (end < min - start && ReferenceEquals(a[^(end + 1)], b[^(end + 1)])) end++;
        return new StoryChange(story, start, a.Length - start - end, b.Length - start - end);
    }

    /// <summary>What a changed stretch of a story refers to and which pairs begin and end in it.</summary>
    private sealed class Contents
    {
        public readonly HashSet<StoryId> Stories = [];
        public readonly Dictionary<(char, int), int> Pairs = [];
        /// <summary>Pairs whose end comes before their start (merging cells may turn them round).</summary>
        public readonly HashSet<(char, int)> Reversed = [];
        private readonly HashSet<(char, int)> _ended = [];
        public int Sections;

        public void Add(Block[] blocks, int start, int count)
        {
            for (var i = start; i < start + count; i++)
                switch (blocks[i])
                {
                    case Paragraph p:
                        if (p.Section is not null) Sections++;
                        foreach (var o in p.Objects)
                            if (o.Object is NoteReference n) Stories.Add(n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id));
                            // comments of files that have some in a box go with the box
                            else if (o.Object is DrawingObject g)
                                foreach (var text in g.Boxes)
                                    foreach (var (_, q) in BlockTree.Paragraphs(text.Blocks, BlockPath.Root))
                                        foreach (var m in q.Marks)
                                            if (m.Mark.Kind is MarkKind.CommentReference or MarkKind.CommentStart or MarkKind.CommentEnd) Stories.Add(StoryId.Comment(m.Mark.Id));
                        foreach (var m in p.Marks)
                        {
                            if (m.Mark.Kind is MarkKind.CommentReference or MarkKind.CommentStart or MarkKind.CommentEnd) Stories.Add(StoryId.Comment(m.Mark.Id));
                            if (ParaEdit.KeyOf(m.Mark) is { } key) Pair(key, ParaEdit.IsStart(m.Mark));
                        }
                        break;
                    case MarkerBlock b:
                        if (b.Kind is "commentRangeStart" or "commentRangeEnd") Stories.Add(StoryId.Comment(b.Id));
                        if (b.Pair == 0 && RangeDelete.KeyOf(b) is { } k) Pair(k, !b.IsEnd);
                        break;
                    case Table t:
                        foreach (var r in t.Rows)
                            foreach (var c in r.Cells) Add(c.Blocks, 0, c.Blocks.Length);
                        break;
                }
        }

        private void Pair((char, int) key, bool start)
        {
            var n = Pairs.GetValueOrDefault(key);
            if (!start && n <= 0) _ended.Add(key);
            else if (start && _ended.Contains(key)) Reversed.Add(key);
            Pairs[key] = n + (start ? 1 : -1);
        }
    }

    /// <summary>
    /// Whatever an operation did: notes and comments whose place in the text is gone go with it, a bookmark, comment range or field
    /// that lost one of its ends loses the other too, no field crosses a link, and sections keep the headers they showed.
    /// </summary>
    private static WordDocument DropOrphans(WordDocument before, WordDocument after)
    {
        foreach (var c in Difference(before, after))
        {
            if (c.Kind != StoryChangeKind.Changed) continue;
            if (c.Story.Kind == StoryKind.Comment)
            {
                // answers and "resolved" hang on the id of the comment's last paragraph
                after = after.WithStory(NewMarks.KeepParaId(before.Get(c.Story)!, after.Get(c.Story)!));
                continue;
            }
            var fresh = BlockTree.BlocksOf(after.Get(c.Story)!);
            Block[]? repaired = null;
            for (var i = c.Start; i < c.Start + c.NewCount; i++)
                if (BlockTree.Map(fresh[i], p => p.Source.Exists ? p : ParaEdit.Uncross(p)) is var b && !ReferenceEquals(b, fresh[i])) (repaired ??= (Block[])fresh.Clone())[i] = b;
            if (repaired is not null) after = after.WithStory(after.Get(c.Story)!.With(repaired));
            Contents was = new(), now = new();
            was.Add(BlockTree.BlocksOf(before.Get(c.Story)!), c.Start, c.OldCount);
            now.Add(BlockTree.BlocksOf(after.Get(c.Story)!), c.Start, c.NewCount);
            HashSet<(char, int)>? half = null;
            foreach (var key in was.Pairs.Keys)
                if (was.Pairs[key] != now.Pairs.GetValueOrDefault(key) || (now.Reversed.Contains(key) && !was.Reversed.Contains(key))) (half ??= []).Add(key);
            if (half is not null) after = WithoutPairs(after, c.Story, half);
            if (was.Sections > now.Sections) after = KeepHeaders(before, after);
            foreach (var id in was.Stories)
            {
                if (now.Stories.Contains(id) || !after.Stories.ContainsKey(id)) continue;
                if (id.Kind == StoryKind.Comment)
                {
                    // its sign may stand in a part that did not change
                    var number = int.Parse(id.Key, System.Globalization.CultureInfo.InvariantCulture);
                    if (after.Paragraphs(c.Story).Any(x => x.Paragraph.Marks.Any(m => m.Mark.Kind == MarkKind.CommentReference && m.Mark.Id == number))) continue;
                    after = WithoutPairs(after, c.Story, [('c', number)]);
                }
                after = WithoutStory(after, id);
            }
        }
        return after;
    }

    /// <summary>Removes the marks of some pairs all over a story.</summary>
    private static WordDocument WithoutPairs(WordDocument d, StoryId story, HashSet<(char, int)> keys)
    {
        var s = d.Get(story)!;
        var blocks = Clean(BlockTree.BlocksOf(s)).ToArray();
        return blocks.AsSpan().SequenceEqual(BlockTree.BlocksOf(s)) ? d : d.WithStory(s.With(blocks));

        IEnumerable<Block> Clean(Block[] blocks)
        {
            foreach (var b in blocks)
                switch (b)
                {
                    case Paragraph p: yield return ParaEdit.RemoveMarks(p, m => ParaEdit.KeyOf(m) is { } k && keys.Contains(k)); break;
                    case MarkerBlock { Pair: 0 } m when RangeDelete.KeyOf(m) is { } k && keys.Contains(k): break;
                    case Table t:
                        var rows = t.Rows.Select(r =>
                        {
                            var cells = r.Cells.Select(c => Clean(c.Blocks).ToArray() is var x && x.AsSpan().SequenceEqual(c.Blocks) ? c : c.With(blocks: x)).ToArray();
                            return cells.AsSpan().SequenceEqual(r.Cells) ? r : r.With(cells: cells);
                        }).ToArray();
                        yield return rows.AsSpan().SequenceEqual(t.Rows) ? t : t.With(rows: rows);
                        break;
                    default: yield return b; break;
                }
        }
    }

    private static WordDocument WithoutStory(WordDocument d, StoryId id)
    {
        d = d with { Stories = d.Stories.Remove(id) };
        if (id.Kind != StoryKind.Comment) return d;
        var number = int.Parse(id.Key, System.Globalization.CultureInfo.InvariantCulture);
        var comments = d.Comments.Remove(number);
        foreach (var reply in comments.Values.Where(x => x.ReplyTo == number)) comments = comments.SetItem(reply.Id, reply with { ReplyTo = null });
        return d with { Comments = comments };
    }
}
