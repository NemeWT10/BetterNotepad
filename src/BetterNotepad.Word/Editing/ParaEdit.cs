using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Edits of a single paragraph as pure functions: spans go on covering the text, objects and marks move along.</summary>
internal static class ParaEdit
{
    private static int _nextPair = 1 << 24;

    /// <summary>A number linking the start and end of a new link, field or wrapper; far from those the reader gives out.</summary>
    public static int NewPair() => Interlocked.Increment(ref _nextPair);

    // ───────────── marks ─────────────

    /// <summary>Marks whose raw XML is a start or end tag: they have to nest inside one paragraph.</summary>
    public static bool IsTag(InlineMark m) => m.Kind is MarkKind.LinkStart or MarkKind.LinkEnd or MarkKind.WrapStart or MarkKind.WrapEnd || IsSimpleField(m);

    /// <summary>A w:fldSimple: a tag around its result, unlike fields made of separate characters.</summary>
    public static bool IsSimpleField(InlineMark m) => m.Kind switch
    {
        MarkKind.FieldStart => !m.Raw.Contains("fldChar", StringComparison.Ordinal),
        MarkKind.FieldEnd => m.Raw.StartsWith("</", StringComparison.Ordinal),
        _ => false,
    };

    /// <summary>Tags, and fields made of characters: those may span paragraphs, but Word refuses a file where one crosses a link.</summary>
    private static bool Nests(InlineMark m) => IsTag(m) || m.Kind is MarkKind.FieldStart or MarkKind.FieldEnd;

    /// <summary>
    /// The paragraph without fields that begin or end half inside a link (after a link was cut in two, or text of one was deleted): what
    /// they showed stays as text.
    /// </summary>
    public static Paragraph Uncross(Paragraph p)
    {
        if (!Array.Exists(p.Marks, m => m.Mark.Kind == MarkKind.LinkStart) || !Array.Exists(p.Marks, m => m.Mark.Kind is MarkKind.FieldStart or MarkKind.FieldEnd)) return p;
        var open = new List<InlineMark>();
        HashSet<int>? bad = null;
        foreach (var (_, m) in p.Marks)
            switch (m.Kind)
            {
                case MarkKind.LinkStart: open.Add(m); break;
                case MarkKind.FieldStart when !IsSimpleField(m): open.Add(m); break;
                case MarkKind.LinkEnd:
                    var at = open.FindLastIndex(o => o.Kind == MarkKind.LinkStart && o.Id == m.Id);
                    if (at < 0) break;
                    foreach (var o in open.Skip(at + 1))
                        if (o.Kind == MarkKind.FieldStart) (bad ??= []).Add(o.Id);
                    open.RemoveRange(at, open.Count - at);
                    break;
                case MarkKind.FieldEnd when !IsSimpleField(m):
                    var start = open.FindLastIndex(o => o.Kind == MarkKind.FieldStart && o.Id == m.Id);
                    if (open.Skip(start + 1).Any(o => o.Kind == MarkKind.LinkStart)) (bad ??= []).Add(m.Id);
                    if (start >= 0) open.RemoveAt(start);
                    break;
            }
        return bad is null ? p : RemoveMarks(p, m => m.Kind is MarkKind.FieldStart or MarkKind.FieldEnd && bad.Contains(m.Id));
    }

    public static bool IsStart(InlineMark m) => m.Kind is MarkKind.LinkStart or MarkKind.WrapStart or MarkKind.FieldStart or MarkKind.BookmarkStart or MarkKind.CommentStart;

    public static bool IsEnd(InlineMark m) => m.Kind is MarkKind.LinkEnd or MarkKind.WrapEnd or MarkKind.FieldEnd or MarkKind.BookmarkEnd or MarkKind.CommentEnd;

    /// <summary>What belongs together: start and end of a pair have the same key; null = stands alone.</summary>
    public static (char Kind, int Id)? KeyOf(InlineMark m) => m.Kind switch
    {
        MarkKind.LinkStart or MarkKind.LinkEnd => ('l', m.Id),
        MarkKind.WrapStart or MarkKind.WrapEnd => ('w', m.Id),
        MarkKind.FieldStart or MarkKind.FieldEnd => ('f', m.Id),
        MarkKind.BookmarkStart or MarkKind.BookmarkEnd => ('b', m.Id),
        MarkKind.CommentStart or MarkKind.CommentEnd => ('c', m.Id),
        _ => null,
    };

    private static bool IsControl(InlineMark m) => m.Kind is MarkKind.WrapStart or MarkKind.WrapEnd && (m.Value == "sdt" || (m.Value is null && m.Raw.Contains("sdt>", StringComparison.Ordinal)));

    /// <summary>
    /// Where among the marks at an offset typed text goes (an index into <see cref="Paragraph.Marks"/>): behind a link or field that
    /// ends there, in front of one that begins, inside a bookmark that begins, inside a content control.
    /// </summary>
    public static int SlotAt(Paragraph p, int offset)
    {
        var marks = p.Marks;
        var lo = FirstMarkAt(marks, offset);
        var hi = lo;
        while (hi < marks.Length && marks[hi].Offset == offset) hi++;
        if (lo == hi) return lo;
        int best = lo, bestCost = int.MaxValue;
        for (var slot = lo; slot <= hi; slot++)
        {
            var cost = 0;
            for (var i = lo; i < hi; i++)
            {
                var m = marks[i].Mark;
                var before = i < slot;
                var other = KeyOf(m) is null ? -1 : Partner(marks, i, lo, hi);
                if (other >= 0)
                {
                    // start and end both here: an empty field or bookmark stays empty, an empty content control is filled
                    if (!IsStart(m)) continue;
                    var inside = i < slot && slot <= other;
                    cost += IsControl(m) ? inside ? 0 : 5 : inside ? 20 : 0;
                    continue;
                }
                cost += m.Kind switch
                {
                    MarkKind.LinkEnd or MarkKind.FieldEnd => before ? 0 : 10,
                    MarkKind.LinkStart or MarkKind.FieldStart => before ? 10 : 0,
                    MarkKind.BookmarkEnd or MarkKind.CommentEnd or MarkKind.CommentReference => before ? 0 : 1,
                    MarkKind.BookmarkStart or MarkKind.CommentStart => before ? 0 : 1,
                    MarkKind.WrapEnd => IsControl(m) ? before ? 5 : 0 : before ? 0 : 1,
                    MarkKind.WrapStart => IsControl(m) ? before ? 0 : 4 : before ? 1 : 0,
                    _ => 0,
                };
            }
            if (cost > bestCost) continue;
            bestCost = cost;
            best = slot;
        }
        return best;
    }

    public static int FirstMarkAt(MarkAt[] marks, int offset)
    {
        int lo = 0, hi = marks.Length;
        while (lo < hi)
        {
            var mid = (lo + hi) / 2;
            if (marks[mid].Offset < offset) lo = mid + 1;
            else hi = mid;
        }
        return lo;
    }

    /// <summary>The index of the other end of a pair between two indexes, -1 when it is not there.</summary>
    public static int Partner(MarkAt[] marks, int of, int lo, int hi)
    {
        var key = KeyOf(marks[of].Mark);
        var start = IsStart(marks[of].Mark);
        for (var i = start ? of + 1 : lo; i < (start ? hi : of); i++)
            if (KeyOf(marks[i].Mark) == key && IsStart(marks[i].Mark) != start) return i;
        return -1;
    }

    // ───────────── spans ─────────────

    /// <summary>Collects spans, joining neighbors with equal formatting.</summary>
    public struct Spans(int capacity)
    {
        private readonly List<RunSpan> _list = new(capacity);

        public readonly int End => _list.Count == 0 ? 0 : _list[^1].End;

        public readonly void Add(int length, RunProps props)
        {
            if (length <= 0) return;
            var end = End + length;
            if (_list.Count > 0 && (ReferenceEquals(_list[^1].Props, props) || _list[^1].Props == props)) _list[^1] = new RunSpan(end, _list[^1].Props);
            else _list.Add(new RunSpan(end, props));
        }

        /// <summary>The formatting of characters <paramref name="from"/>…<paramref name="to"/> of a paragraph.</summary>
        public readonly void Add(RunSpan[] runs, int from, int to)
        {
            var at = 0;
            foreach (var r in runs)
            {
                int a = Math.Max(at, from), b = Math.Min(r.End, to);
                if (b > a) Add(b - a, r.Props);
                at = r.End;
                if (at >= to) break;
            }
        }

        public readonly RunSpan[] ToArray() => [.. _list];
    }

    // ───────────── text ─────────────

    public static Paragraph Insert(Paragraph p, int offset, string text, RunProps props, int slot = -1)
    {
        if (text.Length == 0) return p;
        if (slot < 0) slot = SlotAt(p, offset);
        var spans = new Spans(p.Runs.Length + 2);
        spans.Add(p.Runs, 0, offset);
        spans.Add(text.Length, props);
        spans.Add(p.Runs, offset, p.Text.Length);
        return p.With(p.Text.Insert(offset, text), spans.ToArray(), Shift(p.Objects, offset, text.Length), Shift(p.Marks, slot, text.Length));
    }

    public static Paragraph InsertObject(Paragraph p, int offset, InlineObject o, RunProps props, int slot = -1)
    {
        var q = Insert(p, offset, "\uFFFC", props, slot);
        var at = 0;
        while (at < q.Objects.Length && q.Objects[at].Offset < offset) at++;
        return q.With(objects: [.. q.Objects[..at], new ObjectAt(offset, o), .. q.Objects[at..]]);
    }

    /// <summary>Puts the content of another paragraph (text, formatting, objects, marks) into this one.</summary>
    public static Paragraph InsertContent(Paragraph p, int offset, Paragraph what, int slot = -1)
    {
        if (what.Text.Length == 0 && what.Marks.Length == 0) return p;
        if (slot < 0) slot = SlotAt(p, offset);
        var n = what.Text.Length;
        var spans = new Spans(p.Runs.Length + what.Runs.Length + 1);
        spans.Add(p.Runs, 0, offset);
        spans.Add(what.Runs, 0, n);
        spans.Add(p.Runs, offset, p.Text.Length);
        return p.With(p.Text.Insert(offset, what.Text), spans.ToArray(),
            [.. p.Objects.Where(o => o.Offset < offset), .. what.Objects.Select(o => new ObjectAt(o.Offset + offset, o.Object)), .. p.Objects.Where(o => o.Offset >= offset).Select(o =>
                new ObjectAt(o.Offset + n, o.Object))],
            [.. p.Marks[..slot], .. what.Marks.Select(m => new MarkAt(m.Offset + offset, m.Mark)), .. p.Marks[slot..].Select(m => new MarkAt(m.Offset + n, m.Mark))]);
    }

    private static ObjectAt[] Shift(ObjectAt[] objects, int from, int by)
    {
        if (objects.Length == 0 || objects[^1].Offset < from) return objects;
        return [.. objects.Select(o => o.Offset < from ? o : new ObjectAt(o.Offset + by, o.Object))];
    }

    private static MarkAt[] Shift(MarkAt[] marks, int fromIndex, int by)
    {
        if (fromIndex >= marks.Length) return marks;
        var copy = (MarkAt[])marks.Clone();
        for (var i = fromIndex; i < copy.Length; i++) copy[i] = new MarkAt(copy[i].Offset + by, copy[i].Mark);
        return copy;
    }

    /// <summary>Takes characters out. Marks inside move to the gap, except those <paramref name="drop"/> names.</summary>
    public static Paragraph Remove(Paragraph p, int from, int to, IReadOnlySet<InlineMark>? drop = null)
    {
        if (from == to && drop is null) return p;
        var spans = new Spans(p.Runs.Length);
        spans.Add(p.Runs, 0, from);
        spans.Add(p.Runs, to, p.Text.Length);
        var marks = p.Marks;
        if (marks.Length > 0)
            marks = [.. marks.Where(m => drop is null || !drop.Contains(m.Mark)).Select(m => m.Offset <= from ? m : new MarkAt(m.Offset >= to ? m.Offset - (to - from) : from, m.Mark))];
        var objects = p.Objects.Length == 0 ? p.Objects
            : [.. p.Objects.Where(o => o.Offset < from || o.Offset >= to).Select(o => o.Offset < from ? o : new ObjectAt(o.Offset - (to - from), o.Object))];
        return p.With(p.Text.Remove(from, to - from), spans.ToArray(), objects, marks);
    }

    /// <summary>
    /// The content from one place to another as a paragraph of its own (properties and all, but no place in the file). Marks from
    /// index <paramref name="firstMark"/> up to <paramref name="endMark"/>.
    /// </summary>
    public static Paragraph Slice(Paragraph p, int from, int to, int firstMark, int endMark)
    {
        var spans = new Spans(p.Runs.Length);
        spans.Add(p.Runs, from, to);
        return p.With(p.Text[from..to], spans.ToArray(), [.. p.Objects.Where(o => o.Offset >= from && o.Offset < to).Select(o => new ObjectAt(o.Offset - from, o.Object))],
            [.. p.Marks[firstMark..endMark].Select(m => new MarkAt(Math.Clamp(m.Offset, from, to) - from, m.Mark))]);
    }

    /// <summary><paramref name="a"/> with the content of <paramref name="b"/> behind it; properties of <paramref name="a"/>.</summary>
    public static Paragraph Join(Paragraph a, Paragraph b)
    {
        var spans = new Spans(a.Runs.Length + b.Runs.Length);
        spans.Add(a.Runs, 0, a.Text.Length);
        spans.Add(b.Runs, 0, b.Text.Length);
        var n = a.Text.Length;
        return a.With(a.Text + b.Text, spans.ToArray(), b.Objects.Length == 0 ? a.Objects : [.. a.Objects, .. b.Objects.Select(o => new ObjectAt(o.Offset + n, o.Object))],
            b.Marks.Length == 0 ? a.Marks : [.. a.Marks, .. b.Marks.Select(m => new MarkAt(m.Offset + n, m.Mark))]);
    }

    /// <summary>
    /// Cuts a paragraph in two. Tags open at the cut (a link, a revision) are closed in the first part and opened again in the second;
    /// a content control or simple field stays in the first part.
    /// </summary>
    public static (Paragraph First, Paragraph Second) Split(Paragraph p, int offset, int slot = -1)
    {
        if (slot < 0) slot = SlotAt(p, offset);
        var first = Slice(p, 0, offset, 0, slot);
        var second = Slice(p, offset, p.Text.Length, slot, p.Marks.Length);
        // the tags open at the cut, outermost first
        var open = new List<InlineMark>();
        for (var i = 0; i < slot; i++)
        {
            var m = p.Marks[i].Mark;
            if (!IsTag(m)) continue;
            if (IsStart(m)) open.Add(m);
            else open.RemoveAll(o => KeyOf(o) == KeyOf(m));
        }
        if (open.Count == 0) return (first, second);
        var closing = new List<MarkAt>();
        var opening = new List<MarkAt>();
        var drop = new HashSet<InlineMark>(ReferenceEqualityComparer.Instance);
        var rename = new Dictionary<InlineMark, InlineMark>(ReferenceEqualityComparer.Instance);
        foreach (var o in open)
        {
            var end = p.Marks.Skip(slot).First(m => KeyOf(m.Mark) == KeyOf(o)).Mark;
            closing.Insert(0, new MarkAt(offset, end));
            var again = o.Kind == MarkKind.LinkStart || (o.Kind == MarkKind.WrapStart && !IsControl(o));
            if (!again)
            {
                drop.Add(end);
                continue;
            }
            var id = NewPair();
            opening.Add(new MarkAt(0, Copy(o, id)));
            rename[end] = Copy(end, id);
        }
        return (first.With(marks: [.. first.Marks, .. closing]),
            second.With(marks: [.. opening, .. second.Marks.Where(m => !drop.Contains(m.Mark)).Select(m => rename.TryGetValue(m.Mark, out var r) ? new MarkAt(m.Offset, r) : m)]));
    }

    public static InlineMark Copy(InlineMark m, int id, string? raw = null, string? value = null) => new() { Kind = m.Kind, Raw = raw ?? m.Raw, Id = id, Value = value ?? m.Value, Locked = m.Locked };

    /// <summary>Changes the formatting of characters; the same paragraph when nothing changes.</summary>
    public static Paragraph Format(Paragraph p, int from, int to, Func<RunProps, RunProps> change)
    {
        if (from >= to) return p;
        var spans = new Spans(p.Runs.Length + 2);
        var at = 0;
        var changed = false;
        foreach (var r in p.Runs)
        {
            int a = Math.Max(at, from), b = Math.Min(r.End, to);
            if (a >= b) spans.Add(r.End - at, r.Props);
            else
            {
                var with = change(r.Props);
                changed |= with != r.Props;
                spans.Add(a - at, r.Props);
                spans.Add(b - a, with);
                spans.Add(r.End - b, r.Props);
            }
            at = r.End;
        }
        return changed ? p.With(runs: spans.ToArray()) : p;
    }

    /// <summary>Replaces characters one to one (case changes); objects and marks stay.</summary>
    public static Paragraph WithSameLengthText(Paragraph p, string text) => text == p.Text ? p : p.With(text);

    /// <summary>Puts marks at an offset, in front of or behind the ones already there.</summary>
    public static Paragraph AddMark(Paragraph p, int offset, InlineMark mark, bool behind)
    {
        var at = FirstMarkAt(p.Marks, behind ? offset + 1 : offset);
        return p.With(marks: [.. p.Marks[..at], new MarkAt(offset, mark), .. p.Marks[at..]]);
    }

    public static Paragraph RemoveMarks(Paragraph p, Func<InlineMark, bool> which) => p.Marks.Any(m => which(m.Mark)) ? p.With(marks: [.. p.Marks.Where(m => !which(m.Mark))]) : p;

    /// <summary>
    /// Puts a tag pair around a stretch of text. Where the stretch crosses other tags it is cut into pieces, each with a pair of its
    /// own, so that everything goes on nesting.
    /// </summary>
    public static Paragraph Wrap(Paragraph p, int from, int to, Func<int, (InlineMark Start, InlineMark End)> make)
    {
        if (from >= to) return p;
        // the indexes among the marks where the wrapper begins and ends: around pairs that lie in the stretch as a whole, inside of others
        int low = FirstMarkAt(p.Marks, from), first = FirstMarkAt(p.Marks, from + 1), last = FirstMarkAt(p.Marks, to);
        for (var i = last; i < p.Marks.Length && p.Marks[i].Offset == to; i++)
        {
            if (!Nests(p.Marks[i].Mark)) continue;
            if (!IsEnd(p.Marks[i].Mark) || Partner(p.Marks, i, low, p.Marks.Length) < 0) break;
            last = i + 1;
        }
        for (var i = first - 1; i >= low; i--)
        {
            if (!Nests(p.Marks[i].Mark)) continue;
            if (!IsStart(p.Marks[i].Mark) || Partner(p.Marks, i, 0, last) < 0) break;
            first = i;
        }
        var pieces = new List<(int Offset, int Index, bool Start)>();
        var beginOffset = from;
        var beginIndex = first;
        for (var i = first; i < last; i++)
        {
            if (!Nests(p.Marks[i].Mark)) continue;
            var partner = Partner(p.Marks, i, 0, p.Marks.Length);
            if (partner >= first && partner < last) continue; // a whole pair inside
            Close(p.Marks[i].Offset, i);
            beginOffset = p.Marks[i].Offset;
            beginIndex = i + 1;
        }
        Close(to, last);
        var result = new List<MarkAt>(p.Marks.Length + pieces.Count);
        var next = 0;
        InlineMark? pendingEnd = null;
        for (var i = 0; i <= p.Marks.Length; i++)
        {
            for (; next < pieces.Count && pieces[next].Index == i; next++)
            {
                if (pieces[next].Start)
                {
                    var (s, e) = make(NewPair());
                    result.Add(new MarkAt(pieces[next].Offset, s));
                    pendingEnd = e;
                }
                else result.Add(new MarkAt(pieces[next].Offset, pendingEnd!));
            }
            if (i < p.Marks.Length) result.Add(p.Marks[i]);
        }
        return p.With(marks: [.. result]);

        void Close(int offset, int index)
        {
            if (offset <= beginOffset) return;
            pieces.Add((beginOffset, beginIndex, true));
            pieces.Add((offset, index, false));
        }
    }
}
