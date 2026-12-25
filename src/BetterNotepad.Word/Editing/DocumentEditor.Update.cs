using System.Globalization;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Bringing fields up to date: contents, caption numbers, references, page counts; captions that stay with what they describe.
public sealed partial class DocumentEditor
{
    /// <summary>
    /// Brings the fields this app can work out up to date: tables of contents and of figures, caption numbers, cross references, page
    /// references and the page count. Meant to be called at saving, printing and exporting: it joins the last undo step, and a document
    /// without changes stays without changes. Locked fields and everything outside of results are left alone; a reference whose target
    /// is gone keeps its text and is reported.
    /// </summary>
    /// <param name="pageOf">The page number shown at a place of the document as it is when this is called; null = pages are not known.</param>
    /// <param name="pages">How many pages the document has.</param>
    /// <param name="always">On the user's own wish (F9): also in an unchanged document, and as a step of its own.</param>
    public FieldUpdate UpdateFields(Func<DocPosition, string?>? pageOf = null, int? pages = null, bool always = false)
    {
        var before = Document;
        var lost = new List<LostReference>();
        if (!always && (!IsModified || _undo.Count == 0))
        {
            Results(Document, null, null, lost);
            return new FieldUpdate(false, lost);
        }
        if (always) Group(EditKind.Field, Update);
        else Amend(Update);
        return new FieldUpdate(!ReferenceEquals(before, Document), lost);

        void Update()
        {
            // the table of contents may get longer: places behind it are looked up where they were
            var page = pageOf;
            if (page is not null) RebuildContents(ref page);
            Refresh(EditKind.Field, Results(Document, page, pages, lost));
        }
    }

    /// <summary>
    /// Builds every table of contents anew from the present headings, with the page numbers shown at them. False when the document has
    /// none (or it is right already). When the new table is longer than before, pages may move: update once more after the layout.
    /// </summary>
    public bool UpdateContents(Func<DocPosition, string?> pageOf)
    {
        var before = Document;
        Group(EditKind.Contents, () =>
        {
            Func<DocPosition, string?>? page = pageOf;
            RebuildContents(ref page);
            Refresh(EditKind.Contents, Results(Document, page, null, null, contentsOnly: true));
        });
        return !ReferenceEquals(before, Document);
    }

    /// <summary>Takes a document with other results over, unless anything but results is different.</summary>
    private void Refresh(EditKind kind, WordDocument with)
    {
        if (OutsideFields.Same(Document, with)) Apply(kind, with, Selection);
    }

    // ───────────── contents ─────────────

    /// <summary>
    /// Puts new entries in where headings changed; a table that only shows old page numbers keeps its entries. Afterwards
    /// <paramref name="pageOf"/> takes places of the new document.
    /// </summary>
    private void RebuildContents(ref Func<DocPosition, string?>? pageOf)
    {
        var asked = pageOf!;
        var moved = new List<(int At, int Old, int New)>();
        pageOf = At;
        for (var next = 0; ContentsField(next) is var (first, last, mark, endAt, start);)
        {
            next = first + 1;
            if (mark.Locked) continue;
            var asItWas = Document;
            var blocks = BlockTree.BlocksOf(Document.Body);
            var (head, tail) = ((Paragraph)blocks[first], (Paragraph)blocks[last]);
            var (endMark, endOffset) = (tail.Marks[endAt].Mark, tail.Marks[endAt].Offset);
            // the end often stands at the beginning of the paragraph behind the table (an empty one, or the next heading): that one is not part of the table
            var beyond = first != last && endOffset == 0;
            // text goes on behind the end, in the paragraph of the last entry: only page numbers are brought up to date there
            if (!beyond && endOffset < tail.Text.Length) continue;
            var (from, to) = (first, beyond ? last - 1 : last);
            var was = blocks[from..(to + 1)];
            if (was.Any(static b => b is Paragraph { Section: not null })) continue; // a section ends within the table
            var code = FieldCode.Words(mark.Value!);
            var entries = Entries(code, At, null, p => p.Path.Top >= from && p.Path.Top <= to, was);
            var titles = TitlesOf(was, entries, code);
            blocks = BlockTree.BlocksOf(Document.Body); // headings may have got bookmarks
            tail = (Paragraph)blocks[last];
            endAt = Array.FindIndex(tail.Marks, m => m.Mark == endMark);
            var old = blocks[(first + titles)..(to + 1)];
            if (SameEntries([.. old.Where(static b => b is not MarkerBlock { Pair: 0 })], entries)) continue;
            // entries of a level the old table did not have get the tab stop of the others
            if (old.OfType<Paragraph>().FirstOrDefault()?.Props.Tabs is { } like)
                entries = [.. entries.Select(e => e.Props.Tabs is { } t && t != like && t.Items[^1].Kind == "right" && like.Items[^1].Kind == "right"
                    ? e.With(props: e.Props with { Tabs = new TabStops([.. t.Items[..^1], like.Items[^1]]) }) : e)];

            // marks between begin and end go with the old entries, but not one end of a pair that reaches out of them
            var startAt = Array.FindIndex(head.Marks, m => m.Mark == start.Mark);
            var gone = old.OfType<Paragraph>().SelectMany(p => p.Marks.Where((_, i) => (p != blocks[first] || i > startAt) && (p != tail || i < endAt))).Select(static m => m.Mark).ToList();
            var inTail = beyond ? tail.Marks[..endAt].Select(static m => m.Mark).ToList() : [];
            var pairs = gone.Concat(inTail).Select(ParaEdit.KeyOf).Where(static k => k is not null).GroupBy(static k => k).Where(static g => g.Count() > 1).Select(static g => g.Key).ToHashSet();
            var length = entries[^1].Text.Length;
            var left = gone.Where(m => ParaEdit.KeyOf(m) is { } k && !pairs.Contains(k)).Select(m => new MarkAt(length, m));
            entries[^1] = entries[^1].With(marks: beyond ? [.. entries[^1].Marks, .. left]
                : [.. entries[^1].Marks, .. left, new MarkAt(length, endMark), .. tail.Marks[(endAt + 1)..].Select(m => new MarkAt(length, m.Mark))]);
            if (titles == 0) entries[0] = entries[0].With(marks: [.. head.Marks[..(startAt + 1)], .. entries[0].Marks]);
            Block[] made = [.. entries, .. old.Where(static b => b is MarkerBlock { Pair: 0 })];
            var with = Document.Splice(StoryId.Body, BlockPath.Root, first + titles, old.Length, made);
            if (inTail.Exists(m => pairs.Contains(ParaEdit.KeyOf(m))))
                with = with.WithBlock(StoryId.Body, BlockPath.Root.Block(first + titles + made.Length), tail.With(marks: [.. tail.Marks.Where((m, i) => i >= endAt || !pairs.Contains(ParaEdit.KeyOf(m.Mark)))]));
            if (!OutsideFields.Same(asItWas, with))
            {
                // never seen, and never to be risked: this table stays as it was
                Apply(EditKind.Contents, asItWas, Selection);
                continue;
            }
            Apply(EditKind.Contents, with, Kept(Document, with, Selection));
            moved.Add((first + titles, old.Length, made.Length));
            next = first + titles + made.Length;
        }

        string? At(DocPosition p)
        {
            if (p.Story != StoryId.Body) return asked(p);
            var top = p.Path.Top;
            for (var i = moved.Count - 1; i >= 0; i--)
            {
                var (at, old, now) = moved[i];
                if (top >= at + now) top += old - now;
                else if (top >= at) return null; // in the new table itself
            }
            return asked(p with { Path = BlockPath.Of([top, .. p.Path.Span[1..]]) });
        }
    }

    /// <summary>The next top level contents field from a block on: its first and last block and its marks.</summary>
    private (int First, int Last, InlineMark Mark, int EndAt, MarkAt Start)? ContentsField(int from)
    {
        var blocks = BlockTree.BlocksOf(Document.Body);
        for (var i = from; i < blocks.Length; i++)
        {
            if (blocks[i] is not Paragraph p) continue;
            var start = p.Marks.FirstOrDefault(x => x.Mark.FieldType == "TOC");
            if (start.Mark is null || start.Offset > 0) continue;
            var wrappers = 0;
            for (var j = i; j < blocks.Length; j++)
            {
                // a contents field that is mixed up with tables or content controls is left alone
                if (blocks[j] is Table || (blocks[j] is MarkerBlock { Pair: not 0 } m && (wrappers += m.IsEnd ? -1 : 1) < 0)) break;
                if (blocks[j] is Paragraph q && Array.FindIndex(q.Marks, x => x.Mark.Kind == MarkKind.FieldEnd && x.Mark.Id == start.Mark.Id) is >= 0 and var e && wrappers == 0)
                    return (i, j, start.Mark, e, new MarkAt(0, start.Mark));
            }
        }
        return null;
    }

    /// <summary>
    /// How many paragraphs at the beginning of a table are its title ("Contents"), which some programs put inside of the field: they stay.
    /// A title has neither a page number nor the style of an entry, and no heading is called like it.
    /// </summary>
    private int TitlesOf(Block[] table, List<Paragraph> entries, List<string> code)
    {
        if (code.Contains("\\n")) return 0; // without page numbers nothing tells a title from an entry
        var n = 0;
        while (n < table.Length && table[n] is Paragraph p && !IsEntry(p)) n++;
        return n == table.Length || table[..n].Any(b => entries.Exists(e => e.Text.Split(Paragraph.Tab).Contains(((Paragraph)b).Text))) ? 0 : n;

        bool IsEntry(Paragraph p) => p.Text.Contains(Paragraph.Tab) || p.Marks.Any(static m => m.Mark.FieldType == "PAGEREF")
            || Document.Styles.Get(p.Props.Style)?.Name is { } style && (style.StartsWith("toc ", StringComparison.OrdinalIgnoreCase) && char.IsAsciiDigit(style[^1]) || style.Equals("table of figures", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Do the entries say what stands there already? Page numbers in fields of their own are brought up to date without new entries.</summary>
    private static bool SameEntries(Block[] now, List<Paragraph> then)
    {
        return now.Length == then.Count && now.Zip(then).All(x => x.First is Paragraph a && a.Props.Style == x.Second.Props.Style && Words(a) == Words(x.Second));

        static string Words(Paragraph p)
        {
            var i = Array.FindIndex(p.Marks, m => m.Mark.FieldType == "PAGEREF");
            if (i < 0) return p.Text;
            var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
            var target = FieldCode.Words(p.Marks[i].Mark.Value!).ElementAtOrDefault(1);
            return p.Text[..p.Marks[i].Offset] + "\0" + target + "\0" + (end < 0 ? "" : p.Text[p.Marks[end].Offset..]);
        }
    }

    // ───────────── results ─────────────

    /// <summary>Caption numbers only: what inserting or moving a caption changes.</summary>
    private WordDocument Numbered(WordDocument d) => Results(d, null, null, null);

    /// <summary>"Above" and "below" in the languages this app writes: a reference goes on in the one it was made in.</summary>
    private static readonly (string Above, string Below)[] Directions = [("above", "below"), ("powyżej", "poniżej")];

    private WordDocument Results(WordDocument d, Func<DocPosition, string?>? pageOf, int? pages, List<LostReference>? lost, bool contentsOnly = false)
    {
        if (!contentsOnly) d = CaptionNumbers(d); // first: references show them
        if (!HasField(d, "REF") && !HasField(d, "NOTEREF") && !HasField(d, "PAGEREF") && (pages is null || !HasField(d, "NUMPAGES"))) return d;
        var marks = Bookmarks(d, hidden: true).GroupBy(b => b.Name, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        if (pageOf is not null) d = Fields(d, "PAGEREF", (at, words, now) => Target(at, words, now) is { } b ? pageOf(b.Start) : null);
        else if (lost is not null)
            Fields(d, "PAGEREF", (at, words, now) =>
            {
                Target(at, words, now); // only to report what is gone
                return null;
            });
        if (contentsOnly) return d;
        var labels = new Dictionary<StoryId, Dictionary<BlockPath, string>>();
        d = Fields(d, "REF", (at, words, now) =>
        {
            if (Target(at, words, now) is not { } b) return null;
            if (words.Contains("\\p"))
            {
                DocPosition target = d.Outside(b.Start), here = d.Outside(at);
                var before = b.Start.Story == at.Story ? b.Start < at : target.Story != here.Story || target < here;
                var known = Directions.Append((Labels.Above, Labels.Below)).FirstOrDefault(x => now == x.Item1 || now == x.Item2);
                if (known.Item1 is not null) return before ? known.Item1 : known.Item2;
                return now == Placeholder ? before ? Labels.Above : Labels.Below : null;
            }
            if (words.Contains("\\r") || words.Contains("\\n") || words.Contains("\\w"))
            {
                if (!labels.TryGetValue(b.Start.Story, out var of)) labels[b.Start.Story] = of = ListLabels.Of(d, b.Start.Story);
                var label = of.TryGetValue(b.Start.Path, out var l) ? l.TrimEnd('.') : "0";
                // seen from elsewhere Word writes the numbers of the levels above in front ("1.a)")
                return now.EndsWith(label, StringComparison.Ordinal) && now != label ? null : label;
            }
            if (b.Start.Path != b.End.Path) return null; // several paragraphs: more than a word in a line
            var text = Plain(d, new DocRange(b.Start, b.End));
            return text.Length == 0 || text == now.Trim() ? null : text;
        });
        var notes = new Lazy<(IReadOnlyDictionary<int, string> Foot, IReadOnlyDictionary<int, string> End)>(() => (NoteNumbers(d, false), NoteNumbers(d, true)));
        d = Fields(d, "NOTEREF", (at, words, now) => Target(at, words, now) is { } b
            && d.ParagraphAt(b.Start).Objects.FirstOrDefault(o => o.Offset >= b.Start.Offset && o.Object is NoteReference).Object is NoteReference n
            ? (n.Endnote ? notes.Value.End : notes.Value.Foot).GetValueOrDefault(n.Id) : null);
        if (pages is { } count) d = Fields(d, "NUMPAGES", (_, words, _) => Numbering.FormatNumber(count, FormatOf(words)));
        return d;

        BookmarkInfo? Target(DocPosition at, List<string> words, string now)
        {
            if (words.Count < 2) return null;
            if (marks.TryGetValue(words[1], out var b)) return b;
            if (!words[1].StartsWith("_Toc", StringComparison.Ordinal)) lost?.Add(new LostReference(at, words[1], now)); // entries of a contents table are built anew anyway
            return null;
        }
    }

    /// <summary>What a reference shows between being put in and being worked out.</summary>
    private const string Placeholder = "1";

    private static string FormatOf(List<string> words) => FieldCode.After(words, "\\*") switch
    {
        "ROMAN" => "upperRoman", "roman" => "lowerRoman", "ALPHABETIC" => "upperLetter", "alphabetic" => "lowerLetter", _ => "decimal",
    };

    /// <summary>SEQ fields counted through the document; "\s 1" begins again at every heading of that level.</summary>
    private static WordDocument CaptionNumbers(WordDocument d)
    {
        if (!HasField(d, "SEQ")) return d;
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var chapter = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var headings = new Lazy<List<(int Level, BlockPath Path)>>(() => [.. HeadingsOf(d).Select(h => (h.Level, h.Position.Path))]);
        return Fields(d, "SEQ", (place, words, _) =>
        {
            if (words.Count < 2) return null;
            var name = words[1];
            var at = d.Outside(place);
            if (int.TryParse(FieldCode.After(words, "\\s"), CultureInfo.InvariantCulture, out var level) && at.Story == StoryId.Body)
            {
                var here = headings.Value.FindLastIndex(h => h.Level <= level && h.Path.CompareTo(at.Path) <= 0);
                if (chapter.GetValueOrDefault(name, -2) != here) counts[name] = 0;
                chapter[name] = here;
            }
            var n = counts.GetValueOrDefault(name);
            if (int.TryParse(FieldCode.After(words, "\\r"), CultureInfo.InvariantCulture, out var set)) n = set;
            else if (!words.Contains("\\c")) n++;
            counts[name] = n;
            return words.Contains("\\h") ? null : Numbering.FormatNumber(n, FormatOf(words));
        });
    }

    private static bool HasField(WordDocument d, string type) => d.AllStories().Any(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Any(x => x.Paragraph.Marks.Any(m => m.Mark.FieldType == type)));

    /// <summary>
    /// Gives every field of a type the result a function works out from its place, its instruction and what it shows now; null = as it
    /// is. Locked fields, and fields inside of locked ones, are not even asked about.
    /// </summary>
    private static WordDocument Fields(WordDocument d, string type, Func<DocPosition, List<string>, string, string?> result)
    {
        var changes = new Dictionary<StoryId, (List<RangePart> Parts, Dictionary<BlockPath, Paragraph> Now)>();
        // text of boxes is asked about where the box is anchored: captions are numbered in that order
        foreach (var s in d.AllStories().Where(static s => s.Id.Kind != StoryKind.TextBox))
        {
            var open = new HashSet<(StoryId, int)>();
            foreach (var (story, path, original) in BoxTree.InReadingOrder(s))
            {
                var p = original;
                for (var i = 0; i < p.Marks.Length; i++)
                {
                    var m = p.Marks[i].Mark;
                    if (m.Kind == MarkKind.FieldEnd) open.Remove((story, m.Id));
                    if (m.Kind != MarkKind.FieldStart) continue;
                    if (m.Locked) open.Add((story, m.Id));
                    if (m.FieldType != type || open.Any(x => x.Item1 == story)) continue;
                    var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
                    if (end < 0) continue;
                    int from = p.Marks[i].Offset, to = p.Marks[end].Offset;
                    var now = p.Text[from..to];
                    if (result(new DocPosition(story, path, from), FieldCode.Words(m.Value!), now) is not { } text || text == now) continue;
                    var props = to > from ? p.PropsAt(from) : TypingFormat(d, p, from);
                    // marks inside the old result go with it, but not one end of a pair that reaches out of it
                    var inner = new HashSet<InlineMark>(ReferenceEqualityComparer.Instance);
                    for (var k = i + 1; k < end; k++)
                        if (ParaEdit.KeyOf(p.Marks[k].Mark) is null || ParaEdit.Partner(p.Marks, k, i + 1, end) >= 0) inner.Add(p.Marks[k].Mark);
                    var with = ParaEdit.Insert(ParaEdit.Remove(p, from, to, inner), from, text, props, i + 1);
                    // only the result is another one: what stands before and behind it is as it was
                    if (with.Text == string.Concat(p.Text.AsSpan(0, from), text, p.Text.AsSpan(to))) p = with;
                }
                if (ReferenceEquals(p, original)) continue;
                if (!changes.TryGetValue(story, out var c)) changes[story] = c = ([], []);
                c.Parts.Add(new RangePart(path, original, 0, original.Text.Length, true));
                c.Now[path] = p;
            }
        }
        // a text before the boxes in it: they are parts of its paragraphs
        foreach (var s in d.AllStories().Select(static s => s.Id).ToList())
            if (changes.TryGetValue(s, out var c)) d = Change(d, s, c.Parts, x => c.Now[x.Path]);
        return d;
    }

    // ───────────── captions stay with their picture or table ─────────────

    private static bool IsCaption(WordDocument d, Block b) =>
        b is Paragraph p && (p.Marks.Any(m => m.Mark.FieldType == "SEQ") || d.Styles.Get(p.Props.Style)?.Name.Equals("caption", StringComparison.OrdinalIgnoreCase) == true);

    /// <summary>A table, or a paragraph with nothing but a picture in it.</summary>
    private static bool IsDescribed(Block b) => b is Table || (b is Paragraph { Objects.Length: > 0 } p && p.Objects.Any(o => o.Object is DrawingObject) && p.Text.AsSpan().Trim("\uFFFC \t").Length == 0);

    /// <summary>
    /// "Keep with next" on the right side of every caption between two blocks of a container: on the caption when it stands above, on
    /// the picture (or the last row of the table) when it stands below. A picture that lost its caption is let go.
    /// </summary>
    private static WordDocument Tied(WordDocument d, StoryId story, BlockPath container, int from, int to)
    {
        for (var i = Math.Max(0, from); i <= Math.Min(to, d.ContainerArray(story, container).Length - 1); i++)
        {
            var blocks = d.ContainerArray(story, container);
            if (IsCaption(d, blocks[i]))
            {
                var caption = (Paragraph)blocks[i];
                var below = i > 0 && IsDescribed(blocks[i - 1]);
                var above = !below && i + 1 < blocks.Length && IsDescribed(blocks[i + 1]);
                if (below || above) Set(i, KeepsNext(caption, above));
                if (below) Set(i - 1, blocks[i - 1] is Paragraph p ? KeepsNext(p, true) : LastRow((Table)blocks[i - 1]));
            }
            else if (blocks[i] is Paragraph { Props.KeepNext: true } picture && IsDescribed(picture) && (i + 1 >= blocks.Length || !IsCaption(d, blocks[i + 1]))) Set(i, KeepsNext(picture, false));
        }
        return d;

        void Set(int i, Block b)
        {
            if (!ReferenceEquals(b, d.ContainerArray(story, container)[i])) d = d.WithBlock(story, container.Block(i), b);
        }

        static Paragraph KeepsNext(Paragraph p, bool on) => (p.Props.KeepNext == true) == on ? p : p.With(props: p.Props with { KeepNext = on ? true : null });

        static Table LastRow(Table t)
        {
            var row = t.Rows[^1];
            var cells = row.Cells.Select(c => c.Blocks.Any(b => b is Paragraph { Props.KeepNext: not true }) ? c.With(blocks: [.. c.Blocks.Select(b => b is Paragraph p ? KeepsNext(p, true) : b)]) : c).ToArray();
            return cells.AsSpan().SequenceEqual(row.Cells) ? t : t.With(rows: [.. t.Rows[..^1], row.With(cells: cells)]);
        }
    }
}
