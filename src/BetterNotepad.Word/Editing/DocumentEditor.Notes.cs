using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Links, bookmarks, footnotes and endnotes, comments.
public sealed partial class DocumentEditor
{
    private int _nextBookmark = -1, _nextComment = -1, _nextNote = -1, _nextDrawing = -1;

    // Numbers are given out once per session, so that undone things never come back under a number used again; nor may a new thing get
    // the number of a deleted one of the file, or saving would take it for the old one.
    private IEnumerable<WordDocument> Versions => Document.Origin is { } o && !ReferenceEquals(o.Document, Document) ? [Document, o.Document] : [Document];

    internal int NewBookmarkId()
    {
        if (_nextBookmark < 0)
            _nextBookmark = Versions.SelectMany(d => d.AllStories()).SelectMany(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root).SelectMany(x => x.Paragraph.Marks).Where(m =>
                m.Mark.Kind is MarkKind.BookmarkStart or MarkKind.BookmarkEnd).Select(m => m.Mark.Id)
                .Concat(s.Blocks.OfType<MarkerBlock>().Select(b => b.Id))).Append(0).Max() + 1;
        return _nextBookmark++;
    }

    internal int NewCommentId()
    {
        if (_nextComment < 0) _nextComment = Versions.SelectMany(d => d.Comments.Keys).Append(-1).Max() + 1;
        return _nextComment++;
    }

    internal int NewNoteId(bool endnote)
    {
        if (_nextNote < 0) _nextNote = Versions.SelectMany(d => d.Stories.Keys).Where(k => k.Kind is StoryKind.Footnote or StoryKind.Endnote).Select(k => int.TryParse(k.Key,
            CultureInfo.InvariantCulture, out var n) ? n : 0).Append(0).Max() + 1;
        return _nextNote++;
    }

    private static readonly Regex DrawingId = new("(<\\w+:docPr\\b[^>]*?\\sid=\")\\d+(?=\")", RegexOptions.CultureInvariant);

    internal int NewDrawingId()
    {
        if (_nextDrawing < 0)
            _nextDrawing = Document.AllStories().SelectMany(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root)).SelectMany(x => x.Paragraph.Objects).Select(o => o.Object).OfType<DrawingObject>()
                .SelectMany(o => DrawingId.Matches(o.Raw)).Select(m => int.TryParse(m.Value.AsSpan(m.Groups[1].Length), CultureInfo.InvariantCulture, out var n) ? n : 0).Append(0).Max() + 1;
        return _nextDrawing++;
    }

    internal string WithNewDrawingIds(string raw) => DrawingId.Replace(raw, m => m.Groups[1].Value + NewDrawingId().ToString(CultureInfo.InvariantCulture));

    private string Folder => Document.Part[..(Document.Part.LastIndexOf('/') + 1)];

    internal string NotesPart(bool endnote) => Package.PartByKind(Document.Part, endnote ? "endnotes" : "footnotes") ?? Folder + (endnote ? "endnotes.xml" : "footnotes.xml");

    internal string CommentsPart => Package.PartByKind(Document.Part, "comments") ?? Folder + "comments.xml";

    // ───────────── links ─────────────

    /// <summary>The link around a place (its edges count).</summary>
    public LinkInfo? LinkAt(DocPosition at)
    {
        var p = Document.ParagraphAt(at);
        LinkInfo? found = null;
        for (var i = 0; i < p.Marks.Length && p.Marks[i].Offset <= at.Offset; i++)
        {
            var m = p.Marks[i].Mark;
            if (m.Kind != MarkKind.LinkStart && !IsLinkField(m)) continue;
            var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
            if (end < 0 || p.Marks[end].Offset < at.Offset) continue;
            var (address, bookmark, tip) = TargetOf(at.Story, m);
            found = new LinkInfo(new DocRange(at.At(p.Marks[i].Offset), at.At(p.Marks[end].Offset)), address, bookmark, p.Text[p.Marks[i].Offset..p.Marks[end].Offset], tip);
        }
        return found;
    }

    internal (string? Address, string? Bookmark, string? Tip) TargetOf(StoryId story, InlineMark m)
    {
        if (m.Kind == MarkKind.FieldStart)
        {
            var words = FieldCode.Words(m.Value!);
            string? address = null, anchor = null, title = null;
            for (var i = 1; i < words.Count; i++)
                if (words[i] == "\\l" && i + 1 < words.Count) anchor = words[++i];
                else if (words[i] == "\\o" && i + 1 < words.Count) title = words[++i];
                else if (words[i] == "\\t" && i + 1 < words.Count) i++;
                else if (!words[i].StartsWith('\\')) address ??= words[i];
            return (address, anchor, title);
        }
        var tag = m.Raw;
        var tip = Regex.Match(tag, "\\w+:tooltip=\"([^\"]*)\"") is { Success: true } t ? XmlText.Decode(t.Groups[1].Value) : null;
        if (m.Value is not { } v) return (null, null, tip);
        if (!v.StartsWith("rel:", StringComparison.Ordinal)) return (null, v.TrimStart('#') is { Length: > 0 } b ? b : null, tip);
        var hash = v.IndexOf('#');
        var target = Package.RelById(Document.Get(story)!.Part, hash < 0 ? v[4..] : v[4..hash])?.Target;
        return (target, hash < 0 ? null : v[(hash + 1)..], tip);
    }

    /// <summary>
    /// Makes the selection a link, changes the link at the caret, or puts a new one in (<paramref name="text"/>, else the address).
    /// Give an address ("https://…", "mailto:…") or a bookmark of this document.
    /// </summary>
    public void SetLink(string? address, string? bookmark = null, string? text = null, string? tip = null)
    {
        if (string.IsNullOrWhiteSpace(address) && string.IsNullOrWhiteSpace(bookmark))
        {
            RemoveLink();
            return;
        }
        Group(EditKind.Link, () =>
        {
            var range = Selection;
            if (LinkAt(range.Start) is { } old && range.End <= old.Range.End && range.End.Path == range.Start.Path) range = old.Range;
            var part = Document.Get(range.Story)!.Part;
            var rel = string.IsNullOrWhiteSpace(address) ? null : Package.AddRel(part, "hyperlink", address.Trim(), true);
            var d = WithBuiltIn(Document, "Hyperlink", out var style);
            if (range.IsEmpty || (text is not null && range.Start.Path == range.End.Path && Document.ParagraphAt(range.Start).Text[range.Start.Offset..range.End.Offset] != text))
            {
                // new text: it stands alone, so it cannot fall into a link next to it
                var shown = Clean(text ?? address ?? bookmark!).Replace('\n', ' ');
                var props = range.IsEmpty ? TypingFormat(range.Start) : Document.ParagraphAt(range.Start).PropsAt(range.Start.Offset);
                if (!range.IsEmpty) (d, _) = RangeDelete.Run(WithoutLinks(d, range, null), range);
                var p = d.ParagraphAt(range.Start);
                p = ParaEdit.Insert(p, range.Start.Offset, shown, props with { Style = null });
                d = d.WithBlock(range.Story, range.Start.Path, p);
                range = new DocRange(range.Start, range.Start.At(range.Start.Offset + shown.Length));
            }
            d = WithoutLinks(d, range, null);
            d = Change(d, range.Story, d.PartsOf(range), x =>
            {
                var p = ParaEdit.Format(x.Paragraph, x.From, x.To, r => r with { Style = style });
                return ParaEdit.Wrap(p, x.From, x.To, pair => NewMarks.Link(pair, rel, string.IsNullOrWhiteSpace(bookmark) ? null : bookmark, tip));
            });
            Apply(EditKind.Link, d, range.End);
        });
    }

    /// <summary>Makes ordinary text of the links the selection touches (or of the one at the caret).</summary>
    public void RemoveLink()
    {
        var range = Selection.IsEmpty && LinkAt(Caret) is { } l ? l.Range : Selection;
        if (range.IsEmpty) return;
        Apply(EditKind.Link, WithoutLinks(Document, range, Document.Styles.ByName("Hyperlink", StyleKind.Character)?.Id), Selection);
    }

    /// <summary>Takes the links that overlap a range away; their text loses the given style.</summary>
    private static WordDocument WithoutLinks(WordDocument d, DocRange range, string? style) => Change(d, range.Story, d.PartsOf(range), x =>
    {
        var p = x.Paragraph;
        var drop = new HashSet<InlineMark>(ReferenceEqualityComparer.Instance);
        for (var i = 0; i < p.Marks.Length; i++)
        {
            if (p.Marks[i].Mark.Kind != MarkKind.LinkStart && !IsLinkField(p.Marks[i].Mark)) continue;
            var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
            if (end < 0 || p.Marks[end].Offset <= x.From || p.Marks[i].Offset >= x.To) continue;
            drop.Add(p.Marks[i].Mark);
            drop.Add(p.Marks[end].Mark);
            if (style is not null) p = ParaEdit.Format(p, p.Marks[i].Offset, p.Marks[end].Offset, r => r.Style == style ? r with { Style = null } : r);
        }
        return drop.Count == 0 ? p : ParaEdit.RemoveMarks(p, drop.Contains);
    });

    // ───────────── bookmarks ─────────────

    internal IEnumerable<string> BookmarkNames(WordDocument d) => d.AllStories().SelectMany(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root).SelectMany(x => x.Paragraph.Marks).Where(m =>
        m.Mark.Kind == MarkKind.BookmarkStart).Select(m => m.Mark.Value)
        .Concat(s.Blocks.OfType<MarkerBlock>().Select(b => b.Name))).OfType<string>();

    /// <summary>All bookmarks of the text; those Word makes itself (names beginning with "_") only when asked for.</summary>
    public IReadOnlyList<BookmarkInfo> Bookmarks(bool hidden = false) => Bookmarks(Document, hidden);

    private static List<BookmarkInfo> Bookmarks(WordDocument d, bool hidden)
    {
        var list = new List<BookmarkInfo>();
        foreach (var s in d.AllStories())
        {
            var open = new Dictionary<int, (string Name, DocPosition Start)>();
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
                foreach (var m in p.Marks)
                    if (m.Mark is { Kind: MarkKind.BookmarkStart, Value: { } name }) open[m.Mark.Id] = (name, new DocPosition(s.Id, path, m.Offset));
                    else if (m.Mark.Kind == MarkKind.BookmarkEnd && open.Remove(m.Mark.Id, out var start) && (hidden || !start.Name.StartsWith('_'))) list.Add(new BookmarkInfo(start.Name,
                        start.Start, new DocPosition(s.Id, path, m.Offset)));
            // bookmarks between blocks: they begin at the next paragraph
            for (var i = 0; i < s.Blocks.Length; i++)
                if (s.Blocks[i] is MarkerBlock { Kind: "bookmarkStart", Name: { } n } && (hidden || !n.StartsWith('_')))
                {
                    var at = d.Nearest(new DocPosition(s.Id, BlockPath.Root.Block(i), 0));
                    list.Add(new BookmarkInfo(n, at, at));
                }
        }
        return list;
    }

    /// <summary>Is this a name Word accepts: a letter, then letters, digits and underscores, at most 40?</summary>
    public static bool IsBookmarkName(string name) => name.Length is > 0 and <= 40 && (char.IsLetter(name[0]) || name[0] == '_') && name.All(c => char.IsLetterOrDigit(c) || c == '_');

    /// <summary>Names the selection (or the caret's place). An existing bookmark of that name moves here.</summary>
    public void AddBookmark(string name)
    {
        if (!IsBookmarkName(name)) throw new ArgumentException("Not a name for a bookmark.");
        Apply(EditKind.Bookmark, WithBookmark(WithoutBookmark(Document, name), Selection, name), Selection);
    }

    private WordDocument WithBookmark(WordDocument d, DocRange r, string name)
    {
        var id = NewBookmarkId();
        d = d.WithBlock(r.Story, r.Start.Path, ParaEdit.AddMark(d.ParagraphAt(r.Start), r.Start.Offset, NewMarks.BookmarkStart(id, name), true));
        return d.WithBlock(r.Story, r.End.Path, ParaEdit.AddMark(d.ParagraphAt(r.End), r.End.Offset, NewMarks.BookmarkEnd(id), true));
    }

    public void RemoveBookmark(string name) => Apply(EditKind.Bookmark, WithoutBookmark(Document, name), Selection);

    private static WordDocument WithoutBookmark(WordDocument d, string name)
    {
        foreach (var s in d.AllStories())
        {
            var ids = BlockTree.Paragraphs(s.Blocks, BlockPath.Root).SelectMany(x => x.Paragraph.Marks).Where(m => m.Mark.Kind == MarkKind.BookmarkStart && m.Mark.Value == name).Select(m => ('b',
                m.Mark.Id))
                .Concat(s.Blocks.OfType<MarkerBlock>().Where(b => b.Name == name).Select(b => ('b', b.Id))).ToHashSet();
            if (ids.Count > 0) d = WithoutPairs(d, s.Id, ids);
        }
        return d;
    }

    // ───────────── footnotes and endnotes ─────────────

    /// <summary>
    /// A note behind the selection; the caret goes into its (possibly empty) text. Only the body can have notes: elsewhere null.
    /// </summary>
    public StoryId? InsertNote(bool endnote, string text = "")
    {
        if (Selection.Story.Kind != StoryKind.Body) return null;
        var at = Selection.End;
        var kind = endnote ? "endnote" : "footnote";
        var d = WithBuiltIn(WithBuiltIn(Document, kind + " text", out var textStyle), kind + " reference", out var markStyle);
        var id = NewNoteId(endnote);
        var story = endnote ? StoryId.Endnote(id) : StoryId.Footnote(id);
        var mark = new RunProps { Style = markStyle };
        var p = d.ParagraphAt(at);
        d = d.WithBlock(at.Story, at.Path, ParaEdit.InsertObject(p, at.Offset, NewMarks.NoteReference(id, endnote), TypingFormat(d, p, at.Offset) with { Style = markStyle, NoProof = null }));
        var lines = Clean(text).Split('\n');
        var props = new ParaProps { Style = textStyle };
        var blocks = lines.Select((l, i) => i > 0 ? new Paragraph { Text = l, Runs = l.Length == 0 ? [] : [new RunSpan(l.Length, RunProps.Empty)], Props = props }
            : new Paragraph { Text = "\uFFFC " + l, Runs = [new RunSpan(1, mark), new RunSpan(l.Length + 2, RunProps.Empty)], Objects = [new ObjectAt(0, NewMarks.NoteNumber(endnote))],
                Props = props }).ToArray<Block>();
        d = d.WithStory(new Story { Id = story, Part = NotesPart(endnote), Blocks = [.. blocks] });
        Apply(EditKind.Note, d, d.End(story));
        return story;
    }

    /// <summary>The place of a note's number in the text; null when it is not there.</summary>
    public DocPosition? PlaceOfNote(StoryId note)
    {
        foreach (var (path, p) in Document.Paragraphs(StoryId.Body))
            foreach (var o in p.Objects)
                if (o.Object is NoteReference n && n.Endnote == (note.Kind == StoryKind.Endnote) && note.Key == n.Id.ToString(CultureInfo.InvariantCulture)) return new DocPosition(StoryId.Body,
                    path, o.Offset);
        return null;
    }

    /// <summary>Deletes a note with its number in the text.</summary>
    public void DeleteNote(StoryId note)
    {
        if (PlaceOfNote(note) is not { } at) return;
        var inNote = Selection.Story == note;
        var (d, caret) = RangeDelete.Run(Document, new DocRange(at, at.At(at.Offset + 1)));
        Apply(EditKind.Note, d, inNote ? new DocRange(caret) : new DocRange(d.Nearest(Selection.Anchor), d.Nearest(Selection.Focus)));
    }

    /// <summary>
    /// The numbers shown for all notes of a kind, in the order of the text ("1", "ii"); counted through the document or per section as
    /// the settings say. Numbering that begins anew on every page needs the layout and is counted through here.
    /// </summary>
    public static IReadOnlyDictionary<int, string> NoteNumbers(WordDocument d, bool endnote)
    {
        var numbers = new Dictionary<int, string>();
        var sections = SectionsOf(d);
        var section = -1;
        int n = 0, all = 0;
        foreach (var (path, p) in d.Paragraphs(StoryId.Body))
        {
            var here = sections.FindIndex(s => path.Top <= s.EndBlock);
            var (format, start, restart) = Rules(sections[here].Props);
            if (here != section) n = 0;
            section = here;
            foreach (var o in p.Objects)
                if (o.Object is NoteReference { CustomMark: false } r && r.Endnote == endnote)
                {
                    // where numbers do not begin anew, all notes of the document so far count
                    numbers[r.Id] = Numbering.FormatNumber(start + (restart == "eachSect" ? n : all), format);
                    n++;
                    all++;
                }
        }
        return numbers;

        (string Format, int Start, string? Restart) Rules(SectionProps s)
        {
            var (own, all) = endnote ? (s.EndnotePr, d.Settings.EndnotePr) : (s.FootnotePr, d.Settings.FootnotePr);
            XElem? a = Parse(own), b = Parse(all);
            return ((a?.Val("w:numFmt") ?? b?.Val("w:numFmt")) ?? (endnote ? "lowerRoman" : "decimal"), (a?.IntVal("w:numStart") ?? b?.IntVal("w:numStart")) ?? 1, a?.Val("w:numRestart")
                ?? b?.Val("w:numRestart"));
        }

        static XElem? Parse(string? raw) => raw is null ? null : XmlParser.Parse(Fragment.Wrap(raw)).Children[0];
    }

    /// <summary>The number shown for a note, "" when it is not in the text.</summary>
    public string NumberOfNote(StoryId note) => int.TryParse(note.Key, CultureInfo.InvariantCulture, out var id) ? NoteNumbers(Document, note.Kind == StoryKind.Endnote).GetValueOrDefault(id, "") : "";

    // ───────────── comments ─────────────

    /// <summary>
    /// A comment on the selection (or the word at the caret). Returns its id; −1 where Word allows none (headers, comments).
    /// </summary>
    public int AddComment(string text, string author, string initials)
    {
        if (Selection.Story.Kind is not (StoryKind.Body or StoryKind.Footnote or StoryKind.Endnote)) return -1;
        var r = Selection;
        if (r.IsEmpty)
        {
            var (start, end) = TextNavigator.WordAt(Document.ParagraphAt(r.Start).Text, r.Start.Offset);
            r = new DocRange(r.Start.At(start), r.Start.At(end));
        }
        var id = NewCommentId();
        var d = WithComment(Document, id, text, author, initials, null);
        d = d.WithBlock(r.Story, r.Start.Path, ParaEdit.AddMark(d.ParagraphAt(r.Start), r.Start.Offset, NewMarks.CommentStart(id), true));
        d = d.WithBlock(r.Story, r.End.Path, ParaEdit.AddMark(ParaEdit.AddMark(d.ParagraphAt(r.End), r.End.Offset, NewMarks.CommentEnd(id), true), r.End.Offset, NewMarks.CommentReference(id, d),
            true));
        Apply(EditKind.Comment, d, Selection);
        return id;
    }

    private WordDocument WithComment(WordDocument d, int id, string text, string author, string initials, int? replyTo)
    {
        d = WithBuiltIn(WithBuiltIn(d, "annotation reference", out _), "annotation text", out _);
        // Word writes local time and calls it UTC
        var now = _clock.GetLocalNow().DateTime;
        var date = new DateTime(now.Year, now.Month, now.Day, now.Hour, now.Minute, now.Second, DateTimeKind.Utc);
        return d with
        {
            Comments = d.Comments.SetItem(id, new CommentInfo(id, author, initials, date, false, replyTo)),
            Stories = d.Stories.SetItem(StoryId.Comment(id), new Story { Id = StoryId.Comment(id), Part = CommentsPart, Blocks = [.. CommentBlocks(d, text)] }),
        };
    }

    private static Block[] CommentBlocks(WordDocument d, string text)
    {
        var style = d.Styles.ByName("annotation text")?.Id;
        return NewMarks.WithParaId([.. Clean(text).Split('\n').Select((l, i) => new Paragraph
        {
            Text = l, Runs = l.Length == 0 ? [] : [new RunSpan(l.Length, RunProps.Empty)], Props = new ParaProps { Style = style }, Marks = i > 0 ? [] : [new MarkAt(0, NewMarks.CommentSign(d))],
        })]);
    }

    /// <summary>An answer; answers to answers belong to the first comment, as in Word. Returns its id, −1 when there is no such comment.</summary>
    public int ReplyToComment(int comment, string text, string author, string initials)
    {
        if (!Document.Comments.TryGetValue(comment, out var info)) return -1;
        var root = info.ReplyTo ?? comment;
        var id = NewCommentId();
        var d = WithComment(WithParaId(Document, root), id, text, author, initials, root);
        // the marks of the answer stand right behind those of the comment
        foreach (var s in Document.AllStories())
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
            {
                if (!p.Marks.Any(m => m.Mark.Id == root && m.Mark.Kind is MarkKind.CommentStart or MarkKind.CommentEnd or MarkKind.CommentReference)) continue;
                var marks = new List<MarkAt>();
                foreach (var m in p.Marks)
                {
                    marks.Add(m);
                    if (m.Mark.Id != root) continue;
                    if (m.Mark.Kind == MarkKind.CommentStart) marks.Add(new MarkAt(m.Offset, NewMarks.CommentStart(id)));
                    else if (m.Mark.Kind == MarkKind.CommentReference)
                    {
                        if (Document.Paragraphs(s.Id).Any(x => x.Paragraph.Marks.Any(y => y.Mark.Id == root && y.Mark.Kind == MarkKind.CommentEnd))) marks.Add(new MarkAt(m.Offset,
                            NewMarks.CommentEnd(id)));
                        marks.Add(new MarkAt(m.Offset, NewMarks.CommentReference(id, d)));
                    }
                }
                d = d.WithBlock(s.Id, path, p.With(marks: [.. marks]));
            }
        Apply(EditKind.Comment, d, Selection);
        return id;
    }

    private static WordDocument WithParaId(WordDocument d, int comment)
    {
        var s = d.Get(StoryId.Comment(comment))!;
        var blocks = BlockTree.BlocksOf(s);
        var with = NewMarks.WithParaId(blocks);
        return ReferenceEquals(with, blocks) ? d : d.WithStory(s.With(with));
    }

    /// <summary>Replaces the text of a comment.</summary>
    public void EditComment(int comment, string text)
    {
        if (Document.Get(StoryId.Comment(comment)) is not { } s) return;
        var d = WithBuiltIn(Document, "annotation text", out _);
        var blocks = CommentBlocks(d, text);
        // its id stays, answers refer to it
        if (s.Blocks[^1] is Paragraph { Attributes: { } a }) blocks[^1] = ((Paragraph)blocks[^1]).WithAttributes(a);
        Apply(EditKind.Comment, d.WithStory(s.With(blocks)), Selection);
    }

    public void ResolveComment(int comment, bool resolved)
    {
        if (!Document.Comments.TryGetValue(comment, out var info) || info.Resolved == resolved) return;
        var d = WithParaId(Document, comment);
        Apply(EditKind.Comment, d with { Comments = d.Comments.SetItem(comment, info with { Resolved = resolved }) }, Selection);
    }

    /// <summary>Deletes a comment with its answers.</summary>
    public void DeleteComment(int comment)
    {
        if (!Document.Comments.ContainsKey(comment)) return;
        var ids = Document.Comments.Values.Where(c => c.Id == comment || c.ReplyTo == comment).Select(c => c.Id).ToHashSet();
        var d = Document;
        foreach (var s in Document.AllStories())
        {
            if (s.Id.Kind == StoryKind.Comment) continue;
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
                if (p.Marks.Any(m => Belongs(m.Mark))) d = d.WithBlock(s.Id, path, ParaEdit.RemoveMarks(p, Belongs));
            d = WithoutPairs(d, s.Id, [.. ids.Select(i => ('c', i))]);
        }
        foreach (var id in ids) d = WithoutStory(d, StoryId.Comment(id));
        Apply(EditKind.Comment, d, Selection.Story.Kind == StoryKind.Comment ? new DocRange(d.Start(StoryId.Body)) : Selection);

        bool Belongs(InlineMark m) => m.Kind is MarkKind.CommentReference or MarkKind.CommentStart or MarkKind.CommentEnd && ids.Contains(m.Id);
    }

    /// <summary>The text a comment is about; null when it is not in the document.</summary>
    public DocRange? RangeOfComment(int comment)
    {
        foreach (var s in Document.AllStories())
        {
            DocPosition? start = null, end = null, reference = null;
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
                foreach (var m in p.Marks)
                {
                    if (m.Mark.Id != comment) continue;
                    if (m.Mark.Kind == MarkKind.CommentStart) start = new DocPosition(s.Id, path, m.Offset);
                    else if (m.Mark.Kind == MarkKind.CommentEnd) end = new DocPosition(s.Id, path, m.Offset);
                    else if (m.Mark.Kind == MarkKind.CommentReference) reference = new DocPosition(s.Id, path, m.Offset);
                }
            if ((start ?? reference) is { } a) return new DocRange(a, end ?? a);
        }
        return null;
    }

    /// <summary>The text of a comment, lines divided by "\n".</summary>
    public string TextOfComment(int comment) => Document.Get(StoryId.Comment(comment)) is { } s ? string.Join('\n', BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(x =>
        x.Paragraph.Text.Replace("\uFFFC", "", StringComparison.Ordinal))) : "";
}

/// <summary>Takes a field's instruction apart.</summary>
internal static class FieldCode
{
    /// <summary>The words of an instruction; quoted ones without their quotes, switches ("\h") as they are.</summary>
    public static List<string> Words(string code)
    {
        var words = new List<string>();
        for (var i = 0; i < code.Length;)
        {
            if (char.IsWhiteSpace(code[i]))
            {
                i++;
                continue;
            }
            if (code[i] is '"' or '“' or '”')
            {
                var sb = new System.Text.StringBuilder();
                for (i++; i < code.Length && code[i] is not ('"' or '“' or '”'); i++)
                {
                    if (code[i] == '\\' && i + 1 < code.Length && code[i + 1] is '\\' or '"') i++;
                    sb.Append(code[i]);
                }
                i++;
                words.Add(sb.ToString());
                continue;
            }
            var from = i;
            while (i < code.Length && !char.IsWhiteSpace(code[i]) && code[i] != '"') i++;
            words.Add(code[from..i]);
        }
        return words;
    }

    /// <summary>The word behind a switch, null without the switch.</summary>
    public static string? After(List<string> words, string name) => words.IndexOf(name) is >= 0 and var i && i + 1 < words.Count ? words[i + 1] : null;
}
