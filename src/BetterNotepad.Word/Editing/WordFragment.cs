using System.Collections.Immutable;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// A piece of a document for the clipboard and for moving text: blocks with everything they refer to (styles, lists, pictures,
/// notes). As bytes it is a small docx, so it outlives the document it came from and works between two running programs.
/// </summary>
public sealed class WordFragment
{
    private const string NotePart = "fragment/note.xml";

    internal WordFragment(WordDocument document, OfficePackage package, bool endsInside, string token)
    {
        Document = document;
        Package = package;
        EndsInside = endsInside;
        Token = token;
    }

    /// <summary>The blocks are its body.</summary>
    internal WordDocument Document { get; }

    internal OfficePackage Package { get; }

    /// <summary>The end of the last paragraph was not selected: its text goes into a paragraph instead of making one.</summary>
    public bool EndsInside { get; }

    /// <summary>Which open document it came from: pasted there again, list items stay in their list.</summary>
    internal string Token { get; }

    public IReadOnlyList<Block> Blocks => Document.Body.Blocks;

    /// <summary>The numbers of list paragraphs, counted within the fragment.</summary>
    internal Dictionary<Block, string> Labels()
    {
        var labels = new Dictionary<Block, string>(ReferenceEqualityComparer.Instance);
        var all = ListLabels.Of(Document, StoryId.Body);
        foreach (var (path, p) in Document.Paragraphs(StoryId.Body))
            if (all.TryGetValue(path, out var l)) labels[p] = l;
        return labels;
    }

    public bool IsEmpty => Blocks is [Paragraph { Text.Length: 0 }] && EndsInside;

    /// <summary>Bytes for the clipboard, independent of the document.</summary>
    public byte[] ToBytes()
    {
        using var copy = OfficePackage.Open(WordWriter.Save(Document, Package));
        foreach (var part in new[] { copy.MainPart, "" })
            foreach (var r in copy.RelsOf(part).ToList())
                if (r.Kind is "customXml" or "vbaProject" or "fontTable" or "webSettings" or "glossaryDocument" or "attachedTemplate" or "keyMapCustomizations" or "core-properties" or "extended-properties"
                    or "custom-properties" or "thumbnail" or "stylesWithEffects" or "toolbars" or "people") copy.RemoveRel(part, r.Id);
        var keep = copy.Reachable();
        foreach (var part in copy.PartNames.ToList())
            if (!keep.Contains(part) && !part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && part != "[Content_Types].xml") copy.RemovePart(part);
        copy.SetText(NotePart, "<fragment endsInside=\"" + (EndsInside ? "1" : "0") + "\" from=\"" + XmlText.Attr(Token) + "\"/>");
        return copy.ToBytes();
    }

    /// <summary>A fragment from <see cref="ToBytes"/>, or any docx: then its whole body.</summary>
    public static WordFragment FromBytes(byte[] bytes)
    {
        var package = OfficePackage.Open(bytes);
        var note = package.ReadXml(NotePart);
        var d = WordReader.Read(package);
        // the paragraph reading puts behind a table at the end was not copied
        if (d.Body.Blocks is [.., _, { Implied: true }]) d = d with { Body = d.Body.With([.. d.Body.Blocks.RemoveAt(d.Body.Blocks.Length - 1)]) };
        return new WordFragment(d, package, note?["endsInside"] == "1", note?["from"] ?? "");
    }

    /// <summary>Plain text: every line a paragraph.</summary>
    public static WordFragment FromText(string text)
    {
        var package = NewDocument.Create();
        var d = WordReader.Read(package);
        var blocks = DocumentEditor.Clean(text).Split('\n').Select(l => (Block)new Paragraph { Text = l, Runs = l.Length == 0 ? [] : [new RunSpan(l.Length, RunProps.Empty)] });
        return new WordFragment(d with { Body = d.Body.With([.. blocks]) }, package, true, "");
    }
}

/// <summary>Cuts a selection out of a document as blocks of their own, with nothing left half.</summary>
internal static class Extraction
{
    /// <summary>The blocks, whether the last paragraph is only a part, and the list label each paragraph had.</summary>
    public static (Block[] Blocks, bool EndsInside, Dictionary<Block, string> Labels) Run(WordDocument d, DocRange r)
    {
        DocPosition a = r.Start, b = r.End;
        var labels = new Dictionary<Block, string>(ReferenceEqualityComparer.Instance);
        var known = ListLabels.Of(d, r.Story);
        if (a.Path == b.Path) return ([Labeled(a.Path, Piece(d.ParagraphAt(a), a.Offset, b.Offset))], true, labels);
        if (d.CellsOf(r) is { } cells) return ([CellsOnly(cells.Cells, cells.Table)], false, labels);
        var (container, first, last) = Ranges.Common(a, b);
        var k = container.Length;
        var blocks = d.ContainerArray(r.Story, container);
        var result = new List<Block>();
        var inside = false;
        for (var i = first; i <= last; i++)
        {
            var path = container.Block(i);
            switch (blocks[i])
            {
                case Paragraph p when i == last:
                    if (b.Offset == 0) break;
                    result.Add(Labeled(path, Piece(p, 0, b.Offset)));
                    inside = true; // the end of the paragraph itself is selected only when the selection reaches into the next one
                    break;
                case Paragraph p: result.Add(Labeled(path, i == first && a.Offset > 0 ? Piece(p, a.Offset, p.Text.Length) : p.Fresh().WithSection(p.Section))); break;
                case MarkerBlock m: result.Add(m); break;
                case Table t:
                    if (i == last && Ranges.IsFirst(b, k)) break;
                    int top = i == first && a.Path.Length > k + 1 ? a.Path[k + 1] : 0, bottom = i == last && b.Path.Length > k + 1 ? b.Path[k + 1] : t.Rows.Length - 1;
                    result.Add(Relabeled(t.With(rows: t.Rows[top..(bottom + 1)]), path, top));
                    break;
            }
        }
        // a content control comes along only as a whole
        result.RemoveAll(x => x is MarkerBlock m && (m.Pair == 0 || !result.Exists(y => y is MarkerBlock o && o.Pair == m.Pair && o.IsEnd != m.IsEnd)));
        if (result.Count == 0) result.Add(new Paragraph { Text = "", Runs = [] });
        return ([.. result], inside, labels);

        Paragraph Labeled(BlockPath path, Paragraph p)
        {
            if (known.TryGetValue(path, out var l)) labels[p] = l;
            return p;
        }

        Table Relabeled(Table t, BlockPath path, int firstRow)
        {
            for (var row = 0; row < t.Rows.Length; row++)
                for (var c = 0; c < t.Rows[row].Cells.Length; c++)
                    foreach (var (q, p) in BlockTree.Paragraphs(t.Rows[row].Cells[c].Blocks, path.CellOf(row + firstRow, c)))
                        if (known.TryGetValue(q, out var l)) labels[p] = l;
            return t;
        }

        Table CellsOnly(CellBlock cells, BlockPath path)
        {
            var widths = cells.Grid.Widths();
            var rows = Enumerable.Range(cells.Top, cells.Bottom - cells.Top).Select(row => cells.Grid.Table.Rows[row] is var x
                ? x.With(x.Props with { GridBefore = 0, GridAfter = 0, WidthBefore = null, WidthAfter = null, Header = null }, [.. cells.Cells.Where(c => c.Row == row).Select(c => x.Cells[c.Cell])])
                    : null!)
                .Where(x => x.Cells.Length > 0).ToArray();
            var t = cells.Grid.Table;
            for (var row = cells.Top; row < cells.Bottom; row++) Relabeled(t.With(rows: [t.Rows[row]]), path, row);
            return t.With(grid: widths[cells.Left..Math.Min(cells.Right, widths.Length)], rows: rows);
        }
    }

    /// <summary>A part of a paragraph; links around it are closed and opened as needed.</summary>
    private static Paragraph Piece(Paragraph p, int from, int to)
    {
        if (to < p.Text.Length) p = ParaEdit.Split(p, to).First;
        if (from > 0) p = ParaEdit.Split(p, from).Second;
        return p.Fresh();
    }
}

/// <summary>
/// Brings blocks of one document into another (or into another part of the same): style ids, lists, links, pictures, notes and
/// comments are looked up or added there, everything gets numbers of its own.
/// </summary>
internal sealed class Import(DocumentEditor editor, WordDocument target, WordDocument from, OfficePackage fromPackage, bool sameDocument, StoryKind into = StoryKind.Body, bool matched = false)
{
    /// <summary>Paragraphs and text name styles of the target already (<see cref="PasteMatch"/>).</summary>
    private bool _matched = matched;

    private readonly Dictionary<string, string> _styles = new(StringComparer.Ordinal);
    private readonly Dictionary<int, int> _lists = [];
    private readonly Dictionary<(char, int), int> _pairs = [];
    private readonly Dictionary<string, string> _parts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, int> _comments = [];
    private HashSet<(char, int)> _whole = [];
    private HashSet<string>? _names;

    /// <summary>The target with everything the blocks need.</summary>
    public WordDocument Document { get; private set; } = target;

    /// <param name="fromPart">Where links in the blocks lead from ("word/document.xml").</param>
    /// <param name="intoPart">The part they go to.</param>
    /// <param name="sections">Section breaks may come along (only in the body).</param>
    public Block[] Blocks(IReadOnlyList<Block> blocks, string fromPart, string intoPart, bool sections = false)
    {
        var outer = _whole;
        _whole = Whole(blocks);
        var result = blocks.Select(b => Block(b, fromPart, intoPart, sections)).OfType<Block>().ToArray();
        _whole = outer;
        return result;
    }

    /// <summary>Pairs with both ends among the blocks; the others are left behind.</summary>
    private static HashSet<(char, int)> Whole(IReadOnlyList<Block> blocks)
    {
        var open = new HashSet<(char, int)>();
        var whole = new HashSet<(char, int)>();
        Walk(blocks);
        return whole;

        void Walk(IEnumerable<Block> list)
        {
            foreach (var b in list)
                switch (b)
                {
                    case Paragraph p:
                        foreach (var m in p.Marks)
                            if (ParaEdit.KeyOf(m.Mark) is { } key) One(key, ParaEdit.IsStart(m.Mark));
                        break;
                    case MarkerBlock m when RangeDelete.KeyOf(m) is { } key: One(key, !m.IsEnd); break;
                    case Table t:
                        foreach (var r in t.Rows)
                            foreach (var c in r.Cells) Walk(c.Blocks);
                        break;
                }
        }

        void One((char, int) key, bool start)
        {
            if (start) open.Add(key);
            else if (open.Contains(key)) whole.Add(key);
        }
    }

    private Block? Block(Block b, string fromPart, string intoPart, bool sections)
    {
        switch (b)
        {
            case Paragraph p: return Paragraph(p, fromPart, intoPart, sections);
            case Table t:
                return new Table
                {
                    Grid = t.Grid, Props = t.Props with { Style = Style(t.Props.Style) },
                    Rows = [.. t.Rows.Select(r => new TableRow { Props = r.Props, Cells = [.. r.Cells.Select(c => new TableCell { Props = c.Props, Blocks = Closed([.. c.Blocks.Select(x => Block(x,
                        fromPart, intoPart, false)).OfType<Block>()]) })] })],
                };
            case MarkerBlock { Kind: "sdt", Pair: not 0 } m when _whole.Contains(('s', m.Pair)):
                return new MarkerBlock { Raw = m.IsEnd ? m.Raw : WithoutControlId(m.Raw), Kind = m.Kind, IsEnd = m.IsEnd, Pair = Pair(('s', m.Pair)) };
            default: return null; // bookmarks between blocks, unknown elements
        }

        static Block[] Closed(Block[] blocks) => blocks.Length > 0 && blocks[^1] is Paragraph ? blocks : [.. blocks, new Paragraph { Text = "", Runs = [] }];
    }

    private Paragraph Paragraph(Paragraph p, string fromPart, string intoPart, bool sections)
    {
        // only the body has notes
        if (into != StoryKind.Body)
            foreach (var o in p.Objects.Where(o => o.Object is NoteReference).Reverse()) p = ParaEdit.Remove(p, o.Offset, o.Offset + 1);
        // nor do boxes stand in boxes
        if (into == StoryKind.TextBox)
            foreach (var o in p.Objects.Where(o => o.Object is DrawingObject g && Enumerable.Range(0, g.Boxes.Length).Any(g.HasText)).Reverse()) p = ParaEdit.Remove(p, o.Offset, o.Offset + 1);
        var marks = p.Marks.Select(m => new MarkAt(m.Offset, Mark(m.Mark, fromPart, intoPart)!)).Where(m => m.Mark is not null).ToArray();
        var props = _matched ? p.Props : p.Props with { Style = Style(p.Props.Style) };
        if (props.NumId is > 0) props = props with { NumId = List(props.NumId.Value) };
        return new Paragraph
        {
            Text = p.Text, Props = props == p.Props ? p.Props : props, MarkProps = Run(p.MarkProps), Runs = [.. p.Runs.Select(r => new RunSpan(r.End, Run(r.Props)))],
            Objects = [.. p.Objects.Select(o => new ObjectAt(o.Offset, Object(o.Object, fromPart, intoPart)))], Marks = marks,
            Section = sections && p.Section is { } s ? s with { Headers = [], Raw = null, Extra = null } : null,
        };
    }

    /// <summary>Notes and comments come as they are, only the text around them is matched.</summary>
    private Block[] Inner(IReadOnlyList<Block> blocks, string fromPart, string intoPart)
    {
        var outer = _matched;
        _matched = false;
        var result = Blocks(blocks, fromPart, intoPart);
        _matched = outer;
        return result;
    }

    private RunProps Run(RunProps p) => _matched || p.Style is null || Style(p.Style) is var id && id == p.Style ? p : p with { Style = id };

    // ───────────── what the blocks refer to ─────────────

    private string? Style(string? id)
    {
        if (id is null) return null;
        if (_styles.TryGetValue(id, out var known)) return known;
        if (from.Styles.Get(id) is not { } s) return id;
        if (Document.Styles.Get(id) is { } same && same.Kind == s.Kind && same.Name == s.Name) return _styles[id] = id;
        if (Document.Styles.ByName(s.Name, s.Kind) is { } byName) return _styles[id] = byName.Id;
        var free = id;
        for (var i = 1; Document.Styles.Get(free) is not null || _styles.ContainsValue(free); i++) free = id + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
        _styles[id] = free; // before the others: styles name each other in circles
        var para = s.Para.NumId is > 0 and var n ? s.Para with { NumId = List(n) } : s.Para;
        var added = s with { Id = free, BasedOn = Style(s.BasedOn), Next = Style(s.Next), Link = Style(s.Link), Para = para, IsDefault = false, Raw = null };
        Document = Document with { Styles = Document.Styles.With([added]) };
        return free;
    }

    private int List(int id)
    {
        if (_lists.TryGetValue(id, out var known)) return known;
        if (sameDocument && Document.Numbering.Lists.ContainsKey(id)) return _lists[id] = id;
        if (!from.Numbering.Lists.TryGetValue(id, out var list) || from.Numbering.DefinitionOf(id) is not { } definition) return _lists[id] = 0;
        var n = Document.Numbering;
        var newId = n.Lists.Count == 0 ? 1 : n.Lists.Keys.Max() + 1;
        // the first number of the same list elsewhere in the document must not go on here
        var starts = new Dictionary<int, int>(list.StartOverrides);
        var levels = definition.Levels.Select(l => l with { ParagraphStyle = null, PictureBullet = null, Raw = null, Run = Run(l.Run) }).ToArray();
        var have = n.Definitions.Values.FirstOrDefault(a => DocumentEditor.Matches(a, levels));
        if (have is null) have = new AbstractList(n.Definitions.Count == 0 ? 0 : n.Definitions.Keys.Max() + 1, levels, definition.MultiLevel, null, null, null);
        else if (levels.Length > 0 && levels[0].Format != "bullet") starts.TryAdd(0, levels[0].Start);
        Document = DocumentEditor.WithNumbering(Document, n.With([have], [new ListInstance(newId, have.Id, starts, list.LevelOverrides.ToDictionary(o => o.Key, o => o.Value with { Raw = null }),
            null)]));
        return _lists[id] = newId;
    }

    private int Pair((char, int) key) => _pairs.TryGetValue(key, out var id) ? id : _pairs[key] = key.Item1 == 'b' ? editor.NewBookmarkId() : ParaEdit.NewPair();

    private InlineMark? Mark(InlineMark m, string fromPart, string intoPart)
    {
        if (m.Kind == MarkKind.CommentReference) return Comment(m.Id) is { } id ? NewMarks.CommentReference(id, Document) : null;
        if (ParaEdit.KeyOf(m) is not { } key || !_whole.Contains(key)) return null;
        switch (m.Kind)
        {
            case MarkKind.LinkStart:
                var raw = Links(m.Raw, fromPart, intoPart);
                var value = m.Value;
                if (value is not null && value.StartsWith("rel:", StringComparison.Ordinal))
                {
                    var hash = value.IndexOf('#');
                    var old = hash < 0 ? value[4..] : value[4..hash];
                    if (Link(old, fromPart, intoPart) is not { } rel) return null;
                    value = "rel:" + rel + (hash < 0 ? "" : value[hash..]);
                }
                return ParaEdit.Copy(m, Pair(key), raw, value);
            case MarkKind.WrapStart when m.Value == "sdt": return ParaEdit.Copy(m, Pair(key), WithoutControlId(m.Raw));
            case MarkKind.WrapStart or MarkKind.WrapEnd: return m.Value is "sdt" or "dir" or "bdo" ? ParaEdit.Copy(m, Pair(key)) : null; // revisions become plain text
            case MarkKind.BookmarkStart:
                _names ??= [.. editor.BookmarkNames(Document)];
                if (m.Value is null || !_names.Add(m.Value))
                {
                    _whole.Remove(key); // a name exists only once: the first one keeps it
                    return null;
                }
                return NewMarks.BookmarkStart(Pair(key), m.Value);
            case MarkKind.BookmarkEnd: return NewMarks.BookmarkEnd(Pair(key));
            case MarkKind.CommentStart: return Comment(m.Id) is { } cs ? NewMarks.CommentStart(cs) : null;
            case MarkKind.CommentEnd: return Comment(m.Id) is { } ce ? NewMarks.CommentEnd(ce) : null;
            default: return ParaEdit.Copy(m, Pair(key));
        }
    }

    private int? Comment(int id)
    {
        if (into is not (StoryKind.Body or StoryKind.Footnote or StoryKind.Endnote)) return null;
        if (_comments.TryGetValue(id, out var known)) return known < 0 ? null : known;
        if (!from.Comments.TryGetValue(id, out var info) || from.Get(StoryId.Comment(id)) is not { } story || !_whole.Contains(('c', id)))
        {
            _comments[id] = -1;
            return null;
        }
        var newId = editor.NewCommentId();
        _comments[id] = newId;
        var part = editor.CommentsPart;
        var blocks = Inner(story.Blocks, story.Part, part);
        Document = Document with
        {
            Comments = Document.Comments.SetItem(newId, info with { Id = newId, ReplyTo = info.ReplyTo is { } r && _comments.TryGetValue(r, out var parent) && parent >= 0 ? parent : null }),
            Stories = Document.Stories.SetItem(StoryId.Comment(newId), new Story { Id = StoryId.Comment(newId), Part = part, Blocks = [.. NewMarks.WithParaId(blocks)] }),
        };
        return newId;
    }

    private InlineObject Object(InlineObject o, string fromPart, string intoPart)
    {
        switch (o)
        {
            case DrawingObject d:
                var raw = editor.WithNewDrawingIds(Links(d.Raw, fromPart, intoPart));
                // in a box everything stands in the line of the text
                if (into == StoryKind.TextBox && DrawingFrame.Read(raw) is { Wrap: not WrapKind.Inline } free) raw = DrawingFrame.Write(raw, free with { Wrap = WrapKind.Inline });
                var copy = new DrawingObject { Raw = raw };
                // the text in it refers to styles, lists and bookmarks like any other
                for (var i = 0; i < d.Boxes.Length && i < copy.Boxes.Length; i++)
                    if (d.HasText(i)) copy = copy.WithText(i, [.. Inner(d.Boxes[i].Blocks, fromPart, intoPart)]);
                return copy;
            case NoteReference n:
                var old = n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id);
                var id = editor.NewNoteId(n.Endnote);
                var part = editor.NotesPart(n.Endnote);
                var story = n.Endnote ? StoryId.Endnote(id) : StoryId.Footnote(id);
                Block[] blocks = from.Get(old) is { } s ? Inner(s.Blocks, s.Part, part) : [new Paragraph { Text = "", Runs = [] }];
                Document = Document.WithStory(new Story { Id = story, Part = part, Blocks = [.. blocks] });
                return NewMarks.NoteReference(id, n.Endnote, n.CustomMark);
            default: return o;
        }
    }

    // ───────────── links between parts ─────────────

    /// <summary>Attributes that name a link to another part, whatever prefix the file gives the namespace.</summary>
    private static readonly System.Text.RegularExpressions.Regex LinkAttribute =
        new("(\\s\\w+:(?:id|embed|link|pict|dm|lo|qs|cs|href|relid|blip)=\")([^\"]+)(?=\")", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    internal string Links(string raw, string fromPart, string intoPart) =>
        ReferenceEquals(fromPackage, editor.Package) && fromPart == intoPart ? raw
            : LinkAttribute.Replace(raw, m => Link(m.Groups[2].Value, fromPart, intoPart) is { } id ? m.Groups[1].Value + id : m.Value);

    private string? Link(string id, string fromPart, string intoPart)
    {
        if (fromPackage.RelById(fromPart, id) is not { } rel) return null;
        if (rel.External) return editor.Package.AddRel(intoPart, rel.Type, rel.Target, true);
        return fromPackage.Exists(rel.Target) ? editor.Package.AddRel(intoPart, rel.Type, Part(rel.Target)) : null;
    }

    /// <summary>A part with everything it links to (a chart with its workbook); a picture that is there already is used again.</summary>
    private string Part(string part)
    {
        if (ReferenceEquals(fromPackage, editor.Package)) return part;
        if (_parts.TryGetValue(part, out var known)) return known;
        var bytes = fromPackage.ReadBytes(part);
        var dot = part.LastIndexOf('.');
        var extension = dot > part.LastIndexOf('/') ? part[dot..] : "";
        var name = extension.Length > 0 && extension != ".xml" ? editor.MediaPart(bytes, extension, fromPackage.ContentTypeOf(part), part)
            : editor.Package.FreePartName(part[..(dot < 0 ? part.Length : dot)].TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'), extension);
        _parts[part] = name;
        if (!editor.Package.Exists(name)) editor.Package.SetPart(name, bytes, fromPackage.ContentTypeOf(part));
        if (extension != ".xml") return name;
        // the links of the copy keep their ids, its text names them
        foreach (var r in fromPackage.RelsOf(part))
            if (r.External || fromPackage.Exists(r.Target)) editor.Package.AddRel(name, r.Type, r.External ? r.Target : Part(r.Target), r.External, r.Id);
        return name;
    }

    /// <summary>Copies of a content control may not share its number.</summary>
    private static string WithoutControlId(string raw) => System.Text.RegularExpressions.Regex.Replace(raw, "<(\\w+:)?id\\s+(\\w+:)?val=\"-?\\d+\"\\s*/>", "");
}
