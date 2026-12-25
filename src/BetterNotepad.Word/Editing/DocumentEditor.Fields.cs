using System.Globalization;
using System.Text;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Words fields put into the text; the app gives them in the document's language.</summary>
public sealed record WordLabels
{
    public string Above { get; init; } = "above";
    public string Below { get; init; } = "below";
    public string NoContents { get; init; } = "No headings found.";
}

// Fields, captions, cross references, table of contents.
public sealed partial class DocumentEditor
{
    public WordLabels Labels { get; set; } = new();

    // ───────────── fields ─────────────

    /// <summary>A field at the caret with the result shown until it is updated.</summary>
    public void InsertField(string instruction, string result) => InsertField(instruction, result, EditKind.Field);

    private void InsertField(string instruction, string result, EditKind kind)
    {
        var props = Selection.IsEmpty ? TypingFormat(Caret) : FirstFormat(Selection);
        _pending = null;
        var (d, at) = RangeDelete.Run(Document, Selection);
        result = Clean(result).Replace('\n', ' ');
        if (result.Length == 0) result = " "; // a field without a result could not be reached any more
        Apply(kind, d.WithBlock(at.Story, at.Path, ParaEdit.InsertContent(d.ParagraphAt(at), at.Offset, FieldPiece(instruction, result, props))), at.At(at.Offset + result.Length));
    }

    private static Paragraph FieldPiece(string instruction, string result, RunProps props)
    {
        var (start, end) = NewMarks.Field(instruction);
        return new Paragraph { Text = result, Runs = [new RunSpan(result.Length, props)], Marks = [new MarkAt(0, start), new MarkAt(result.Length, end)] };
    }

    /// <summary>A date as text, or as a field that shows the current one. <paramref name="format"/> in Word's (= .NET's) letters.</summary>
    public void InsertDate(string format, string text, bool updating)
    {
        if (updating) InsertField("DATE \\@ \"" + format.Replace("\"", "", StringComparison.Ordinal) + "\"", text);
        else TypeText(text);
    }

    /// <summary>Two spans of text become one paragraph's content; used to put captions and entries together.</summary>
    private static Paragraph Built(ParaProps props, params ReadOnlySpan<Paragraph> pieces)
    {
        var p = new Paragraph { Text = "", Runs = [], Props = props };
        foreach (var x in pieces) p = ParaEdit.Join(p, x);
        return p;
    }

    private static Paragraph Text(string s, RunProps? props = null) => new() { Text = s, Runs = s.Length == 0 ? [] : [new RunSpan(s.Length, props ?? RunProps.Empty)] };

    /// <summary>Text of a range on one line, without objects.</summary>
    private static string Plain(WordDocument d, DocRange r) => string.Join(' ', d.PartsOf(r).Select(p => OneLine(p.Paragraph.Text[p.From..p.To])));

    private static string OneLine(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (var c in s)
            if (c is Paragraph.Tab or Paragraph.LineBreak or Paragraph.PageBreak or Paragraph.ColumnBreak) sb.Append(' ');
            else if (c is not (Paragraph.Object or Paragraph.SoftHyphen)) sb.Append(c);
        return sb.ToString().Trim();
    }

    // ───────────── captions ─────────────

    /// <summary>
    /// "Figure 1 …" below (or above) the paragraph of the caret, or the table it is in, numbered with the others of that label. Both
    /// stay on one page. The caret goes to the end of the caption.
    /// </summary>
    public void InsertCaption(string label, string text = "", bool above = false)
    {
        var story = Selection.Story;
        var path = Selection.Start.Path;
        if (path.InTable) path = path.Take(path.Length - 3);
        var d = WithBuiltIn(Document, "caption", out var style);
        // below a centered picture the caption is centered as well
        var align = d.BlockAt(story, path) is Paragraph { Objects.Length: > 0 } picture && picture.Text.AsSpan().Trim('\uFFFC').Trim().Length == 0
            && d.Styles.Resolve(picture.Props).Align is var a and (ParaAlign.Center or ParaAlign.Right) ? a : (ParaAlign?)null;
        var props = new ParaProps { Style = style, Align = align };
        label = Clean(label).Replace('\n', ' ').Trim();
        text = Clean(text).Replace('\n', ' ');
        // a label with a space needs quotes in the instruction
        var name = label.Contains(' ') ? "\"" + label.Replace("\"", "", StringComparison.Ordinal) + "\"" : label;
        var caption = Built(props, Text(label + " "), FieldPiece("SEQ " + name + " \\* ARABIC", "1", RunProps.Empty), Text(text.Length == 0 || text[0] is '.' or ':' or ' ' ? text : " " + text));
        var index = above ? path.Last : path.Last + 1;
        d = Numbered(Tied(d.Splice(story, path.Container, index, 0, [caption]), story, path.Container, index, index));
        var at = path.WithLast(index);
        Apply(EditKind.Caption, d, new DocPosition(story, at, ((Paragraph)d.BlockAt(story, at)).Text.Length));
    }

    // ───────────── headings and references ─────────────

    /// <summary>Paragraphs with an outline level, in the order of the body; those inside a table of contents do not count.</summary>
    public IReadOnlyList<HeadingInfo> Headings() => HeadingsOf(Document);

    public static IReadOnlyList<HeadingInfo> HeadingsOf(WordDocument d)
    {
        var list = new List<HeadingInfo>();
        Dictionary<BlockPath, string>? labels = null;
        foreach (var (path, p) in d.Paragraphs(StoryId.Body))
        {
            var level = d.Styles.Resolve(p.Props).OutlineLevel;
            if (level > 8 || OneLine(p.Text) is not { Length: > 0 } text) continue;
            labels ??= ListLabels.Of(d, StoryId.Body);
            list.Add(new HeadingInfo(level + 1, text, new DocPosition(StoryId.Body, path, 0), labels.GetValueOrDefault(path)));
        }
        return list;
    }

    /// <summary>Everything of a kind a cross reference can point to. <paramref name="label"/>: only captions with it ("Figure").</summary>
    public IReadOnlyList<ReferenceTarget> ReferenceTargets(ReferenceKind kind, string? label = null)
    {
        switch (kind)
        {
            case ReferenceKind.Heading: return [.. Headings().Select(h => new ReferenceTarget(kind, (h.Number is null ? "" : h.Number + " ") + h.Text, h.Position))];
            case ReferenceKind.Bookmark: return [.. Bookmarks().Select(b => new ReferenceTarget(kind, b.Name, b.Start, Bookmark: b.Name))];
            case ReferenceKind.NumberedItem:
                var labels = ListLabels.Of(Document, StoryId.Body);
                return [.. Document.Paragraphs(StoryId.Body).Where(x => labels.ContainsKey(x.Path) && Document.Styles.Resolve(x.Paragraph.Props).List?.Format != "bullet")
                    .Select(x => new ReferenceTarget(kind, labels[x.Path] + " " + OneLine(x.Paragraph.Text), new DocPosition(StoryId.Body, x.Path, 0)))];
            case ReferenceKind.Footnote or ReferenceKind.Endnote:
                var numbers = NoteNumbers(Document, kind == ReferenceKind.Endnote);
                return [.. Document.Paragraphs(StoryId.Body).SelectMany(x => x.Paragraph.Objects.Where(o => o.Object is NoteReference n && n.Endnote == (kind == ReferenceKind.Endnote)).Select(o =>
                {
                    var id = ((NoteReference)o.Object).Id;
                    var story = Document.Get(kind == ReferenceKind.Endnote ? StoryId.Endnote(id) : StoryId.Footnote(id));
                    return new ReferenceTarget(kind, numbers.GetValueOrDefault(id, "") + " " + (story is null ? "" : OneLine(string.Join(' ', BlockTree.Paragraphs(story.Blocks,
                        BlockPath.Root).Select(q => q.Paragraph.Text)))), new DocPosition(StoryId.Body, x.Path, o.Offset), NoteId: id);
                }))];
            default:
                return [.. BoxTree.InReadingOrder(Document.Body).SelectMany(x => x.Paragraph.Marks.Where(m => m.Mark.FieldType == "SEQ").Select(m => FieldCode.Words(m.Mark.Value!)).Where(w =>
                    w.Count > 1 && (label is null || w[1].Equals(label, StringComparison.OrdinalIgnoreCase)))
                    .Take(1).Select(w => new ReferenceTarget(kind, OneLine(x.Paragraph.Text), new DocPosition(x.Story, x.Path, 0), w[1])))];
        }
    }

    /// <summary>The labels captions of this document use ("Figure", "Table"…).</summary>
    public IReadOnlyList<string> CaptionLabels() => [.. ReferenceTargets(ReferenceKind.Caption).Select(t => t.Label!).Distinct(StringComparer.OrdinalIgnoreCase)];

    /// <summary>
    /// A cross reference at the caret: a field that follows its target when numbers or texts change. <paramref name="pageOf"/> is needed
    /// to show a page number at once.
    /// </summary>
    public void InsertReference(ReferenceTarget target, ReferenceShow show, bool link = true, Func<DocPosition, string?>? pageOf = null) => Group(EditKind.Reference, () =>
    {
        // the target gets its bookmark first: replacing the selection may move it (or delete it)
        var name = target.Bookmark;
        if (name is null)
        {
            var p = Document.ParagraphAt(target.Position);
            int from = 0, to = p.Text.Length;
            if (target.Kind is ReferenceKind.Footnote or ReferenceKind.Endnote) (from, to) = (target.Position.Offset, target.Position.Offset + 1);
            else if (target.Kind == ReferenceKind.Caption && show is ReferenceShow.LabelAndNumber or ReferenceShow.Number or ReferenceShow.Text)
            {
                var start = Array.FindIndex(p.Marks, m => m.Mark.FieldType == "SEQ");
                var end = start < 0 ? -1 : ParaEdit.Partner(p.Marks, start, 0, p.Marks.Length);
                if (end >= 0 && show == ReferenceShow.LabelAndNumber) to = p.Marks[end].Offset;
                else if (end >= 0 && show == ReferenceShow.Number) (from, to) = (p.Marks[start].Offset, p.Marks[end].Offset);
                else if (end >= 0) from = p.Marks[end].Offset + p.Text[p.Marks[end].Offset..].TakeWhile(c => c is '.' or ':' or ' ').Count();
            }
            name = MarkFor(target.Position, from, to);
        }
        if (!Selection.IsEmpty) DeleteSelection();
        var code = show switch
        {
            ReferenceShow.Page => "PAGEREF " + name,
            _ when target.Kind is ReferenceKind.Footnote or ReferenceKind.Endnote => "NOTEREF " + name,
            ReferenceShow.AboveBelow => "REF " + name + " \\p",
            ReferenceShow.Number when target.Kind != ReferenceKind.Caption => "REF " + name + " \\r",
            _ => "REF " + name,
        };
        InsertField(code + (link ? " \\h" : ""), "1", EditKind.Reference);
        var caret = Caret;
        var length = Document.ParagraphAt(caret).Text.Length;
        var d = Results(Document, pageOf, null, null);
        Apply(EditKind.Reference, d, caret.At(caret.Offset + d.ParagraphAt(caret).Text.Length - length));
    });

    /// <summary>The hidden bookmark over a stretch of a paragraph, made when there is none.</summary>
    private string MarkFor(DocPosition at, int from, int to, string prefix = "_Ref", IReadOnlySet<string>? known = null)
    {
        var p = Document.ParagraphAt(at);
        if (prefix == "_Toc")
        {
            // any bookmark of a contents table will do, that of the present one first
            var have = p.Marks.Where(m => m.Mark.Kind == MarkKind.BookmarkStart && m.Mark.Value is not null).Select(m => m.Mark.Value!).ToList();
            if ((have.Find(v => known?.Contains(v) == true) ?? have.Find(v => v.StartsWith(prefix, StringComparison.Ordinal))) is { } old) return old;
        }
        for (var i = 0; i < p.Marks.Length; i++)
            if (p.Marks[i].Offset == from && p.Marks[i].Mark is { Kind: MarkKind.BookmarkStart, Value: { } v } && v.StartsWith(prefix, StringComparison.Ordinal) && ParaEdit.Partner(p.Marks, i, 0,
                p.Marks.Length) is >= 0 and var e
                && p.Marks[e].Offset == to) return v;
        var names = BookmarkNames(Document).ToHashSet(StringComparer.OrdinalIgnoreCase);
        string name;
        do name = prefix + Random.Shared.Next(100_000_000, 999_999_999).ToString(CultureInfo.InvariantCulture);
        while (names.Contains(name));
        Apply(EditKind.Reference, WithBookmark(Document, new DocRange(at.At(from), at.At(to)), name), Selection);
        return name;
    }

    // ───────────── table of contents ─────────────

    /// <summary>
    /// A table of contents (or of the captions with a label) at the caret. <paramref name="pageOf"/>: the page number shown at a place
    /// of the present document, null = not known yet; when the layout is done, <see cref="UpdateContents"/> puts the right ones in.
    /// </summary>
    public void InsertContents(ContentsOptions options, Func<DocPosition, string?>? pageOf = null) => Group(EditKind.Contents, () =>
    {
        if (!Selection.IsEmpty) DeleteSelection();
        if (Caret.Story.Kind != StoryKind.Body || Caret.Path.InTable) return;
        var code = options.CaptionLabel is { } label ? $"TOC \\h \\z \\c \"{label.Replace("\"", "", StringComparison.Ordinal)}\"" : string.Create(CultureInfo.InvariantCulture,
            $"TOC \\o \"{options.FromLevel}-{options.ToLevel}\" \\h \\z \\u");
        if (!options.PageNumbers) code += " \\n";
        if (!options.Links) code = code.Replace(" \\h", "", StringComparison.Ordinal);
        var (start, end) = NewMarks.Field(code);
        var entries = Entries(FieldCode.Words(start.Value!), pageOf, options, null);
        var pair = ParaEdit.NewPair();
        var blocks = new List<Block>();
        var d = Document;
        var control = options.CaptionLabel is null;
        if (control)
            blocks.Add(new MarkerBlock
            {
                Kind = "sdt", Pair = pair,
                Raw = $"<w:sdt><w:sdtPr><w:id w:val=\"{Random.Shared.Next(1, int.MaxValue).ToString(CultureInfo.InvariantCulture)}\"/><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>",
            });
        if (options.Title is { Length: > 0 } title)
        {
            d = WithBuiltIn(d, "TOC Heading", out var headingStyle);
            blocks.Add(Text(Clean(title).Replace('\n', ' ')).With(props: new ParaProps { Style = headingStyle }));
        }
        entries[0] = entries[0].With(marks: [new MarkAt(0, start), .. entries[0].Marks]);
        blocks.AddRange(entries);
        blocks.Add(new Paragraph { Text = "", Runs = [], Marks = [new MarkAt(0, end)] });
        if (control) blocks.Add(new MarkerBlock { Kind = "sdt", Pair = pair, IsEnd = true, Raw = "</w:sdtContent></w:sdt>" });
        // styles the entries needed were added to the document meanwhile
        d = d with { Styles = d.Styles.With(Document.Styles.All.Where(s => d.Styles.Get(s.Id) is null)) };
        var at = Caret;
        var p = d.ParagraphAt(at);
        Block[] with = at.Offset == 0 ? [.. blocks, p] : SplitAt(d, p, at.Offset, TypingFormat(d, p, at.Offset)) is var (first, second) ? [first, .. blocks, second] : [];
        Apply(EditKind.Contents, d.Splice(at.Story, at.Path.Container, at.Path.Last, 1, with), new DocPosition(at.Story, at.Path.WithLast(at.Path.Last + with.Length - 1), 0));
    });

    /// <summary>The entries of a contents field; headings get the hidden bookmarks the entries lead to.</summary>
    private List<Paragraph> Entries(List<string> code, Func<DocPosition, string?>? pageOf, ContentsOptions? options, Func<DocPosition, bool>? inContents, Block[]? old = null)
    {
        var levels = FieldCode.After(code, "\\o")?.Split('-');
        int fromLevel = levels is { Length: 2 } && int.TryParse(levels[0], CultureInfo.InvariantCulture, out var a) ? a : 1, toLevel = levels is { Length: 2 } && int.TryParse(levels[1],
            CultureInfo.InvariantCulture, out var b) ? b : 9;
        var custom = CustomLevels(FieldCode.After(code, "\\t"));
        bool links = code.Contains("\\h"), numbers = !code.Contains("\\n"), byOutline = code.Contains("\\u") || (levels is null && custom.Count == 0);
        List<(int Level, string Text, string? Number, DocPosition At)> found;
        if (FieldCode.After(code, "\\c") is { } label) found = [.. ReferenceTargets(ReferenceKind.Caption, label).Select(t => (0, t.Text, (string?)null, t.Position))];
        else
        {
            var labels = new Dictionary<StoryId, Dictionary<BlockPath, string>>();
            found = [];
            // headings in text boxes count too, where the box is anchored
            foreach (var (story, path, p) in BoxTree.InReadingOrder(Document.Body))
            {
                var f = Document.Styles.Resolve(p.Props);
                var style = Document.Styles.Get(f.StyleId);
                var heading = style is not null && style.Name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && int.TryParse(style.Name.AsSpan(8), CultureInfo.InvariantCulture,
                    out var h) ? h : 0;
                var level = style is not null && custom.TryGetValue(style.Name, out var c) ? c : heading > 0 && levels is not null ? heading : byOutline && f.OutlineLevel < 9 ? f.OutlineLevel + 1 : 0;
                if (level < 1 || (!custom.ContainsValue(level) && (level < fromLevel || level > toLevel)) || (inContents?.Invoke(Document.Outside(new DocPosition(story, path, 0))) ?? false)) continue;
                if (OneLine(p.Text) is not { Length: > 0 } text) continue;
                if (!labels.TryGetValue(story, out var of)) labels[story] = of = ListLabels.Of(Document, story);
                found.Add((level, text, of.GetValueOrDefault(path), new DocPosition(story, path, 0)));
            }
        }
        if (found.Count == 0) return [Text(Labels.NoContents)];
        var right = (int)Math.Round((options?.NumberPosition ?? TextWidthOf(SectionAt(Caret.Story.Kind == StoryKind.Body ? Caret : Document.Start(StoryId.Body)))) * 20);
        var leader = options is null ? "dot" : options.Leader;
        var entries = new List<Paragraph>(found.Count);
        // where a table stood, its looks and bookmarks are used again
        var was = old?.OfType<Paragraph>().Where(p => p.Text.Length > 0).ToList();
        var known = was?.SelectMany(p => p.Marks).Where(m => m.Mark.FieldType == "PAGEREF").Select(m => FieldCode.Words(m.Mark.Value!)).Where(w => w.Count > 1).Select(w => w[1]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var (level, text, number, place) in found)
        {
            var style = EnsureStyle(level == 0 ? "table of figures" : "toc " + level.ToString(CultureInfo.InvariantCulture));
            var name = MarkFor(place, 0, Document.ParagraphAt(place).Text.Length, "_Toc", known);
            var tabs = new List<TabStop>();
            if (number is not null) tabs.Add(new TabStop(Math.Max(440, 220 * (level - 1) + 220 + 110 * (number.Length + 1)), "left", null));
            if (numbers) tabs.Add(new TabStop(right, "right", leader));
            var like = was?.Find(p => p.Props.Style == style);
            var props = like?.Props ?? new ParaProps { Style = style, Tabs = tabs.Count == 0 ? null : new TabStops([.. tabs]) };
            var entry = Built(props, Text((number is null ? "" : number + "\t") + text, like?.PropsAt(0)));
            if (numbers)
            {
                var page = pageOf?.Invoke(place) is { Length: > 0 } shown ? shown : "1";
                entry = Built(props, entry, Text("\t", like?.PropsAt(like.Text.Length - 1)), FieldPiece("PAGEREF " + name + " \\h", page, like?.PropsAt(like.Text.Length - 1) ?? RunProps.Empty));
            }
            entries.Add(links ? ParaEdit.Wrap(entry, 0, entry.Text.Length, id => NewMarks.Link(id, null, name, null)) : entry);
        }
        return entries;
    }

    /// <summary>"Style A;1;Style B;2" of the \t switch.</summary>
    private static Dictionary<string, int> CustomLevels(string? list)
    {
        var levels = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var words = list?.Split(list.Contains(';') ? ';' : ',') ?? [];
        for (var i = 0; i + 1 < words.Length; i += 2)
            if (int.TryParse(words[i + 1], CultureInfo.InvariantCulture, out var l)) levels[words[i].Trim()] = l;
        return levels;
    }
}
