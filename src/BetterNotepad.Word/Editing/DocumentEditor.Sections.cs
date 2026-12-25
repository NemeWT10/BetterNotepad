using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Sections, page setup, headers and footers.
public sealed partial class DocumentEditor
{
    /// <summary>The sections with the body block that ends each (the last one ends with the document).</summary>
    private static List<(int EndBlock, SectionProps Props)> SectionsOf(WordDocument d)
    {
        var blocks = BlockTree.BlocksOf(d.Body);
        var list = new List<(int, SectionProps)>();
        for (var i = 0; i < blocks.Length; i++)
            if (blocks[i] is Paragraph { Section: { } s }) list.Add((i, s));
        list.Add((blocks.Length, d.LastSection));
        return list;
    }

    /// <summary>
    /// The number of the section at a place (0 = the first). A header belongs to the first section that has it, a note to the last.
    /// </summary>
    public int SectionNumber(DocPosition at) => SectionNumber(Document, at);

    private static int SectionNumber(WordDocument d, DocPosition at)
    {
        var sections = SectionsOf(d);
        at = d.Outside(at);
        return at.Story.Kind switch
        {
            StoryKind.Body => sections.FindIndex(s => at.Path.Top <= s.EndBlock) is >= 0 and var i ? i : sections.Count - 1,
            StoryKind.Header or StoryKind.Footer => Math.Max(0, sections.FindIndex(s => s.Props.Headers.Any(h => h.RelId == at.Story.Key))),
            _ => sections.Count - 1,
        };
    }

    public SectionProps SectionAt(DocPosition at) => SectionsOf(Document)[SectionNumber(Document, at)].Props;

    /// <summary>Width of a text column in points.</summary>
    public static double TextWidthOf(SectionProps s) => s.ColumnSizes is { Count: > 0 } c ? c[0].Width / 20.0
        : Math.Max(20, (s.PageWidth - s.MarginLeft - s.MarginRight - s.Gutter - (s.Columns - 1) * s.ColumnSpace) / (double)s.Columns / 20);

    private static WordDocument WithSection(WordDocument d, int number, SectionProps props)
    {
        var sections = SectionsOf(d);
        props = props with { Raw = null };
        if (number == sections.Count - 1) return d with { LastSection = props };
        var path = BlockPath.Root.Block(sections[number].EndBlock);
        return d.WithBlock(StoryId.Body, path, ((Paragraph)d.BlockAt(StoryId.Body, path)).WithSection(props));
    }

    /// <summary>Changes page size, margins, columns… of the section at the caret (of all selected ones), or of the whole document.</summary>
    public void ChangeSection(Func<SectionProps, SectionProps> change, bool wholeDocument = false)
    {
        var sections = SectionsOf(Document);
        var (first, last) = wholeDocument ? (0, sections.Count - 1) : (SectionNumber(Document, Selection.Start), SectionNumber(Document, Selection.End));
        var d = Document;
        for (var i = first; i <= last; i++)
            if (change(sections[i].Props) is var now && now != sections[i].Props) d = WithSection(d, i, now);
        Apply(EditKind.PageSetup, d, Selection);
    }

    /// <summary>
    /// Ends the section at the caret: what follows starts on a new page, in a new column or right there, with the same page setup until
    /// it is changed. Only in the body and not in tables, as in Word.
    /// </summary>
    public void InsertSectionBreak(SectionStart start)
    {
        if (Selection.Start.Story.Kind != StoryKind.Body || Selection.Start.Path.InTable) return;
        Group(EditKind.Break, () =>
        {
            if (!Selection.IsEmpty) DeleteSelection();
            var at = Caret;
            if (at.Path.InTable) return; // the text in front of a table was deleted
            var d = Document;
            var number = SectionNumber(d, at);
            var props = SectionsOf(d)[number].Props;
            var p = d.ParagraphAt(at);
            var (first, second) = SplitAt(d, p, at.Offset, TypingFormat(d, p, at.Offset));
            d = d.Splice(at.Story, at.Path.Container, at.Path.Last, 1, [first.WithSection(props), second.WithSection(p.Section)]);
            // how a section begins is written in the section itself, so in the part behind the break; it shows the headers of the one before
            d = WithSection(d, number + 1, props with { Start = start, PageNumberStart = null, Headers = [] });
            Apply(EditKind.Break, d, new DocPosition(at.Story, at.Path.WithLast(at.Path.Last + 1), 0));
        });
    }

    // ───────────── headers and footers ─────────────

    private static string TypeOf(HeaderKind kind) => kind switch { HeaderKind.First => "first", HeaderKind.Even => "even", _ => "default" };

    /// <summary>The header a section shows: its own, else that of the section before; null = none.</summary>
    public StoryId? HeaderOf(int section, HeaderKind kind, bool footer) => HeaderOf(SectionsOf(Document), Document, section, kind, footer);

    private static StoryId? HeaderOf(List<(int EndBlock, SectionProps Props)> sections, WordDocument d, int section, HeaderKind kind, bool footer)
    {
        for (var i = Math.Min(section, sections.Count - 1); i >= 0; i--)
            foreach (var h in sections[i].Props.Headers)
                if (h.Footer == footer && h.Type == TypeOf(kind) && new StoryId(footer ? StoryKind.Footer : StoryKind.Header, h.RelId) is var id && d.Stories.ContainsKey(id)) return id;
        return null;
    }

    /// <summary>
    /// With a section gone, the ones that showed its headers get them as their own (deleting a section break does not change the headers
    /// of what follows).
    /// </summary>
    private static WordDocument KeepHeaders(WordDocument before, WordDocument after)
    {
        List<(int EndBlock, SectionProps Props)> was = SectionsOf(before), now = SectionsOf(after);
        for (var i = 0; i < now.Count; i++)
        {
            var old = was.FindIndex(s => ReferenceEquals(s.Props, now[i].Props));
            if (old < 0) continue;
            var props = now[i].Props;
            foreach (var kind in new[] { HeaderKind.Default, HeaderKind.First, HeaderKind.Even })
                foreach (var footer in new[] { false, true })
                    if (HeaderOf(was, before, old, kind, footer) is { } shown && HeaderOf(now, after, i, kind, footer) != shown && after.Stories.ContainsKey(shown))
                        props = props with { Headers = [.. props.Headers, new HeaderRef(footer, TypeOf(kind), shown.Key)] };
            if (ReferenceEquals(props, now[i].Props)) continue;
            after = WithSection(after, i, props);
            now = SectionsOf(after);
        }
        return after;
    }

    /// <summary>
    /// The header (or footer) shown at a place, made empty when there is none, with the caret put into it. First pages and even pages
    /// show theirs only when that is switched on (<see cref="SetDifferentFirstPage"/>, <see cref="SetDifferentOddEven"/>).
    /// </summary>
    public StoryId EditHeader(HeaderKind kind, bool footer, DocPosition? at = null)
    {
        if (HeaderOf(SectionNumber(Document, at ?? Selection.Start), kind, footer) is { } have)
        {
            Select(Document.Start(have));
            return have;
        }
        // a new one goes to the first section, so that all of them show it
        var d = WithNewHeader(Document, 0, kind, footer, null, out var id);
        Apply(EditKind.HeaderFooter, d, d.Start(id));
        return id;
    }

    private WordDocument WithNewHeader(WordDocument d, int section, HeaderKind kind, bool footer, Story? like, out StoryId id)
    {
        var name = footer ? "footer" : "header";
        d = WithBuiltIn(d, name, out var style);
        var part = Package.FreePartName(d.Part[..(d.Part.LastIndexOf('/') + 1)] + name, ".xml");
        id = new StoryId(footer ? StoryKind.Footer : StoryKind.Header, Package.AddRel(d.Part, name, part));
        Block[] blocks = [new Paragraph { Text = "", Runs = [], Props = new ParaProps { Style = style } }];
        if (like is not null) blocks = CopyBlocks(ref d, like, part);
        d = d.WithStory(new Story { Id = id, Part = part, Blocks = [.. blocks] });
        var props = SectionsOf(d)[section].Props;
        var type = TypeOf(kind);
        return WithSection(d, section, props with { Headers = [.. props.Headers.Where(h => h.Footer != footer || h.Type != type), new HeaderRef(footer, type, id.Key)] });
    }

    /// <summary>
    /// Linked: the section shows the header of the one before (its own is dropped). Not linked: it gets one of its own, beginning as a
    /// copy. Section 0 has nothing to link to.
    /// </summary>
    public void LinkHeaderToPrevious(int section, HeaderKind kind, bool footer, bool linked)
    {
        var sections = SectionsOf(Document);
        var props = sections[section].Props;
        var type = TypeOf(kind);
        var own = props.Headers.Any(h => h.Footer == footer && h.Type == type);
        if (section == 0 || own != linked) return;
        if (linked)
        {
            var d = WithSection(Document, section, props with { Headers = [.. props.Headers.Where(h => h.Footer != footer || h.Type != type)] });
            var shown = HeaderOf(SectionsOf(d), d, section, kind, footer);
            Apply(EditKind.HeaderFooter, d, Selection.Story.Kind == StoryKind.Body ? Selection : new DocRange(d.Start(shown ?? StoryId.Body)));
            return;
        }
        var like = HeaderOf(section, kind, footer) is { } id ? Document.Get(id) : null;
        var with = WithNewHeader(Document, section, kind, footer, like, out var made);
        Apply(EditKind.HeaderFooter, with, Selection.Story.Kind == StoryKind.Body ? Selection : new DocRange(with.Start(made)));
    }

    /// <summary>Takes the headers (or footers) of the section at the caret away.</summary>
    public void RemoveHeader(bool footer)
    {
        var section = SectionNumber(Document, Selection.Start);
        var props = SectionsOf(Document)[section].Props;
        if (!props.Headers.Any(h => h.Footer == footer)) return;
        var d = WithSection(Document, section, props with { Headers = [.. props.Headers.Where(h => h.Footer != footer)] });
        Apply(EditKind.HeaderFooter, d, Selection.Story.Kind == StoryKind.Body ? Selection : new DocRange(d.Start(StoryId.Body)));
    }

    /// <summary>The first page of the section has its own header and footer.</summary>
    public void SetDifferentFirstPage(bool on) => ChangeSection(s => s with { TitlePage = on });

    /// <summary>Odd and even pages have different headers and footers (whole document).</summary>
    public void SetDifferentOddEven(bool on) => ChangeSettings(s => s with { EvenAndOddHeaders = on });

    /// <summary>A page number field at the caret: "PAGE", "NUMPAGES", "SECTIONPAGES".</summary>
    public void InsertPageNumber(string field = "PAGE") => InsertField(field, "1");

    /// <summary>Changes document-wide settings.</summary>
    public void ChangeSettings(Func<DocSettings, DocSettings> change)
    {
        var s = change(Document.Settings);
        if (s != Document.Settings) Apply(EditKind.PageSetup, Document with { Settings = s }, Selection);
    }

    /// <summary>The color of all pages; null = white.</summary>
    public void SetPageColor(WColor? color)
    {
        if (color != Document.Background) Apply(EditKind.PageSetup, Document with { Background = color }, Selection);
    }
}
