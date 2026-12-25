using System.Text.RegularExpressions;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

public enum NumberPlace { BottomCenter, BottomLeft, BottomRight, TopCenter, TopLeft, TopRight }

/// <summary>Page numbers as one decision instead of sections, links and restarts.</summary>
/// <param name="From">The first place on the first page that has a number (what the layout shows at its top).</param>
public sealed record PageNumbering(DocPosition From)
{
    public int FirstNumber { get; init; } = 1;
    /// <summary>"decimal", "lowerRoman", "upperRoman", "lowerLetter"…</summary>
    public string Format { get; init; } = "decimal";
    public NumberPlace Place { get; init; } = NumberPlace.BottomCenter;
    /// <summary>Counts only when the numbers begin on the first page of the document: false = that page counts but shows none.</summary>
    public bool AlsoOnTitlePage { get; init; }
}

public enum BlankPageKind
{
    /// <summary>A page break that leads onto the page or stands alone on it.</summary>
    PageBreak,
    /// <summary>A section that has to begin on an odd or even page, or whose break slipped onto a page of its own.</summary>
    SectionBreak,
    EmptyParagraphs,
    /// <summary>The next paragraph begins a page anyway, and there is a page break in front of it.</summary>
    PageBreakBefore,
    /// <summary>The paragraph Word demands behind a table at the end, pushed onto a page of its own.</summary>
    ParagraphAfterTable,
}

/// <summary>What makes an empty page. <paramref name="Range"/>: the place to show; <paramref name="Paragraphs"/>: how many empty paragraphs stand on it.</summary>
public sealed record BlankPageCause(BlankPageKind Kind, DocRange Range, int Paragraphs)
{
    internal WordDocument? Version { get; init; }
    internal DocPosition First { get; init; }
    internal DocPosition? Next { get; init; }
}

// Whole pages: numbering, turning, removing empty ones. The core does not know pages; the caller gives places from its layout.
public sealed partial class DocumentEditor
{
    private static readonly HeaderRef[] NoHeaders = [];

    /// <summary>A paragraph that takes no room: Word needs one behind a table and to end a section there.</summary>
    private static Paragraph Tiny(Paragraph? like = null)
    {
        like ??= new Paragraph { Text = "", Runs = [] };
        return like.With(
            props: like.Props with { SpaceBefore = 0, SpaceAfter = 0, SpaceBeforeAuto = null, SpaceAfterAuto = null, Line = 20, LineRule = LineRule.Exact, PageBreakBefore = null },
            markProps: like.MarkProps with { Size = 2, SizeComplex = 2 });
    }

    private static bool IsTiny(Block b) => b is Paragraph { Text.Length: 0, Marks.Length: 0, Props: { Line: 20, LineRule: LineRule.Exact } };

    // ───────────── sections as a tool ─────────────

    /// <summary>
    /// Makes a section begin exactly at a place and gives its number; one that begins there already is used. A page break in front of the
    /// place becomes "page break before": that adds no second page, and the break is there again when the sections are joined.
    /// </summary>
    private static (WordDocument Document, int Section) SectionFrom(WordDocument d, DocPosition at)
    {
        var top = at.Path.Top;
        var blocks = BlockTree.BlocksOf(d.Body);
        if (blocks[top] is Paragraph p && !at.Path.InTable && at.Offset > 0)
        {
            if (at.Offset == p.Text.Length && top < blocks.Length - 1) top++;
            else if (at.Offset == p.Text.Length && p.Text[^1] != Paragraph.PageBreak) return (d, SectionsOf(d).Count - 1);
            else
            {
                // the page begins in the middle of a paragraph: it is cut, and the second part goes on without looking like a new one
                var (first, second) = ParaEdit.Split(p, at.Offset);
                var props = p.Props with { PageBreakBefore = null };
                if (first.Text[^1] != Paragraph.PageBreak)
                {
                    if (d.Styles.Resolve(props).NumId > 0) props = WithoutList(d, props, keepIndent: true);
                    props = props with { IndentFirst = 0, IndentFirstChars = null, SpaceBefore = 0 };
                }
                d = d.Splice(StoryId.Body, BlockPath.Root, top, 1, [first.WithSection(null), second.Fresh().WithSection(p.Section).With(props: props)]);
                top++;
                blocks = BlockTree.BlocksOf(d.Body);
            }
        }
        var before = top - 1;
        while (before >= 0 && blocks[before] is MarkerBlock { IsEnd: false }) before--;
        if (before < 0) return (d, 0);
        var sections = SectionsOf(d);
        var number = sections.FindIndex(s => top <= s.EndBlock);
        if (blocks[before] is Paragraph { Section: not null }) return (d, number);
        var section = sections[number].Props;
        if (blocks[before] is Paragraph last)
        {
            if (last.Text.EndsWith(Paragraph.PageBreak))
            {
                last = ParaEdit.Remove(last, last.Text.Length - 1, last.Text.Length);
                var next = top;
                while (blocks[next] is MarkerBlock) next++;
                d = d.WithBlock(StoryId.Body, BlockPath.Root.Block(next), BreakBefore(blocks[next]));
            }
            d = d.WithBlock(StoryId.Body, BlockPath.Root.Block(before), last.WithSection(section));
        }
        else d = d.Splice(StoryId.Body, BlockPath.Root, before + 1, 0, [Tiny().WithSection(section)]);
        return (WithSection(d, number + 1, section with { Start = SectionStart.NextPage, Headers = NoHeaders, PageNumberStart = null, TitlePage = false }), number + 1);
    }

    /// <summary>The block with a page break in front of its first paragraph.</summary>
    private static Block BreakBefore(Block b)
    {
        var done = false;
        return BlockTree.Map(b, p =>
        {
            if (done) return p;
            done = true;
            return p.With(props: p.Props with { PageBreakBefore = true });
        });
    }

    /// <summary>Joins a section with the one before it; the whole gets <paramref name="props"/>.</summary>
    private static WordDocument JoinSections(WordDocument d, int section, SectionProps props)
    {
        var end = SectionsOf(d)[section - 1].EndBlock;
        var blocks = BlockTree.BlocksOf(d.Body);
        var betweenTables = end > 0 && blocks[end - 1] is Table && blocks[end + 1] is Table;
        d = IsTiny(blocks[end]) && !betweenTables ? d.Splice(StoryId.Body, BlockPath.Root, end, 1, []) : d.WithBlock(StoryId.Body, BlockPath.Root.Block(end), ((Paragraph)blocks[end]).WithSection(null));
        return WithSection(d, section - 1, props);
    }

    /// <summary>Same paper, margins and columns: only numbers and headers may tell two sections apart.</summary>
    private static bool SameSetup(SectionProps a, SectionProps b) => Bare(a) == Bare(b) && (a.ColumnSizes ?? []).SequenceEqual(b.ColumnSizes ?? []);

    private static SectionProps Bare(SectionProps s) =>
        s with { Raw = null, Extra = null, Headers = NoHeaders, Start = SectionStart.NextPage, PageNumberStart = null, PageNumberFormat = null, TitlePage = false, ColumnSizes = null };

    // ───────────── page numbers ─────────────

    private static bool HasNumber(WordDocument d, StoryId? story) => story is { } id && d.Paragraphs(id).Any(x => IsNumberLine(x.Paragraph));

    private static bool IsNumberLine(Paragraph p) => p.Marks.Any(m => m.Mark.FieldType == "PAGE");

    /// <summary>What may stand around a page number and means nothing without it: "Page 3 of 9", "- 3 -", "Strona 3 z 9".</summary>
    [GeneratedRegex(@"^[\W_]*(?:(?:page|pages|p|of|strona|strony|stron|str|s|z|ze)[\W_]*)*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex OnlyNumberWords();

    /// <summary>A header without its page numbers; other text on their line stays.</summary>
    private static WordDocument WithoutNumber(WordDocument d, StoryId story)
    {
        var parts = d.Paragraphs(story).Where(x => IsNumberLine(x.Paragraph)).Select(x => new RangePart(x.Path, x.Paragraph, 0, x.Paragraph.Text.Length, true)).ToList();
        return Change(d, story, parts, part =>
        {
            var p = part.Paragraph;
            for (var i = p.Marks.Length - 1; i >= 0; i--)
            {
                if (i >= p.Marks.Length || p.Marks[i].Mark.FieldType is not ("PAGE" or "NUMPAGES" or "SECTIONPAGES")) continue;
                var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
                if (end < 0) continue;
                p = ParaEdit.Remove(p, p.Marks[i].Offset, p.Marks[end].Offset, new HashSet<InlineMark>(ReferenceEqualityComparer.Instance) { p.Marks[i].Mark, p.Marks[end].Mark });
            }
            return p.Objects.Length == 0 && OnlyNumberWords().IsMatch(p.Text) ? p.With("", [], [], [.. p.Marks.Select(m => new MarkAt(0, m.Mark))]) : p;
        });
    }

    private static WordDocument WithNumber(WordDocument d, StoryId story, NumberPlace place, string shown)
    {
        d = WithBuiltIn(d, story.Kind == StoryKind.Footer ? "footer" : "header", out var style);
        var align = place switch
        {
            NumberPlace.BottomCenter or NumberPlace.TopCenter => ParaAlign.Center, NumberPlace.BottomRight or NumberPlace.TopRight => ParaAlign.Right, _ => (ParaAlign?)null,
        };
        var blocks = BlockTree.BlocksOf(d.Get(story)!);
        // an empty line at the end is used, else the number gets a line of its own
        var use = blocks[^1] is Paragraph { Text.Length: 0 };
        var line = use ? (Paragraph)blocks[^1] : new Paragraph { Text = "", Runs = [], Props = new ParaProps { Style = style } };
        line = ParaEdit.InsertContent(line.With(props: line.Props with { Align = align }), 0, FieldPiece("PAGE", shown, line.MarkProps));
        return d.Splice(story, BlockPath.Root, blocks.Length - (use ? 1 : 0), use ? 1 : 0, [line]);
    }

    /// <summary>Where the number of a header stands: by its alignment, or by the tabs in front of it (header lines have a middle and a right one).</summary>
    private static NumberPlace PlaceOf(WordDocument d, StoryId story)
    {
        var line = d.Paragraphs(story).First(x => IsNumberLine(x.Paragraph)).Paragraph;
        var tabs = line.Text.AsSpan(0, line.Marks.First(m => m.Mark.FieldType == "PAGE").Offset).Count(Paragraph.Tab);
        var align = tabs == 1 ? ParaAlign.Center : tabs > 1 ? ParaAlign.Right : d.Styles.Resolve(line.Props).Align;
        var footer = story.Kind == StoryKind.Footer;
        return align switch
        {
            ParaAlign.Center => footer ? NumberPlace.BottomCenter : NumberPlace.TopCenter, ParaAlign.Right => footer ? NumberPlace.BottomRight : NumberPlace.TopRight,
            _ => footer ? NumberPlace.BottomLeft : NumberPlace.TopLeft,
        };
    }

    /// <summary>The kinds of headers a section really shows.</summary>
    private static List<HeaderKind> KindsOf(WordDocument d, SectionProps s)
    {
        var kinds = new List<HeaderKind> { HeaderKind.Default };
        if (d.Settings.EvenAndOddHeaders) kinds.Add(HeaderKind.Even);
        if (s.TitlePage) kinds.Add(HeaderKind.First);
        return kinds;
    }

    private static StoryId? HeaderOf(WordDocument d, int section, HeaderKind kind, bool footer) => HeaderOf(SectionsOf(d), d, section, kind, footer);

    /// <summary>Every header and footer a section shows.</summary>
    private static List<StoryId> Shown(WordDocument d, int section)
    {
        var sections = SectionsOf(d);
        return [.. KindsOf(d, sections[section].Props).SelectMany(k => new[] { HeaderOf(sections, d, section, k, false), HeaderOf(sections, d, section, k, true) }).OfType<StoryId>()];
    }

    /// <summary>The page numbers the document has now, to begin a dialog with; null = none.</summary>
    public PageNumbering? PageNumbers()
    {
        var sections = SectionsOf(Document);
        for (var i = 0; i < sections.Count; i++)
            foreach (var footer in new[] { true, false })
            {
                if (HeaderOf(sections, Document, i, HeaderKind.Default, footer) is not { } id || !HasNumber(Document, id)) continue;
                var props = sections[i].Props;
                return new PageNumbering(Document.Nearest(new DocPosition(StoryId.Body, BlockPath.Root.Block(i == 0 ? 0 : sections[i - 1].EndBlock + 1), 0)))
                {
                    FirstNumber = props.PageNumberStart ?? 1, Format = props.PageNumberFormat ?? "decimal", Place = PlaceOf(Document, id),
                    AlsoOnTitlePage = !props.TitlePage || HasNumber(Document, HeaderOf(sections, Document, i, HeaderKind.First, footer)),
                };
            }
        return null;
    }

    /// <summary>
    /// Numbers the pages from a place on: makes the section, gives it headers of its own, begins to count there; pages before it show no
    /// number. Called again it changes what it made before instead of adding to it. Other content of headers and footers stays.
    /// </summary>
    public void NumberPagesFrom(PageNumbering n)
    {
        var from = Document.Nearest(n.From);
        if (from.Story != StoryId.Body) throw new ArgumentException("Pages are numbered from a place in the body.");
        var (d, k) = SectionFrom(Document, from);
        (d, k) = WithoutOldStart(d, k);
        var footer = n.Place is NumberPlace.BottomCenter or NumberPlace.BottomLeft or NumberPlace.BottomRight;
        var shown = Numbering.FormatNumber(n.FirstNumber, n.Format);

        // the first numbered section stops showing the headers of the ones before, then those can lose their numbers
        var earlier = Enumerable.Range(0, k).SelectMany(i => Shown(d, i)).ToHashSet();
        for (var i = k; i < SectionsOf(d).Count && earlier.Count > 0; i++)
            foreach (var kind in KindsOf(d, SectionsOf(d)[i].Props))
                foreach (var foot in new[] { false, true })
                    if (HeaderOf(d, i, kind, foot) is { } shared && earlier.Contains(shared)) d = WithNewHeader(d, i, kind, foot, d.Get(shared), out _);
        foreach (var id in earlier.Where(id => HasNumber(d, id))) d = WithoutNumber(d, id);

        if (k == 0) d = WithTitlePage(d, n.AlsoOnTitlePage);
        for (var i = k; i < SectionsOf(d).Count; i++)
        {
            foreach (var kind in KindsOf(d, SectionsOf(d)[i].Props))
            {
                if (kind == HeaderKind.First && i == 0 && !n.AlsoOnTitlePage) continue;
                if (HeaderOf(d, i, kind, !footer) is { } other && HasNumber(d, other)) d = WithoutNumber(d, other);
                if (HeaderOf(d, i, kind, footer) is not { } story) d = WithNewHeader(d, i, kind, footer, null, out story);
                if (!HasNumber(d, story)) d = WithNumber(d, story, n.Place, shown);
                else if (PlaceOf(d, story) != n.Place) d = WithNumber(WithoutNumber(d, story), story, n.Place, shown);
            }
            var props = SectionsOf(d)[i].Props;
            int? start = i == k && (k > 0 || n.FirstNumber != 1) ? n.FirstNumber : null;
            var format = n.Format == "decimal" ? null : n.Format;
            if (props.PageNumberStart != start || props.PageNumberFormat != format) d = WithSection(d, i, props with { PageNumberStart = start, PageNumberFormat = format });
        }
        Apply(EditKind.HeaderFooter, d, Kept(Document, d, Selection));
    }

    /// <summary>The first page of the document with or without a number; whatever else its headers show stays on it.</summary>
    private WordDocument WithTitlePage(WordDocument d, bool numbered)
    {
        var props = SectionsOf(d)[0].Props;
        if (numbered)
        {
            // "different first page" only because it had no number: not needed any more
            var plain = props.TitlePage && new[] { false, true }.All(f => HeaderOf(d, 0, HeaderKind.First, f) is not { } id || d.Paragraphs(id).All(x => x.Paragraph.Text.Length == 0));
            return plain ? WithSection(d, 0, props with { TitlePage = false, Headers = [.. props.Headers.Where(h => h.Type != "first")] }) : d;
        }
        if (!props.TitlePage)
            foreach (var footer in new[] { false, true })
                if (HeaderOf(d, 0, HeaderKind.First, footer) is null && HeaderOf(d, 0, HeaderKind.Default, footer) is { } like) d = WithNewHeader(d, 0, HeaderKind.First, footer, d.Get(like), out _);
        if (!SectionsOf(d)[0].Props.TitlePage) d = WithSection(d, 0, SectionsOf(d)[0].Props with { TitlePage = true });
        foreach (var footer in new[] { false, true })
            if (HeaderOf(d, 0, HeaderKind.First, footer) is { } first && HasNumber(d, first)) d = WithoutNumber(d, first);
        return d;
    }

    /// <summary>Takes all page numbers away, with the section that was made only for them.</summary>
    public void RemovePageNumbers()
    {
        var (d, _) = WithoutOldStart(Document, -1);
        foreach (var id in d.Stories.Keys.Where(id => id.Kind is StoryKind.Header or StoryKind.Footer && HasNumber(d, id)).ToList()) d = WithoutNumber(d, id);
        Apply(EditKind.HeaderFooter, d, Kept(Document, d, Selection));
    }

    /// <summary>
    /// Joins sections that differ in nothing but the numbering that begins there: that is a start of the page numbers chosen earlier.
    /// <paramref name="keep"/>: the section that begins at the new place; its number afterwards is returned.
    /// </summary>
    private static (WordDocument Document, int Keep) WithoutOldStart(WordDocument d, int keep)
    {
        for (var s = SectionsOf(d).Count - 1; s > 0; s--)
        {
            var sections = SectionsOf(d);
            var (a, b) = (sections[s - 1].Props, sections[s].Props);
            if (s == keep || b.PageNumberStart is null || b.Start != SectionStart.NextPage || !SameSetup(a, b) || Shown(d, s - 1).Exists(id => HasNumber(d, id)) || !Shown(d, s).Exists(id => HasNumber(d, id))) continue;
            var own = b.Headers.Where(h => h.Type != "first").ToList();
            d = JoinSections(d, s, b with
            {
                Start = a.Start, TitlePage = a.TitlePage, PageNumberStart = a.PageNumberStart, Headers = [.. a.Headers.Where(h => !own.Exists(o => o.Footer == h.Footer && o.Type == h.Type)), .. own],
            });
            if (s < keep) keep--;
        }
        return (d, keep);
    }

    /// <summary>A selection after blocks of the body were put in or taken out in front of it: it stays in its paragraph.</summary>
    private static DocRange Kept(WordDocument before, WordDocument after, DocRange selection)
    {
        return new DocRange(One(selection.Anchor), One(selection.Focus));

        DocPosition One(DocPosition p)
        {
            if (p.Story != StoryId.Body) return after.Get(p.Story) is null ? after.Start(StoryId.Body) : after.Nearest(p);
            Block[] was = BlockTree.BlocksOf(before.Body), now = BlockTree.BlocksOf(after.Body);
            var block = was[p.Path.Top];
            var at = Array.IndexOf(now, block);
            if (at < 0 && block.Origin.Exists) at = Array.FindIndex(now, b => b.Origin == block.Origin);
            if (at < 0 && block is Paragraph q)
                at = Enumerable.Range(0, now.Length).Where(i => now[i] is Paragraph x && x.Text == q.Text).OrderBy(i => Math.Abs(i - p.Path.Top)).FirstOrDefault(-1);
            return at < 0 ? after.Nearest(p) : after.Nearest(p with { Path = BlockPath.Of([at, .. p.Path.Span[1..]]) });
        }
    }

    // ───────────── turning pages ─────────────

    /// <summary>
    /// Turns pages. <paramref name="range"/> goes from the first place on them to the first place behind them (or the end of the
    /// document). Around them sections are made, paper and margins turn together, headers and page numbers go on. Turned back, sections
    /// that then differ in nothing are joined again.
    /// </summary>
    public void TurnPages(DocRange range, bool landscape)
    {
        range = Real(range);
        if (range.Story != StoryId.Body) return;
        var d = Document;
        var toEnd = range.End >= d.End(StoryId.Body);
        if (range.IsEmpty && !toEnd) return;
        var last = 0;
        // the end first: nothing in front of it moves
        if (!toEnd) (d, last) = SectionFrom(d, range.End);
        var count = SectionsOf(d).Count;
        (d, var first) = SectionFrom(d, d.Nearest(range.Start)); // the page break it stood behind may be gone
        last = toEnd ? SectionsOf(d).Count : last + SectionsOf(d).Count - count;
        for (var i = first; i < last; i++)
            if (SectionsOf(d)[i].Props is var s && s.PageWidth > s.PageHeight != landscape) d = WithSection(d, i, Turned(s, landscape));
        if (!landscape)
            for (var i = Math.Min(last, SectionsOf(d).Count - 1); i >= Math.Max(1, first); i--)
            {
                var sections = SectionsOf(d);
                var (a, b) = (sections[i - 1].Props, sections[i].Props);
                if (b is { Headers.Count: 0, PageNumberStart: null, Start: SectionStart.NextPage, TitlePage: false } && b.PageNumberFormat == a.PageNumberFormat && SameSetup(a, b)) d = JoinSections(d, i, a);
            }
        Apply(EditKind.PageSetup, d, Kept(Document, d, Selection));
    }

    /// <summary>Paper turned by a quarter: what was the top margin is on the left then, the right one at the top.</summary>
    private static SectionProps Turned(SectionProps s, bool landscape)
    {
        int top = Math.Abs(s.MarginTop), bottom = Math.Abs(s.MarginBottom);
        var t = s with { Landscape = landscape, PageWidth = s.PageHeight, PageHeight = s.PageWidth };
        t = landscape ? t with { MarginLeft = top, MarginRight = bottom, MarginTop = s.MarginRight, MarginBottom = s.MarginLeft }
            : t with { MarginTop = s.MarginLeft, MarginBottom = s.MarginRight, MarginRight = top, MarginLeft = bottom };
        if (s.ColumnSizes is not { } columns) return t;
        var by = (t.PageWidth - t.MarginLeft - t.MarginRight) / (double)Math.Max(1, s.PageWidth - s.MarginLeft - s.MarginRight);
        return t with { ColumnSizes = [.. columns.Select(c => new ColumnSize((int)Math.Round(c.Width * by), (int)Math.Round(c.SpaceAfter * by)))] };
    }

    // ───────────── empty pages ─────────────

    /// <summary>
    /// Why a page is empty. <paramref name="first"/>: the first place on it (for a page nothing stands on, the first place behind it);
    /// <paramref name="next"/>: the first place on the page behind it, null = there is none. Null when there is something to see on it.
    /// </summary>
    public BlankPageCause? FindBlankPageCause(DocPosition first, DocPosition? next)
    {
        var d = Document;
        first = d.Nearest(first);
        var end = next is { } given ? d.Nearest(given) : d.End(StoryId.Body);
        if (first.Story != StoryId.Body || first.Path.InTable || end < first) return null;
        var blocks = BlockTree.BlocksOf(d.Body);
        DocPosition? pageBreak = null;
        var section = false;
        var empty = 0;
        for (var i = first.Path.Top; i <= end.Path.Top; i++)
        {
            var isEnd = i == end.Path.Top && next is not null;
            if (isEnd && (end.Path.InTable || end.Offset == 0)) break;
            if (blocks[i] is MarkerBlock) continue;
            if (blocks[i] is not Paragraph p) return null;
            int from = i == first.Path.Top ? first.Offset : 0, to = isEnd ? end.Offset : p.Text.Length;
            for (var k = from; k < to; k++)
                if (p.Text[k] is Paragraph.PageBreak or Paragraph.ColumnBreak) pageBreak ??= new DocPosition(StoryId.Body, BlockPath.Root.Block(i), k);
                else if (!char.IsWhiteSpace(p.Text[k])) return null;
            if (to < p.Text.Length) continue;
            empty++;
            section |= p.Section is not null;
        }
        // a break right in front leads onto the page
        var led = first.Offset > 0 && ((Paragraph)blocks[first.Path.Top]).Text[first.Offset - 1] == Paragraph.PageBreak;
        var range = new DocRange(first, end);
        if (pageBreak is { } b) return Cause(BlankPageKind.PageBreak, new DocRange(b, b.At(b.Offset + 1)));
        if (next is null)
        {
            var before = first.Path.Top - 1;
            while (before >= 0 && blocks[before] is MarkerBlock) before--;
            if (first.Path.Top == blocks.Length - 1 && first.Offset == 0 && before >= 0 && blocks[before] is Table) return Cause(BlankPageKind.ParagraphAfterTable, range);
            return led ? Cause(BlankPageKind.PageBreak, new DocRange(first.At(first.Offset - 1), first)) : empty > 0 ? Cause(BlankPageKind.EmptyParagraphs, range) : null;
        }
        if (section || (first == end && SectionAt(end).Start is SectionStart.OddPage or SectionStart.EvenPage)) return Cause(BlankPageKind.SectionBreak, range);
        // a page break in front, and the next paragraph begins a page by itself
        if (led && empty == 1 && blocks[end.Path.Top] is Paragraph q && end.Offset == 0 && d.Styles.Resolve(q.Props).PageBreakBefore) return Cause(BlankPageKind.PageBreakBefore, new DocRange(end));
        return empty > 0 ? Cause(BlankPageKind.EmptyParagraphs, range) : null;

        BlankPageCause Cause(BlankPageKind kind, DocRange where) => new(kind, where, empty) { Version = d, First = first, Next = next is null ? null : end };
    }

    /// <summary>Removes what makes the page. False when the document was changed since the cause was found.</summary>
    public bool RemoveBlankPage(BlankPageCause cause)
    {
        if (!ReferenceEquals(cause.Version, Document)) return false;
        var d = Document;
        var blocks = BlockTree.BlocksOf(d.Body);
        var first = cause.First;
        // the paragraph the page begins in the middle of, without the break that leads onto the page
        var start = first.Path.Top;
        var led = first.Offset > 0 ? (Paragraph)blocks[start] : null;
        if (led is not null) led = ParaEdit.Remove(led, led.Text[first.Offset - 1] == Paragraph.PageBreak ? first.Offset - 1 : first.Offset, led.Text.Length);
        switch (cause.Kind)
        {
            case BlankPageKind.PageBreak:
            {
                var at = cause.Range.Start;
                var p = ParaEdit.Remove((Paragraph)blocks[at.Path.Top], at.Offset, at.Offset + 1);
                // empty paragraphs in front of the break filled the page together with it
                var from = first.Offset > 0 ? start + 1 : start;
                var gone = p.Text.Length == 0 && p.Section is null && at.Path.Top >= from && at.Path.Top < blocks.Length - 1;
                if (from > at.Path.Top) d = d.WithBlock(StoryId.Body, at.Path, p);
                else d = d.Splice(StoryId.Body, BlockPath.Root, from, at.Path.Top - from + 1, [.. blocks[from..at.Path.Top].Where(b => b is MarkerBlock), .. gone ? Array.Empty<Block>() : [p]]);
                break;
            }
            case BlankPageKind.ParagraphAfterTable: d = d.WithBlock(StoryId.Body, first.Path, Tiny((Paragraph)blocks[start])); break;
            case BlankPageKind.PageBreakBefore: d = d.WithBlock(StoryId.Body, first.Path, led!); break;
            case BlankPageKind.SectionBreak when !blocks[start..cause.Next!.Value.Path.Top].Any(b => b is Paragraph { Section: not null }) || SectionAt(cause.Next.Value).Start is SectionStart.OddPage or SectionStart.EvenPage:
                d = WithSection(d, SectionNumber(d, cause.Next.Value), SectionAt(cause.Next.Value) with { Start = SectionStart.NextPage });
                break;
            case BlankPageKind.SectionBreak:
            {
                var ends = Array.FindIndex(blocks, start, b => b is Paragraph { Section: not null });
                var holder = (Paragraph)blocks[ends];
                // content controls that begin or end on the page stay whole
                Block[] stay = [.. blocks[start..ends].Where(b => b is MarkerBlock)];
                if (led is not null) d = d.Splice(StoryId.Body, BlockPath.Root, start, ends - start + 1, [led.WithSection(holder.Section), .. stay]);
                // the break goes to the paragraph in front of the page; behind a table it stays, but takes no room
                else if (start > 0 && blocks[start - 1] is Paragraph { Section: null } before) d = d.Splice(StoryId.Body, BlockPath.Root, start - 1, ends - start + 2, [before.WithSection(holder.Section), .. stay]);
                else d = d.Splice(StoryId.Body, BlockPath.Root, start, ends - start + 1, [.. stay, Tiny(holder)]);
                break;
            }
            default:
            {
                var from = led is null ? start : start + 1;
                var to = Math.Max(from, cause.Next is { } next ? next.Path.Top : blocks.Length);
                if (led is not null) d = d.WithBlock(StoryId.Body, first.Path, led);
                Block[] stay = [.. blocks[from..to].Where(b => b is MarkerBlock)];
                // the document has to end with a paragraph: behind a table one stays without room
                if (cause.Next is null && (from == 0 || (stay.Length > 0 ? stay[^1] : blocks[from - 1]) is not Paragraph)) stay = [.. stay, Tiny()];
                d = d.Splice(StoryId.Body, BlockPath.Root, from, to - from, stay);
                break;
            }
        }
        Apply(EditKind.Break, d, Kept(Document, d, Selection));
        return true;
    }
}
