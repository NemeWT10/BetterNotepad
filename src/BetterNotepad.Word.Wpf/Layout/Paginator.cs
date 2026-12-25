using System.Collections.Immutable;
using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// Makes the pages of a document one after the other. Every page depends only on where the flow stood at its top, so a pass after
/// an edit starts just before the change and stops as soon as it meets a page of the pass before.
/// </summary>
internal sealed class Paginator
{
    /// <summary>A section with the blocks it covers.</summary>
    /// <summary>A stretch of the flow: the text of a section, or endnotes (their blocks are in <see cref="_endFlow"/>).</summary>
    /// <param name="At">For endnotes the block of the body they stand in front of.</param>
    private sealed record Part(SectionProps Props, int Start, int End, int Section, bool IsNotes = false, int At = 0);

    private readonly LayoutContext x;
    private readonly DocumentLayout? _previous;
    private readonly Action<DocumentLayout>? _progress;
    private readonly FlowFiller _filler;
    private readonly List<Part> _parts = [];
    private readonly List<SectionProps> _sections = [];
    private readonly ImmutableArray<Block> _blocks;
    /// <summary>All endnotes one after the other: a flow of its own behind the body (part index = number of parts).</summary>
    private readonly List<(Story Story, int Block)> _endBlocks = [];
    private readonly List<Block> _endFlow = [];
    private readonly Dictionary<(StoryId Story, double Width, PageFacts Facts), (FillResult Content, bool Fields)> _edges = [];

    public Paginator(LayoutContext context, DocumentLayout? previous, Action<DocumentLayout>? progress)
    {
        x = context;
        _previous = previous;
        _progress = progress;
        _filler = new FlowFiller(context);
        _blocks = context.Document.Body.Blocks;
        var each = NoteSettings.Of(null, x.Document.Settings, true).Place == "sectEnd";
        var ids = new List<int>();
        var from = 0;
        for (var i = 0; i < _blocks.Length; i++)
        {
            References(_blocks[i], ids);
            if (_blocks[i] is not Paragraph { Section: { } s }) continue;
            Section(s, i + 1);
            if (each) Endnotes(s, i + 1);
        }
        Section(x.Document.LastSection, _blocks.Length);
        Endnotes(x.Document.LastSection, _blocks.Length);

        void Section(SectionProps props, int end)
        {
            _parts.Add(new Part(props, from, end, _sections.Count));
            _sections.Add(props);
            from = end;
        }

        // the notes referred to so far, at the end of the document or of every section
        void Endnotes(SectionProps props, int at)
        {
            var start = _endFlow.Count;
            foreach (var id in ids)
                if (x.Document.Get(StoryId.Endnote(id)) is { } s) Append(s);
            ids.Clear();
            if (_endFlow.Count > start) _parts.Add(new Part(props, start, _endFlow.Count, _sections.Count - 1, true, at));
        }

        void Append(Story s)
        {
            for (var i = 0; i < s.Blocks.Length; i++)
            {
                _endBlocks.Add((s, i));
                _endFlow.Add(s.Blocks[i]);
            }
        }

        static void References(Block b, List<int> ids)
        {
            if (b is Paragraph p)
            {
                foreach (var o in p.Objects)
                    if (o.Object is NoteReference { Endnote: true } n && !ids.Contains(n.Id)) ids.Add(n.Id);
            }
            else if (b is Table t)
                foreach (var r in t.Rows)
                    foreach (var c in r.Cells)
                        foreach (var q in c.Blocks) References(q, ids);
        }
    }

    private readonly Dictionary<bool, double> _lines = [];

    /// <summary>Height of the paragraph with the line above the endnotes, or above those that go on on another page; 0 = the document has none.</summary>
    private double EndnoteLine(bool continued, double width)
    {
        if (_lines.TryGetValue(continued, out var known)) return known;
        var type = continued ? "continuationSeparator" : "separator";
        if (x.Document.Stories.Values.FirstOrDefault(s => s.Id.Kind == StoryKind.Endnote && s.NoteType == type) is not { } story) return _lines[continued] = 0;
        var before = x.Story;
        x.Story = story;
        var r = _filler.Fill(story.Blocks, FlowPos.Start, new FillArea { Width = width, KeepTopSpace = true });
        x.Story = before;
        return _lines[continued] = r.Height + r.SpaceBelow;
    }

    // ───────────── the pass ─────────────

    public DocumentLayout Run()
    {
        x.Labels.Count(x.Document.Body);
        var total = _previous?.Pages.Count ?? 1;
        if (_previous is not null) CountSections(_previous.Pages);
        for (var round = 0;; round++)
        {
            var before = string.Join(',', _sectionPages);
            var pages = Pages(round == 0 ? _previous : null, total, round == 0);
            CountSections(pages);
            var usesTotals = pages.Exists(p => p.UsesTotals);
            // boxes that stand in front of the one they go on from
            if (x.Links.Missed && round < 2)
            {
                x.Links.Missed = false;
                total = pages.Count;
                continue;
            }
            if (!usesTotals || pages.Count == total && string.Join(',', _sectionPages) == before || round == 3) return new DocumentLayout { Document = x.Document, Pages = pages, Complete = true };
            total = pages.Count;
        }
    }

    /// <summary>Pages of every section, for SECTIONPAGES: known after a pass, used by the next one.</summary>
    private void CountSections(IReadOnlyList<PageLayout> pages)
    {
        Array.Resize(ref _sectionPages, _sections.Count);
        Array.Clear(_sectionPages);
        foreach (var p in pages)
            if (p.SectionIndex < _sectionPages.Length && !p.HeaderArea.IsEmpty) _sectionPages[p.SectionIndex]++; // not the empty page in front of it
    }

    private int[] _sectionPages = [];

    private List<PageLayout> Pages(DocumentLayout? old, int total, bool report)
    {
        var pages = new List<PageLayout>();
        var cursor = new FlowCursor(0, FlowPos.Start, _parts[0].Props.PageNumberStart ?? 1, 0, _parts[0].Props.LineNumberStart, null);
        var reuse = old is { Complete: true } && old.Document.Styles == x.Document.Styles && old.Document.Settings == x.Document.Settings && old.Document.Stories == x.Document.Stories && old.Document.LastSection == x.Document.LastSection && !x.Links.Any
            ? Unchanged.Between(old, _blocks) : null;
        if (reuse is not null)
        {
            // the page before the first change may take in or give up lines too
            var keep = 0;
            while (keep < old!.Pages.Count && old.Pages[keep].Next is { InEndnotes: false } n && n.Pos.Block < reuse.Value.Same && SameNumbers(old.Pages[keep])) keep++;
            for (var i = 0; i < keep - 1; i++) pages.Add(old.Pages[i]);
            if (pages.Count > 0) cursor = pages[^1].Next!;
        }
        var nextReport = 1;
        for (FlowCursor? at = cursor; at is not null;)
        {
            x.Cancel.ThrowIfCancellationRequested();
            if (reuse is { } u && !at.InEndnotes && at.Pos.Block >= u.ChangedEnd && Meets(old!, at, u.Shift, pages.Count) is { } rest)
            {
                pages.AddRange(rest);
                break;
            }
            var page = new PageMaker(this, at, pages.Count, total).Make();
            pages.Add(page);
            at = page.Next;
            if (report && _progress is not null && pages.Count == nextReport && at is not null)
            {
                nextReport = pages.Count * 4;
                _progress(new DocumentLayout { Document = x.Document, Pages = [.. pages], Complete = false });
            }
        }
        return pages;
    }

    /// <summary>The rest of the old pages when one of them starts exactly here, moved to their new place.</summary>
    private List<PageLayout>? Meets(DocumentLayout old, FlowCursor at, int shift, int index)
    {
        if (index >= old.Pages.Count || old.Pages[index].Start is not { } s || !s.Shift(shift).Equals(at) || old.Pages[index].SectionIndex != _parts[at.Section].Section) return null;
        var rest = new List<PageLayout>(old.Pages.Count - index);
        for (var i = index; i < old.Pages.Count; i++)
        {
            if (!SameNumbers(old.Pages[i])) return null;
            rest.Add(shift == 0 ? old.Pages[i] : Moved.Page(old.Pages[i], shift));
        }
        return rest;
    }

    /// <summary>List numbers and notes on a page are still what they were.</summary>
    private bool SameNumbers(PageLayout page)
    {
        foreach (var p in page.Paragraphs)
        {
            if (p.Story.Kind != StoryKind.Body) continue;
            if (p.Label is not null && x.Labels.Of(p.Paragraph) != p.Label) return false;
            if (p.Paragraph.Objects.Length > 0)
                foreach (var q in p.Shaped.Pieces)
                    if (q.Shown is { } shown && p.Paragraph.ObjectAtOffset(q.Start) is NoteReference { CustomMark: false } r && !(!r.Endnote && x.Notes.IsByPage(r.Id)) && x.Notes.Of(r.Endnote, r.Id) != shown.Text) return false;
        }
        return true;
    }

    // ───────────── one page ─────────────

    /// <summary>Lays out one page. Filled again from its top when a drawing turns out to reach into text placed before it.</summary>
    private sealed class PageMaker(Paginator owner, FlowCursor start, int index, int total)
    {
        private readonly LayoutContext x = owner.x;
        /// <summary>Drawings on this page. Their places are kept once found: text they push away does not take them along.</summary>
        private readonly List<Obstacle> _known = [];
        /// <summary>Drawings that pushed their own paragraph off the page: they go to the next one with it.</summary>
        private readonly HashSet<object> _away = new(ReferenceEqualityComparer.Instance);
        /// <summary>The footnotes that begin on the page.</summary>
        private readonly List<int> _onPage = [];
        /// <summary>The page is taken as it is, whatever else is found.</summary>
        private bool _settled;

        private Part PartAt(int section) => owner._parts[section];

        public PageLayout Make()
        {
            var part = PartAt(start.Section);
            var s = part.Props;
            var number = Numbering.FormatNumber(start.PageNumber, s.PageNumberFormat);
            x.Page = new PageFacts(number, total, SectionPages(), part.Section + 1);
            x.UsedTotals = false;

            var even = start.PageNumber % 2 == 0;
            // a section that has to begin on an odd (even) page leaves an empty one in front when the number does not fit
            if (index > 0 && start.PageOfSection == 0 && !part.IsNotes && s.PageNumberStart is null && (s.Start == SectionStart.OddPage && even || s.Start == SectionStart.EvenPage && !even))
                return Empty(s, number);
            double width = s.PageWidth / 20.0, height = s.PageHeight / 20.0, gutter = s.Gutter / 20.0;
            double left = s.MarginLeft / 20.0, right = s.MarginRight / 20.0, top = Math.Abs(s.MarginTop) / 20.0, bottom = Math.Abs(s.MarginBottom) / 20.0;
            if (x.Settings.MirrorMargins && even) (left, right) = (right, left + (x.Settings.GutterAtTop ? 0 : gutter));
            else if (x.Settings.GutterAtTop) top += gutter;
            else left += gutter;
            var kind = s.TitlePage && start.PageOfSection == 0 ? "first" : x.Settings.EvenAndOddHeaders && even ? "even" : "default";
            var frame = new PageFrame(width, height, left, top, right, bottom, even);
            var page = new PageBuilder();
            double headerTop = s.HeaderDistance / 20.0, footerBottom = height - s.FooterDistance / 20.0;
            var header = HeaderOf(part.Section, false, kind);
            var footer = HeaderOf(part.Section, true, kind);
            double bodyTop = top, bodyBottom = height - bottom, headerHeight = 0, footerHeight = 0;
            FillResult? headerContent = null, footerContent = null;
            if (header is not null)
            {
                headerContent = Edge(header, frame, new Point(left, headerTop));
                headerHeight = EdgeHeight(headerContent);
                // a tall header pushes the text down, unless the margin was given as exact
                if (s.MarginTop >= 0) bodyTop = Math.Max(bodyTop, headerTop + headerHeight);
            }
            if (footer is not null)
            {
                footerContent = Edge(footer, frame, new Point(left, 0));
                footerHeight = EdgeHeight(footerContent);
                if (s.MarginBottom >= 0) bodyBottom = Math.Min(bodyBottom, footerBottom - footerHeight);
                footerContent = Edge(footer, frame, new Point(left, footerBottom - footerHeight));
            }
            if (bodyBottom < bodyTop + 20) bodyBottom = bodyTop + 20;

            FlowCursor? next = null;
            var columns = new List<Rect>();
            // every round finds a drawing or sends one away; the limit is for pages crowded with them
            for (var attempt = 0; attempt < 100; attempt++)
            {
                _settled = attempt == 99;
                page = new PageBuilder();
                columns.Clear();
                // numbers that begin anew on the page are known when it is filled; other ones may change the lines
                if (Body(page, frame, bodyTop, bodyBottom, columns, out next) && (_settled || !x.Notes.CountPage(_onPage))) break;
            }
            if (s.VAlign is CellAlign.Center or CellAlign.Bottom && next?.Pos.AtBlockStart != false)
            {
                // text in the middle or at the end of the page: once more, beginning lower by the free height or half of it
                var ends = page.Lines.Where(l => !l.Paragraph.Collapsed).Select(l => l.Bottom).DefaultIfEmpty(bodyTop).Max();
                var free = (bodyBottom - ends) * (s.VAlign == CellAlign.Center ? 0.5 : 1) - 0.02;
                var moved = new PageBuilder();
                var places = new List<Rect>();
                if (free > 0.5 && page.Lines.TrueForAll(l => l.Paragraph.Story.Kind == StoryKind.Body) && Body(moved, frame, bodyTop + free, bodyBottom, places, out var same) && Equals(same, next)) (page, columns) = (moved, places);
            }
            LineNumbers(page, s, frame, ref next);
            if (headerContent is not null) page.Add(headerContent, left, headerTop, PageBuilder.Home.InStory(header!.Id));
            if (footerContent is not null) page.Add(footerContent, left, footerBottom - footerHeight, PageBuilder.Home.InStory(footer!.Id));
            PageBorders.Add(page, s, frame, start.PageOfSection == 0, bodyTop, bodyBottom);

            var first = part.IsNotes ? part.At : start.Pos.Block;
            var end = next is null ? owner._blocks.Length : next.InEndnotes ? PartAt(next.Section).At : next.Pos.AtBlockStart ? next.Pos.Block : next.Pos.Block + 1;
            return new PageLayout
            {
                Index = index, Number = start.PageNumber, NumberText = number, Width = width, Height = height, Section = s, SectionIndex = part.Section,
                Body = new Rect(left, bodyTop, Math.Max(0, frame.MarginWidth), bodyBottom - bodyTop), Columns = [.. columns],
                HeaderArea = new Rect(left, headerTop, Math.Max(0, frame.MarginWidth), Math.Max(headerHeight, Math.Max(12, bodyTop - headerTop))),
                FooterArea = new Rect(left, bodyBottom, Math.Max(0, frame.MarginWidth), Math.Max(12, footerBottom - bodyBottom)),
                Header = header?.Id, Footer = footer?.Id, HeaderKind = kind, Lines = [.. page.Lines], Paragraphs = [.. page.Paragraphs], Tables = [.. page.Tables], Floats = page.FloatsInOrder(),
                Decorations = [.. page.Decorations], Numbers = [.. page.Numbers], Paper = x.Document.Background?.Resolve(x.Document.Theme), FirstBlock = first, EndBlock = Math.Max(first, end), Picture = new object(), UsesTotals = x.UsedTotals, Start = start, Next = next, Theme = x.Document.Theme,
            };
        }

        private PageLayout Empty(SectionProps s, string number)
        {
            double w = s.PageWidth / 20.0, h = s.PageHeight / 20.0, l = s.MarginLeft / 20.0, t = Math.Abs(s.MarginTop) / 20.0, inner = Math.Max(0, w - l - s.MarginRight / 20.0);
            return new PageLayout
            {
                Index = index, Number = start.PageNumber, NumberText = number, Width = w, Height = h, Section = s, SectionIndex = start.Section, Body = new Rect(l, t, inner, Math.Max(0, h - t - Math.Abs(s.MarginBottom) / 20.0)),
                HeaderArea = Rect.Empty, FooterArea = Rect.Empty, Lines = [], Paragraphs = [], Tables = [], Floats = [], FirstBlock = start.Pos.Block, EndBlock = start.Pos.Block, Picture = new object(),
                Start = start, Next = start with { PageNumber = start.PageNumber + 1 }, Theme = x.Document.Theme, Paper = x.Document.Background?.Resolve(x.Document.Theme),
            };
        }

        private int SectionPages() => PartAt(start.Section).Section is var i && i < owner._sectionPages.Length ? Math.Max(1, owner._sectionPages[i]) : 1;

        /// <summary>Numbers beside the lines of the text (w:lnNumType); tables, notes and frames have none.</summary>
        private void LineNumbers(PageBuilder page, SectionProps s, PageFrame frame, ref FlowCursor? next)
        {
            var number = s.LineNumberRestart is null or "newPage" ? s.LineNumberStart : start.LineNumber;
            if (s.LineNumberEvery is not > 0)
            {
                if (next is not null) next = next with { LineNumber = NextNumber(next, start.LineNumber) };
                return;
            }
            var every = s.LineNumberEvery!.Value;
            var style = x.Styles.ByName("line number", StyleKind.Character);
            var format = x.Styles.Resolve(style is null ? RunProps.Empty : new RunProps { Style = style.Id }, x.Styles.DefaultParagraphStyle);
            var gap = s.LineNumberDistance > 0 ? s.LineNumberDistance / 20.0 : 18;
            var last = double.NaN;
            foreach (var l in page.Lines)
            {
                var p = l.Paragraph;
                if (p.Story.Kind != StoryKind.Body || p.Cell is not null || p.Collapsed || p.Format.Props.SuppressLineNumbers == true || p.Format.Props.Frame is not null || l.Top == last) continue;
                last = l.Top;
                if (number % every == 0) page.Numbers.Add(new MarginText(number.ToString(System.Globalization.CultureInfo.InvariantCulture), p.ColumnLeft - gap, l.Baseline, format));
                number++;
            }
            if (next is not null) next = next with { LineNumber = NextNumber(next, number) };
        }

        /// <summary>What the numbers go on with on the next page: a section may ask for a new beginning.</summary>
        private int NextNumber(FlowCursor next, int number) =>
            PartAt(next.Section) is { IsNotes: false } to && to.Section != PartAt(start.Section).Section && to.Props is { LineNumberRestart: "newSection" } p ? p.LineNumberStart : number;

        // ───────────── header and footer ─────────────

        /// <summary>The header of a kind of page: the section's own, or the one of a section before.</summary>
        private Story? HeaderOf(int section, bool footer, string kind)
        {
            for (var i = section; i >= 0; i--)
                foreach (var h in owner._sections[i].Headers)
                    if (h.Footer == footer && h.Type == kind) return x.Document.Get(new StoryId(footer ? StoryKind.Footer : StoryKind.Header, h.RelId));
            return null;
        }

        private FillResult Edge(Story story, PageFrame frame, Point origin)
        {
            var before = x.Story;
            x.Story = story;
            x.Labels.Count(story);
            try
            {
                return owner._filler.Fill(story.Blocks, FlowPos.Start, new FillArea { Width = Math.Max(1, frame.MarginWidth), Page = frame, Origin = origin, KeepTopSpace = true });
            }
            finally
            {
                x.Story = before;
            }
        }

        private static double EdgeHeight(FillResult r) => r.Height + r.SpaceBelow;

        // ───────────── body ─────────────

        /// <summary>False when a drawing was found that changes text already placed: fill the page again.</summary>
        private bool Body(PageBuilder page, PageFrame frame, double top, double bottom, List<Rect> columns, out FlowCursor? next)
        {
            // notes of all sections on the page are placed together at its end, once the text is known
            var notes = new List<PlacedNotes>();
            _onPage.Clear();
            var done = Sections(page, frame, top, bottom, columns, notes, out next);
            PlaceNotes(page, notes, bottom);
            return done;
        }

        private readonly record struct PlacedNotes(NoteArea Area, List<NoteArea.Piece> Pieces, double Height, double? Top);

        /// <summary>Fills the page with one section after the other as long as they go on on the same page.</summary>
        private bool Sections(PageBuilder page, PageFrame frame, double top, double bottom, List<Rect> columns, List<PlacedNotes> notes, out FlowCursor? next)
        {
            var section = start.Section;
            var pos = start.Pos;
            var y = top;
            var rest = start.Notes;
            ParaFormat? above = null;
            next = null;
            var lineNumber = start.LineNumber;
            var band = 0;
            // one area for the notes of the page; before Word 2013 every column has its own
            var shared = x.Modern ? new NoteArea(x, owner._filler, rest) : null;
            // a new section keeps the space before its first paragraph, as far as it is more than the space after the one above
            if (start.PageOfSection == 0 && start.Section > 0 && start.Pos.AtBlockStart && !PartAt(start.Section).IsNotes) above = LastFormat(start.Section - 1);
            // up to Word 2010 so does a paragraph that asks for a page of its own
            else if (!x.Modern && start.Pos is { AtBlockStart: true, Block: > 0 and var first } && !PartAt(start.Section).IsNotes && owner._blocks[first] is Paragraph opening && owner._blocks[first - 1] is Paragraph closing
                     && x.Styles.Resolve(opening.Props).PageBreakBefore) above = x.Styles.Resolve(closing.Props);
            var found = new HashSet<object>(ReferenceEqualityComparer.Instance);
            while (true)
            {
                var part = PartAt(section);
                var ending = part.IsNotes;
                IReadOnlyList<Block> blocks = ending ? owner._endFlow : owner._blocks;
                var end = part.End;
                var follows = section + 1 < owner._parts.Count ? owner._parts[section + 1] : null;
                double left = frame.Left, right = frame.Right;
                if (section != start.Section) (left, right) = (part.Props.MarginLeft / 20.0 + (x.Settings.GutterAtTop ? 0 : part.Props.Gutter / 20.0), part.Props.MarginRight / 20.0);
                var cols = Columns(part.Props, frame.Width - left - right);
                var grid = part.Props.GridType is "lines" or "linesAndChars" or "snapToChars" && part.Props.GridLinePitch > 0 ? new Grid(part.Props.GridLinePitch / 20.0) : Grid.None;
                var continued = follows is { IsNotes: true } || follows?.Props.Start == SectionStart.Continuous;
                var noted = shared?.Count ?? 0;
                // endnotes begin below a line over all columns; on further pages one stands in the first column
                double line = 0, lead = 0;
                if (ending && pos.Equals(new FlowPos(part.Start))) y += line = owner.EndnoteLine(false, cols[0].Width);
                else if (ending) lead = owner.EndnoteLine(true, cols[0].Width);
                var filled = FillColumns(bottom - y, pos, rest);
                if (line > 0 && filled.Result[0].Items.Count > 0) Separator(page, left + cols[0].Left, y - line, cols[0].Width, line, false);
                if (lead > 0) Separator(page, left + cols[0].Left, y, cols[0].Width, lead, true);
                // in old documents a page with notes ends with its section
                if (!x.Modern && filled.Areas.Exists(n => n.Used)) continued = false;
                if (part.Props.VJustify && cols.Count == 1 && band == 0 && !continued && filled.Result[0] is { Notes.Count: 0 } only && !filled.Areas.Exists(n => n.Used)) Spread(only, bottom - y);
                if (filled.Result[^1].Next is null && cols.Count > 1 && continued)
                {
                    // The columns of a section that ends in the middle of a page are made equally long. Word does not look for the least height: it begins with
                    // all the text (the space after each paragraph counts) shared out evenly over their widths and adds ten points until everything finds room. The space after
                    // the last paragraph may hang over, and so may the line spacing of the last line of a column.
                    var most = bottom - y;
                    for (var height = filled.Result.Sum(r => (r.Height + r.SpaceBelow) * r.Width) / cols.Sum(c => c.Width); height < most; height += 10)
                    {
                        var trial = FillColumns(height, pos, rest);
                        if (trial.Result[^1].Next is not null || !trial.Result.TrueForAll(r => r.Height - Hanging(r) <= height + 0.01 && !r.Torn)) continue;
                        filled = trial;
                        break;
                    }
                    shared?.Begin(noted, 0, 0);
                    foreach (var r in filled.Result) shared?.Add(r.Notes, double.PositiveInfinity);
                }
                foreach (var (r, i) in filled.Result.Select((r, i) => (r, i)))
                {
                    foreach (var o in r.Obstacles)
                    {
                        if (o.Block < 0) continue;
                        found.Add(o.Source);
                        var onPage = Shifted(o, left + cols[i].Left, y);
                        var known = _known.FindIndex(k => ReferenceEquals(k.Source, o.Source));
                        if (known >= 0 && Close(_known[known].Area, onPage.Area)) continue;
                        // new on this page: only what stands above or beside its anchor was laid out without it
                        var reaches = known >= 0 || Reaches(filled.Result, o, i, cols, left, y, onPage);
                        if (known >= 0) _known[known] = onPage;
                        else _known.Add(onPage);
                        if (reaches && !_settled) return false;
                    }
                }
                var lowest = 0.0;
                NoteRest? left2 = null;
                for (var i = 0; i < filled.Result.Count; i++)
                {
                    var r = filled.Result[i];
                    var columnX = left + cols[i].Left;
                    columns.Add(new Rect(columnX, y, cols[i].Width, Math.Max(0, filled.Result[^1].Next is null ? filled.Result.Max(q => q.Height + q.SpaceBelow) : bottom - y)));
                    var story = StoryId.Body;
                    page.Add(r, columnX, y, ending ? new PageBuilder.Home(b => (owner._endBlocks[b].Story.Id, BlockPath.Of(owner._endBlocks[b].Block))) : PageBuilder.Home.InStory(story));
                    lowest = Math.Max(lowest, r.Height);
                    _onPage.AddRange(r.Notes);
                    if (shared is null) left2 = Place(filled.Areas[i], bottom - y - r.Height + r.Overhang, y + r.Height + r.SpaceBelow) ?? left2;
                }
                if (shared is not null)
                {
                    notes.Clear();
                    left2 = Place(shared, bottom - y - lowest, y + filled.Result.Max(r => r.Height + r.SpaceBelow));
                }
                if (part.Props.ColumnLine && cols.Count > 1)
                    for (var i = 1; i < filled.Result.Count; i++)
                    {
                        var middle = left + (cols[i - 1].Left + cols[i - 1].Width + cols[i].Left) / 2;
                        page.Decorations.Add(new Decoration(new Rect(middle - 0.25, y, 0.5, Math.Max(0, lowest)), Rgba.Black, "single", true));
                    }
                rest = null;
                var last = filled.Result[^1];
                if (last.Next is { } go)
                {
                    if (Forget(found)) return false;
                    next = new FlowCursor(section, go, start.PageNumber + 1, part.Section == PartAt(start.Section).Section ? start.PageOfSection + 1 : 1, lineNumber, left2) { InEndnotes = ending };
                    return true;
                }
                band++;
                // the section is finished; the space after a paragraph that ends in one of its columns still counts
                y += filled.Result.Max(r => r.Height + r.SpaceBelow);
                above = last.Last;
                // an empty paragraph with the section break has no height, but its space after is what counts for the next section
                if (!ending && part.End > part.Start && owner._blocks[part.End - 1] is Paragraph { Section: not null, Text.Length: 0 } mark) above = x.Styles.Resolve(mark.Props);
                if (follows is { } following)
                {
                    if (following.IsNotes || following.Props.Start == SectionStart.Continuous && SamePaper(part.Props, following.Props) && left2 is null && y < bottom && (x.Modern || notes.Count == 0))
                    {
                        section++;
                        pos = new FlowPos(following.Start);
                        continue;
                    }
                    next = new FlowCursor(section + 1, new FlowPos(following.Start), following.Props.PageNumberStart ?? start.PageNumber + 1, 0, lineNumber, left2);
                    return !Forget(found);
                }
                if (left2 is not null) next = new FlowCursor(section, new FlowPos(end), start.PageNumber + 1, start.PageOfSection + 1, lineNumber, left2) { InEndnotes = ending };
                return !Forget(found);

                NoteRest? Place(NoteArea area, double room, double textEnd)
                {
                    var (pieces, height, over) = area.Place(room);
                    if (pieces.Count > 0) notes.Add(new PlacedNotes(area, pieces, height, NoteSettings.Of(part.Props, x.Settings, false).Place == "beneathText" ? Math.Min(textEnd, bottom - height) : null));
                    return over;
                }

                static double Hanging(FillResult r) => r.Items.Count > 0 && r.Items[^1] is PlacedParagraph { Lines.Count: > 0 } p ? p.Lines[^1].Line.Height - p.Lines[^1].Line.Needed : 0;

                (List<FillResult> Result, List<NoteArea> Areas) FillColumns(double height, FlowPos origin, NoteRest? carried)
                {
                    var results = new List<FillResult>();
                    var areas = new List<NoteArea>();
                    if (shared is not null)
                    {
                        areas.Add(shared);
                        shared.Columns = [.. cols.Select(c => (left + c.Left, c.Width))];
                    }
                    double reserved = 0, slack = bottom - y - height;
                    int[] before = [];
                    for (var round = 0;; round++)
                    {
                        results.Clear();
                        shared?.Begin(noted, reserved, slack);
                        var from = origin;
                        for (var i = 0; i < cols.Count; i++)
                        {
                            var room = shared;
                            if (room is null) areas.Add(room = new NoteArea(x, owner._filler, i == 0 ? carried : null) { Columns = [(left + cols[i].Left, cols[i].Width)] });
                            var lower = i == 0 ? lead : 0;
                            var corner = new Point(left + cols[i].Left, y + lower);
                            x.Story = x.Document.Body;
                            var r = owner._filler.Fill(blocks, from, new FillArea
                            {
                                Width = cols[i].Width, Height = cols.Count > 1 ? height : height - lower, EndBlock = end, Below = y > top + 0.01, Further = i > 0 && shared is not null, KeepTopSpace = index == 0 && from.Block == 0 && from.AtBlockStart && !ending, Grid = grid, Notes = room, Origin = corner,
                                Page = frame, Breaks = true, Obstacles = [.. _known.Select(o => Shifted(o, -corner.X, -corner.Y) with { Block = -1 })], Above = i == 0 ? above : y > top + 0.01 && from.AtBlockStart && from.Block > part.Start && blocks[from.Block - 1] is Paragraph last ? x.Styles.Resolve(last.Props) : null, Away = _away,
                                StoryOf = ending ? b => owner._endBlocks[b].Story : null,
                            });
                            if (lower > 0) Shift(r, lower);
                            results.Add(r);
                            room.Add(r.Notes, bottom - y - r.Height + r.Overhang);
                            if (r.Next is null || r.End == FillEnd.PageBreak) break;
                            from = r.Next;
                        }
                        if (shared is not null && before.Except(shared.Notes).ToList() is { Count: > 0 } lost && round < 20)
                        {
                            // the room kept free for a note pushed its own line away: the page ends before that line
                            shared.Away.UnionWith(lost);
                            (reserved, before) = (0, []);
                            continue;
                        }
                        // columns filled before the notes of a later one were known may reach into them: once more with that room kept free
                        if (shared is null || results.Count == 1 || round >= 20 || results.TrueForAll(r => r.Height - r.Overhang + shared.Height - slack <= height + 0.01)) return (results, areas);
                        reserved = Math.Max(reserved, shared.Height);
                        before = [.. shared.Notes];
                    }
                }
            }
        }

        /// <summary>The notes stand at the page's end, or right below the text.</summary>
        private static void PlaceNotes(PageBuilder page, List<PlacedNotes> notes, double bottom)
        {
            foreach (var n in notes)
            {
                var at = n.Top ?? bottom - n.Height;
                // the separator is a line, not text: no place for the caret
                Separator(page, n.Pieces[0].Left, at, n.Area.Columns[0].Width, n.Pieces[0].Content.Height, n.Area.Continued);
                foreach (var p in n.Pieces.Skip(1)) page.Add(p.Content, p.Left, at + p.Top, PageBuilder.Home.InStory(p.Story));
            }
        }

        private static void Shift(FillResult r, double by)
        {
            foreach (var item in r.Items) Lower(item, by);
            r.Height += by;
        }

        private static void Lower(Placed item, double by)
        {
            item.Top += by;
            if (item is PlacedParagraph p)
                for (var i = 0; i < p.Lines.Count; i++) p.Lines[i] = p.Lines[i] with { Top = p.Lines[i].Top + by };
        }

        /// <summary>Vertically justified pages: the free height goes between the paragraphs in equal parts.</summary>
        private static void Spread(FillResult r, double room)
        {
            var items = r.Items.Where(i => i is not PlacedParagraph { Collapsed: true }).ToList();
            var free = room - r.Height;
            if (items.Count < 2 || free < 0.5 || r.Floats.Count + r.Frames.Count > 0) return;
            for (var k = 1; k < items.Count; k++) Lower(items[k], free * k / (items.Count - 1));
            r.Height = room;
        }

        /// <summary>Drops drawings that went to the next page with their paragraph after all.</summary>
        private bool Forget(HashSet<object> found)
        {
            foreach (var o in _known)
                if (!found.Contains(o.Source)) _away.Add(o.Source);
            return _known.RemoveAll(o => !found.Contains(o.Source)) > 0 && !_settled;
        }

        /// <summary>The paragraph a section ends with, also an empty one that only carries the break.</summary>
        private ParaFormat? LastFormat(int section) =>
            owner._parts[section] is { IsNotes: false } part && part.End > part.Start && owner._blocks[part.End - 1] is Paragraph p ? x.Styles.Resolve(p.Props) : null;

        private static bool SamePaper(SectionProps a, SectionProps b) => a.PageWidth == b.PageWidth && a.PageHeight == b.PageHeight;

        private static Obstacle Shifted(Obstacle o, double dx, double dy) => o with { Area = Rect.Offset(o.Area, dx, dy), Box = Rect.Offset(o.Box, dx, dy) };

        private static bool Close(Rect a, Rect b) => Math.Abs(a.X - b.X) < 0.05 && Math.Abs(a.Y - b.Y) < 0.05 && Math.Abs(a.Width - b.Width) < 0.05 && Math.Abs(a.Height - b.Height) < 0.05;

        /// <summary>Whether text placed before a drawing was known stands where the drawing is.</summary>
        private static bool Reaches(List<FillResult> filled, Obstacle o, int column, List<(double Left, double Width)> cols, double left, double y, Obstacle onPage)
        {
            for (var i = 0; i < filled.Count; i++)
                foreach (var item in filled[i].Items)
                {
                    // from its own paragraph on the column knew the drawing
                    if (i == column && item is PlacedParagraph p && (ReferenceEquals(p.Text.Paragraph, o.Source) || p.Text.Paragraph.Objects.Any(q => ReferenceEquals(q.Object, o.Source)))) break;
                    var box = new Rect(left + cols[i].Left, y + item.Top, cols[i].Width, item.Height);
                    if (box.IntersectsWith(onPage.Area) && box.Bottom > onPage.Area.Top + 0.05 && box.Top < onPage.Area.Bottom - 0.05) return true;
                }
            return false;
        }

        private static void Separator(PageBuilder page, double x, double top, double width, double height, bool continued) =>
            page.Decorations.Add(new Decoration(new Rect(x, top + height * 0.62, continued ? width : Math.Min(144, width), 0.6), Rgba.Black, "single", true));

        private static List<(double Left, double Width)> Columns(SectionProps s, double width)
        {
            var list = new List<(double, double)>();
            if (s.ColumnSizes is { Count: > 0 } sizes)
            {
                var at = 0.0;
                foreach (var c in sizes)
                {
                    list.Add((at, Math.Max(1, c.Width / 20.0)));
                    at += (c.Width + c.SpaceAfter) / 20.0;
                }
                return list;
            }
            var n = Math.Max(1, s.Columns);
            var gap = n > 1 ? s.ColumnSpace / 20.0 : 0;
            var w = Math.Max(1, (width - gap * (n - 1)) / n);
            for (var i = 0; i < n; i++) list.Add((i * (w + gap), w));
            return list;
        }
    }
}

/// <summary>Which blocks two versions of a body share at their start and end.</summary>
internal readonly record struct Unchanged(int Same, int ChangedEnd, int Shift)
{
    public static Unchanged? Between(DocumentLayout old, ImmutableArray<Block> now)
    {
        var before = old.Document.Body.Blocks;
        int n = Math.Min(before.Length, now.Length), a = 0, b = 0;
        while (a < n && ReferenceEquals(before[a], now[a])) a++;
        while (b < n - a && ReferenceEquals(before[^(b + 1)], now[^(b + 1)])) b++;
        // sections are found by their last paragraph: a change of one of these moves the borders of all that follows
        for (var i = a; i < before.Length - b; i++)
            if (before[i] is Paragraph { Section: not null }) return null;
        for (var i = a; i < now.Length - b; i++)
            if (now[i] is Paragraph { Section: not null }) return null;
        return new Unchanged(a, now.Length - b, now.Length - before.Length);
    }
}

/// <summary>Copies of a page whose blocks have moved to other indices: same picture, new paths.</summary>
internal static class Moved
{
    public static PageLayout Page(PageLayout p, int shift)
    {
        var cells = new Dictionary<CellBox, CellBox>(ReferenceEqualityComparer.Instance);
        var tables = new TableBox[p.Tables.Count];
        for (var i = 0; i < tables.Length; i++)
        {
            var t = p.Tables[i];
            if (t.Story.Kind != StoryKind.Body)
            {
                tables[i] = t;
                continue;
            }
            var rows = new RowBox[t.Rows.Count];
            var copy = tables[i] = new TableBox { Story = t.Story, Path = t.Path.Shift(shift), Table = t.Table, Bounds = t.Bounds, ColumnEdges = t.ColumnEdges, Rows = rows, Floating = t.Floating, Placed = t.Placed, Origin = t.Origin, Map = t.Map };
            for (var r = 0; r < rows.Length; r++)
            {
                var row = t.Rows[r];
                rows[r] = new RowBox { Row = row.Row, Top = row.Top, Bottom = row.Bottom, Repeated = row.Repeated, HasStart = row.HasStart, HasEnd = row.HasEnd };
                rows[r].Cells = [.. row.Cells.Select(c => cells[c] = new CellBox { Table = copy, Row = c.Row, Cell = c.Cell, Column = c.Column, Span = c.Span, Rows = c.Rows, Bounds = c.Bounds, Content = c.Content })];
            }
        }
        var lines = new Dictionary<LineBox, LineBox>(ReferenceEqualityComparer.Instance);
        var paragraphs = new ParagraphBox[p.Paragraphs.Count];
        for (var i = 0; i < paragraphs.Length; i++)
        {
            var b = p.Paragraphs[i];
            if (b.Story.Kind != StoryKind.Body)
            {
                paragraphs[i] = b;
                continue;
            }
            var copy = paragraphs[i] = new ParagraphBox
            {
                Story = b.Story, Path = b.Path.Shift(shift), Paragraph = b.Paragraph, Format = b.Format, Bounds = b.Bounds, ColumnLeft = b.ColumnLeft, ColumnWidth = b.ColumnWidth, Label = b.Label, LabelBounds = b.LabelBounds,
                Repeated = b.Repeated, Cell = b.Cell is { } c ? cells.GetValueOrDefault(c, c) : null, HasStart = b.HasStart, HasEnd = b.HasEnd, Shaped = b.Shaped, Map = b.Map, Cut = b.Cut, HasSplitRows = b.HasSplitRows,
                BorderTop = b.BorderTop, BorderBottom = b.BorderBottom, BorderBetween = b.BorderBetween, JoinedBelow = b.JoinedBelow, Collapsed = b.Collapsed,
            };
            copy.Lines = [.. b.Lines.Select(l => lines[l] = new LineBox(copy, l.Line, l.ColumnLeft, l.Top))];
        }
        return new PageLayout
        {
            Index = p.Index, Number = p.Number, NumberText = p.NumberText, Width = p.Width, Height = p.Height, Section = p.Section, SectionIndex = p.SectionIndex, Body = p.Body, Columns = p.Columns, HeaderArea = p.HeaderArea,
            FooterArea = p.FooterArea, Header = p.Header, Footer = p.Footer, HeaderKind = p.HeaderKind, Lines = [.. p.Lines.Select(l => lines.GetValueOrDefault(l, l))], Paragraphs = paragraphs, Tables = tables,
            Floats = [.. p.Floats.Select(f => f.Anchor.Story.Kind != StoryKind.Body ? f : new FloatBox
            {
                Anchor = f.Anchor with { Path = f.Anchor.Path.Shift(shift) }, Object = f.Object, Piece = f.Piece, Bounds = f.Bounds, BehindText = f.BehindText, Wrap = f.Wrap, Origin = f.Origin,
            })],
            Decorations = p.Decorations, Numbers = p.Numbers, Paper = p.Paper, FirstBlock = p.FirstBlock + shift, EndBlock = p.EndBlock + shift, Picture = p.Picture, UsesTotals = p.UsesTotals, Theme = p.Theme, Start = p.Start?.Shift(shift), Next = p.Next?.Section < int.MaxValue ? p.Next?.Shift(shift) : null,
        };
    }
}
