using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;

namespace BetterNotepad.Word.Wpf.Printing;

/// <summary>
/// A laid out Word document as pages for the printer or a PDF: text black on white as in the file, without comments; links, headings
/// and page numbers go along for the PDF. A page is made when it is asked for, so a long document costs nothing until it is drawn.
/// </summary>
public static class WordPrinting
{
    /// <param name="layout">A finished layout (<see cref="DocumentLayout.Complete"/>). May be used while the document is edited on: it does not change.</param>
    /// <param name="package">The document's package, for the addresses of links.</param>
    public static IReadOnlyList<PrintPage> Pages(DocumentLayout layout, OfficePackage package) => new PageList(layout, package);

    /// <summary>What a PDF says about itself: the title and author the document names, nothing else.</summary>
    /// <param name="fallbackTitle">Used when the document has no title: the file's name.</param>
    public static PdfExportOptions Information(WordDocument document, OfficePackage package, string? fallbackTitle = null)
    {
        var (title, author) = DocumentProperties.Read(package);
        return new PdfExportOptions { Title = title ?? fallbackTitle, Author = author, Language = document.Styles.DefaultRun.Lang };
    }

    /// <summary>
    /// Only the selected text as a document of its own on the same paper, without headers and footers: lay it out with the same engine
    /// and print those pages. Null when nothing is selected.
    /// </summary>
    public static WordDocument? Selection(WordDocument document, OfficePackage package, DocRange range)
    {
        if (range.IsEmpty) return null;
        var editor = new DocumentEditor(document, package);
        var section = range.Story.Kind == StoryKind.Body ? editor.SectionAt(range.Start) : document.LastSection;
        return editor.Copy(range).Document with { LastSection = section with { Headers = [] } };
    }

    private sealed class PageList(DocumentLayout layout, OfficePackage package) : IReadOnlyList<PrintPage>
    {
        private readonly DocumentEditor _document = new(layout.Document, package);
        private Dictionary<string, DocPosition>? _bookmarks;
        private Dictionary<StoryId, DocPosition>? _references;
        private ILookup<int, PageBookmark>? _headings;

        public int Count => layout.Pages.Count;

        public PrintPage this[int index]
        {
            get
            {
                var page = layout.Pages[index];
                return new PrintPage(page.Width, page.Height, dc => PageRenderer.Draw(page, dc))
                {
                    Label = page.NumberText.Length > 0 ? page.NumberText : null,
                    FindLinks = () => Links(page),
                    Bookmarks = [.. (_headings ??= Headings())[index]],
                };
            }
        }

        public IEnumerator<PrintPage> GetEnumerator()
        {
            for (var i = 0; i < Count; i++) yield return this[i];
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        private ILookup<int, PageBookmark> Headings()
        {
            var found = new List<(int Page, PageBookmark Mark)>();
            foreach (var h in DocumentEditor.HeadingsOf(layout.Document))
                if (layout.Find(h.Position) is { } at)
                    found.Add((at.Page, new PageBookmark(h.Level, string.IsNullOrWhiteSpace(h.Number) ? h.Text : h.Number.Trim() + " " + h.Text, at.Line.Top)));
            return found.ToLookup(f => f.Page, f => f.Mark);
        }

        // ───────────── links ─────────────

        private List<PageLink> Links(PageLayout page)
        {
            var links = new List<PageLink>();
            foreach (var box in page.AllParagraphs)
            {
                var p = box.Paragraph;
                var until = 0; // a page number inside a link of a table of contents leads to the same place
                for (var i = 0; i < p.Marks.Length; i++)
                {
                    if (p.Marks[i].Offset < until || p.Marks[i].Mark.Kind is not (MarkKind.LinkStart or MarkKind.FieldStart)) continue;
                    var (url, bookmark) = Target(box.Story, p.Marks[i].Mark);
                    if (url is null && bookmark is null) continue;
                    var end = ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length);
                    int from = p.Marks[i].Offset, to = end < 0 ? p.Text.Length : p.Marks[end].Offset;
                    until = Math.Max(until, to);
                    Add(box, from, to, url, bookmark is null ? null : Place(bookmark, page.Index));
                }
                foreach (var o in p.Objects)
                    switch (o.Object)
                    {
                        case NoteReference n: Add(box, o.Offset, o.Offset + 1, null, new DocPosition(n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id), BlockPath.Of(0), 0)); break;
                        case NoteNumber: Add(box, o.Offset, o.Offset + 1, null, (_references ??= References()).TryGetValue(box.Story, out var at) ? at : null); break;
                    }
                foreach (var line in box.Lines)
                    foreach (var o in line.Objects())
                        if (o.Object is DrawingObject d) Drawing(d, box.Story, Turned(box, o.Bounds));
            }
            foreach (var f in page.Floats) Drawing(f.Object, f.Anchor.Story, f.Bounds);
            return links;

            void Add(ParagraphBox box, int from, int to, string? url, DocPosition? target)
            {
                (int Page, LineBox Line)? place = target is { } t ? layout.Find(t, near: page.Index) : null;
                if (url is null && place is null) return;
                foreach (var line in box.Lines)
                {
                    int a = Math.Max(from, line.Start), b = Math.Min(to, line.CaretEnd);
                    if (a >= b) continue;
                    foreach (var r in line.Cover(a, b))
                        if (r is { Width: > 0, Height: > 0 }) links.Add(new PageLink(Turned(box, r), url, place?.Page ?? -1, place?.Line.Top ?? 0));
                }
            }

            void Drawing(DrawingObject d, StoryId story, Rect area)
            {
                if (area.IsEmpty || !d.Raw.Contains("hlinkClick", StringComparison.Ordinal) || d.Xml.Descendants().FirstOrDefault(e => e.Name == "a:hlinkClick") is not { } click || layout.Document.Get(story) is not { } s) return;
                if (package.RelById(s.Part, click["r:id"]) is not { } rel) return;
                if (!rel.Target.StartsWith('#')) links.Add(new PageLink(area, rel.Target));
                else if (Place(rel.Target[1..], page.Index) is { } to && layout.Find(to, near: page.Index) is { } at) links.Add(new PageLink(area, null, at.Page, at.Line.Top));
            }
        }

        private (string? Url, string? Bookmark) Target(StoryId story, InlineMark mark)
        {
            if (mark.Kind == MarkKind.LinkStart || mark.FieldType == "HYPERLINK")
            {
                if (layout.Document.Get(story) is null) return default;
                var (address, bookmark, _) = _document.TargetOf(story, mark);
                return string.IsNullOrEmpty(address) ? (null, bookmark) : (bookmark is null || address.Contains('#') ? address : address + "#" + bookmark, null);
            }
            if (mark.FieldType is not ("REF" or "PAGEREF" or "NOTEREF")) return default;
            var words = FieldCode.Words(mark.Value!);
            return words.Count > 1 && words.Contains("\\h") ? (null, words[1]) : default;
        }

        private DocPosition? Place(string bookmark, int near)
        {
            if (_bookmarks is null)
            {
                _bookmarks = new(StringComparer.OrdinalIgnoreCase);
                foreach (var b in _document.Bookmarks(hidden: true)) _bookmarks.TryAdd(b.Name, b.Start);
            }
            if (bookmark == "_top") return new DocPosition(StoryId.Body, BlockTreeStart(), 0);
            return _bookmarks.TryGetValue(bookmark, out var at) ? at : null;
        }

        private BlockPath BlockTreeStart() => layout.Document.Paragraphs(StoryId.Body).Select(p => p.Path).FirstOrDefault(BlockPath.Of(0));

        /// <summary>Where the notes are referred to in the text.</summary>
        private Dictionary<StoryId, DocPosition> References()
        {
            var found = new Dictionary<StoryId, DocPosition>();
            foreach (var (path, p) in layout.Document.Paragraphs(StoryId.Body))
                foreach (var o in p.Objects)
                    if (o.Object is NoteReference n) found.TryAdd(n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id), new DocPosition(StoryId.Body, path, o.Offset));
            return found;
        }

        /// <summary>A place in vertical text as it lies on the page.</summary>
        private static Rect Turned(ParagraphBox box, Rect r) => box.OnPage(r);
    }
}
