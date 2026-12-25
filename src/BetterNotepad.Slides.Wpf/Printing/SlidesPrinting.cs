using System.Collections;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>
/// A presentation as pages for the printer or a PDF: slides, handouts, notes or the outline, with links, bookmarks and text that can be
/// found. A page is drawn when it is asked for, so 150 slides cost nothing until then.
/// </summary>
public static class SlidesPrinting
{
    /// <param name="renderer">One of its own is best: it prints while the user works on.</param>
    /// <param name="slides">Places in the presentation (0-based) in the order they print; null = all that are not hidden.</param>
    /// <param name="forPdf">Whole slides may get pages of their own size (<see cref="SlidesPrintOptions.PdfInSlideSize"/>).</param>
    public static IReadOnlyList<PrintPage> Pages(Presentation presentation, OfficePackage package, ISlideRenderer renderer, ITextLayouter layouter, SlidesPrintOptions options, PrintLabels labels,
        IReadOnlyList<int>? slides = null, bool forPdf = false, DateTime? now = null, CancellationToken ct = default)
    {
        if (presentation.Slides.IsEmpty) return [];
        var source = new PrintSource(presentation, package, renderer, layouter, labels) { Now = now ?? DateTime.Now };
        slides ??= [.. Enumerable.Range(0, presentation.Slides.Length).Where(i => options.Hidden || !presentation.Slides[i].Hidden)];
        return Pages(source, options, slides, forPdf, ct);
    }

    internal static IReadOnlyList<PrintPage> Pages(PrintSource source, SlidesPrintOptions options, IReadOnlyList<int> slides, bool forPdf, CancellationToken ct) =>
        slides.Count == 0 ? [] : new PageList(source, new SheetBuilder(source, options, slides, OwnSize(options, forPdf), ct).Build());

    internal static bool OwnSize(SlidesPrintOptions options, bool forPdf) => forPdf && options is { Layout: PrintedLayout.Slides, PdfInSlideSize: true };

    /// <summary>What a PDF says about itself: title and author of the presentation and the language of its first text.</summary>
    /// <param name="fallbackTitle">Used when the presentation has no title: the file's name.</param>
    public static PdfExportOptions Information(Presentation presentation, OfficePackage package, string? fallbackTitle = null)
    {
        var (title, author) = DocumentProperties.Read(package);
        var language = presentation.Slides.Take(5).SelectMany(static s => s.AllShapes()).OfType<AutoShape>().SelectMany(static s => s.Text?.Paragraphs ?? []).SelectMany(static p => p.Spans).Select(static s => s.Props.Values.Language).FirstOrDefault(static l => l is not null);
        // slides are seen from afar and their pages are large: 150 dots per inch of a 13 inch slide fill a 2000 pixel screen
        return new PdfExportOptions { Title = title ?? fallbackTitle, Author = author, Language = language, PictureDpi = 150, RasterDpi = 150, PhotosAsJpeg = true, PhotoQuality = 80 };
    }

    private sealed class PageList : IReadOnlyList<PrintPage>
    {
        private readonly PrintSource _source;
        private readonly PrintPage[] _pages;
        private readonly Dictionary<int, (int Page, double Top)> _places = [];

        public PageList(PrintSource source, List<SlideSheet> sheets)
        {
            _source = source;
            _pages = new PrintPage[sheets.Count];
            for (var i = 0; i < sheets.Count; i++)
            {
                foreach (var s in sheets[i].Slides) _places.TryAdd(s.Index, (i, s.At.Y));
                foreach (var (index, top) in sheets[i].Words) _places.TryAdd(index, (i, top));
            }
            // sections become the first level, slides stand below them
            var sections = new Dictionary<int, string>();
            foreach (var section in source.Presentation.Sections)
                if (section.Slides.Select(id => IndexOf(id)).Where(_places.ContainsKey).DefaultIfEmpty(-1).Min() is >= 0 and var first) sections.TryAdd(first, section.Name);
            var level = sections.Count > 0 ? 2 : 1;
            for (var i = 0; i < sheets.Count; i++)
            {
                var sheet = sheets[i];
                var marks = new List<PageBookmark>();
                if (!sheet.Continues)
                    foreach (var (index, top) in sheet.Slides.Select(static s => (s.Index, s.At.Y)).Concat(sheet.Words))
                    {
                        if (sections.TryGetValue(index, out var name)) marks.Add(new PageBookmark(1, name, top));
                        marks.Add(new PageBookmark(level, source.TitleOf(index), top));
                    }
                _pages[i] = new PrintPage(sheet.Width, sheet.Height, sheet.Draw) { Bookmarks = marks, FindLinks = () => Links(sheet) };
            }
        }

        private int IndexOf(uint id)
        {
            for (var i = 0; i < _source.Presentation.Slides.Length; i++)
                if (_source.Presentation.Slides[i].Id == id) return i;
            return -1;
        }

        private List<PageLink> Links(SlideSheet sheet)
        {
            var links = new List<PageLink>();
            foreach (var placed in sheet.Slides)
            {
                var k = placed.At.Width / _source.SlideSize.Width;
                foreach (var l in SlideLinks.Of(_source.Scene(_source.Presentation.Slides[placed.Index], k), _source.Presentation, _source.Package, placed.Index))
                {
                    var area = new System.Windows.Rect(placed.At.X + l.Area.X * k, placed.At.Y + l.Area.Y * k, l.Area.Width * k, l.Area.Height * k);
                    if (l.Url is not null) links.Add(new PageLink(area, l.Url));
                    else if (_places.TryGetValue(l.Slide, out var to)) links.Add(new PageLink(area, null, to.Page, to.Top));
                }
            }
            return links;
        }

        public int Count => _pages.Length;
        public PrintPage this[int index] => _pages[index];
        public IEnumerator<PrintPage> GetEnumerator() => ((IEnumerable<PrintPage>)_pages).GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => _pages.GetEnumerator();
    }
}
