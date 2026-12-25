using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>
/// Sheets as pages for the printer or a PDF, divided the way Excel does it: print areas, repeated titles, breaks set by hand, scaling,
/// headers and footers. Pages are drawn when they are asked for; what is kept is only where they begin, so a sheet of many thousand
/// pages needs no more memory than a small one.
/// </summary>
public static class SheetPrinting
{
    /// <summary>
    /// The pages, in order. Reads sheets that are not loaded yet and measures their text, so call it on a background thread. The
    /// workbook must not be edited until the pages are written: show the progress in a way that keeps the user from typing.
    /// </summary>
    /// <param name="labels">Words of drawings that cannot be shown.</param>
    /// <returns>Empty when there is nothing to print.</returns>
    public static IReadOnlyList<PrintPage> Pages(Workbook book, SheetPrintOptions? options = null, DrawingLabels? labels = null)
    {
        options ??= new SheetPrintOptions();
        var drawings = options.Drawings ?? WorkbookView.MakeDrawings(book, labels);
        var sections = new List<Section>();
        var one = options.Sheet ?? book.Active;
        foreach (var sheet in options.What == PrintWhat.Workbook ? book.Sheets.Where(s => s.Visibility == SheetVisibility.Visible) : [one])
        {
            if (sheet.Kind == SheetKind.Other) continue;
            var source = options.Sources?.Invoke(sheet) ?? new PrintSource(sheet);
            var setup = options.Setups?.Invoke(sheet) ?? PrintSetup.Of(sheet);
            var plan = new PrintPlan(source, setup, options.What == PrintWhat.Selection ? options.Selection : null);
            foreach (var area in plan.Areas)
            {
                var before = sections.Count > 0 ? sections[^1] : null;
                var starts = area.FirstPage == 0;
                sections.Add(new Section(source.Content, area.Grid, new SheetPagePainter(source.Content, setup, area.Grid, drawings), before is null ? 0 : before.First + before.Count, area.PageCount,
                    starts && setup.Page.FirstPage is { } number ? number : before is null ? 1 : before.Number + before.Count, starts));
            }
        }
        return new PageList(book, sections, options);
    }

    /// <summary>What a PDF says about itself: the title and author the workbook names, nothing else.</summary>
    /// <param name="fallbackTitle">Used when the workbook has no title: the file's name.</param>
    public static PdfExportOptions Information(Workbook book, string? fallbackTitle = null)
    {
        var (title, author) = DocumentProperties.Read(book.Package);
        return new PdfExportOptions { Title = title ?? fallbackTitle, Author = author, Language = book.Culture.Name };
    }

    /// <summary>The pages of one range. <see cref="First"/>: its first page among all, <see cref="Number"/>: the number printed on it.</summary>
    private sealed record Section(SheetContent Content, PrintGrid Grid, SheetPagePainter Painter, int First, int Count, int Number, bool StartsSheet);

    private sealed class PageList(Workbook book, List<Section> sections, SheetPrintOptions options) : IReadOnlyList<PrintPage>
    {
        private readonly string _date = NumberFormats.Get(NumberFormats.BuiltIn(14, book.Culture)).Format(options.Now.ToOADate() - (book.Date1904 ? 1462 : 0), book.Culture, book.Date1904).Text;
        private readonly string _time = NumberFormats.Get("h:mm").Format(options.Now.ToOADate() - (book.Date1904 ? 1462 : 0), book.Culture, book.Date1904).Text;
        private readonly bool _several = sections.Select(s => s.Content.Sheet).Distinct().Skip(1).Any();

        public int Count { get; } = sections.Count == 0 ? 0 : sections[^1].First + sections[^1].Count;

        public PrintPage this[int index]
        {
            get
            {
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)index, (uint)Count, nameof(index));
                int low = 0, high = sections.Count - 1;
                while (low < high)
                {
                    var middle = (low + high + 1) / 2;
                    if (sections[middle].First <= index) low = middle;
                    else high = middle - 1;
                }
                var s = sections[low];
                int page = index - s.First, number = s.Number + page;
                var sheet = s.Content.Sheet;
                var facts = new HeaderFacts(number, Count, sheet.Name, options.FileName, options.Folder, _date, _time);
                const double point = 72.0 / PrintGrid.Dpi;
                return new PrintPage(s.Grid.PaperWidth * point, s.Grid.PaperHeight * point, Draw)
                {
                    Label = number.ToString(System.Globalization.CultureInfo.InvariantCulture), FindLinks = () => s.Content.IsChart ? [] : Links(s, page),
                    Bookmarks = _several && page == 0 && s.StartsSheet ? [new PageBookmark(1, sheet.Name, 0)] : [],
                };

                void Draw(DrawingContext dc)
                {
                    // rows and letters are measured for paper only while this is on; a PDF being written has it on already
                    using var scope = PrintScope.IsOn ? null : PrintScope.Enter(300);
                    s.Painter.Draw(dc, page, facts, page == 0 && s.StartsSheet);
                }
            }
        }

        public IEnumerator<PrintPage> GetEnumerator()
        {
            for (var i = 0; i < Count; i++) yield return this[i];
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        private List<PageLink> Links(Section s, int page)
        {
            var links = new List<PageLink>();
            foreach (var h in s.Content.Sheet.Hyperlinks)
            {
                var place = s.Painter.PlaceOf(page, h.Range);
                if (place.IsEmpty) continue;
                if (!string.IsNullOrEmpty(h.Target)) links.Add(new PageLink(place, h.Target.StartsWith('#') || string.IsNullOrEmpty(h.Location) || h.Target.Contains('#') ? h.Target : h.Target + "#" + h.Location));
                else if (!string.IsNullOrEmpty(h.Location) && Find(h.Location, s.Content.Sheet) is { } to) links.Add(new PageLink(place, null, to.Page, to.Top));
            }
            return links;
        }

        /// <summary>The page of a place in the workbook ("Sheet2!B5", a name).</summary>
        private (int Page, double Top)? Find(string location, Worksheet from)
        {
            for (var step = 0; step < 3; step++)
            {
                var mark = location.LastIndexOf('!');
                var cells = CellRange.Parse(location.AsSpan(mark + 1));
                if (cells is null)
                {
                    if (book.Name(location, from) is not { } name) return null;
                    location = name.Formula;
                    continue;
                }
                var sheet = mark < 0 ? from : book.Sheet(location[..mark].Trim('\'').Replace("''", "'"));
                foreach (var s in sections)
                    if (s.Content.Sheet == sheet && !s.Content.IsChart && s.Grid.PageOf(cells.Value.Top, cells.Value.Left) is >= 0 and var page)
                        return (s.First + page, s.Painter.PlaceOf(page, new CellRange(cells.Value.TopLeft)) is { IsEmpty: false } place ? place.Top : 0);
                return null;
            }
            return null;
        }
    }
}
