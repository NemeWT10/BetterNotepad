using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>Two pages side by side on one sheet of paper, for the preview, the printer and the PDF alike.</summary>
public static class PagesPerSheet
{
    private const double Gap = 14;

    /// <summary>Sheets of the first page's size, turned.</summary>
    public static IReadOnlyList<PrintPage> Two(IReadOnlyList<PrintPage> pages) => new Pairs(pages);

    private sealed class Pairs(IReadOnlyList<PrintPage> pages) : IReadOnlyList<PrintPage>
    {
        public int Count => (pages.Count + 1) / 2;

        public PrintPage this[int index]
        {
            get
            {
                var first = pages[2 * index];
                double width = Math.Max(first.Width, first.Height), height = Math.Min(first.Width, first.Height);
                var places = new List<(PrintPage Page, Matrix At)> { (first, Place(first, 0)) };
                if (2 * index + 1 < pages.Count && pages[2 * index + 1] is var second) places.Add((second, Place(second, 1)));
                return new PrintPage(width, height, Draw)
                {
                    // places in the document move with their pages; every page of the document shrinks alike
                    FindLinks = () => [.. places.SelectMany(p => p.Page.Links.Select(l => l with { Area = Rect.Transform(l.Area, p.At), TargetPage = l.TargetPage < 0 ? -1 : l.TargetPage / 2, TargetTop = l.TargetPage < 0 ? 0 : p.At.Transform(new Point(0, l.TargetTop)).Y }))],
                    Bookmarks = [.. places.SelectMany(p => p.Page.Bookmarks.Select(m => m with { Top = p.At.Transform(new Point(0, m.Top)).Y }))],
                };

                void Draw(DrawingContext dc)
                {
                    foreach (var (page, at) in places)
                    {
                        dc.PushTransform(new MatrixTransform(at));
                        dc.PushClip(new RectangleGeometry(new Rect(0, 0, page.Width, page.Height)));
                        page.Draw(dc);
                        dc.Pop();
                        dc.Pop();
                    }
                }

                Matrix Place(PrintPage p, int half)
                {
                    var k = Math.Min((width / 2 - Gap) / p.Width, (height - Gap) / p.Height);
                    return new Matrix(k, 0, 0, k, half * width / 2 + (width / 2 - p.Width * k) / 2, (height - p.Height * k) / 2);
                }
            }
        }

        public IEnumerator<PrintPage> GetEnumerator()
        {
            for (var i = 0; i < Count; i++) yield return this[i];
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
