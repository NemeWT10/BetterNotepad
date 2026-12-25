using System.Windows;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Pages;

/// <summary>Where the pages lie on the desk: one below the other, or several side by side. In screen units at the current zoom.</summary>
internal sealed class PageStack
{
    public const double Gap = 14, Edge = 22;

    private readonly List<Rect> _pages = [];
    /// <summary>First page of every row.</summary>
    private readonly List<int> _rows = [];

    public double Width { get; private set; }
    public double Height { get; private set; }
    public double Zoom { get; private set; } = 1;
    /// <summary>Screen units per point.</summary>
    public double Scale => Zoom * 96 / 72;
    public int Count => _pages.Count;
    /// <summary>Most pages in a row.</summary>
    public int PerRow { get; private set; } = 1;

    public Rect this[int page] => _pages[page];

    /// <param name="side">Free room to the right of every page (comments).</param>
    /// <param name="many">Put as many pages side by side as fit.</param>
    public void Build(IReadOnlyList<PageLayout> pages, double zoom, double room, double side, bool many, double dpi)
    {
        Zoom = zoom;
        _pages.Clear();
        _rows.Clear();
        double edge = Edge, y = edge, width = 0, k = Scale;
        PerRow = 1;
        for (var i = 0; i < pages.Count;)
        {
            var n = 1;
            var w = pages[i].Width * k;
            if (many)
                while (i + n < pages.Count && w + Gap + pages[i + n].Width * k + 2 * edge <= room)
                {
                    w += Gap + pages[i + n].Width * k;
                    n++;
                }
            _rows.Add(i);
            double x = Math.Max(edge, (room - w - side) / 2), high = 0;
            // rows that are not full start where the full ones do
            if (many && n < PerRow) x = _pages[0].X;
            PerRow = Math.Max(PerRow, n);
            for (var j = i; j < i + n; j++)
            {
                double pw = Snap(pages[j].Width * k), ph = Snap(pages[j].Height * k);
                _pages.Add(new Rect(Snap(x), Snap(y), pw, ph));
                x += pw + Gap;
                high = Math.Max(high, ph);
            }
            width = Math.Max(width, w + side + 2 * edge);
            y += high + Gap;
            i += n;
        }
        Width = width;
        Height = y - Gap + edge;

        double Snap(double v) => Math.Round(v * dpi) / dpi;
    }

    /// <summary>First and last page that show between two heights; (0, -1) = none.</summary>
    public (int First, int Last) Between(double top, double bottom)
    {
        if (_pages.Count == 0) return (0, -1);
        int r0 = RowAt(top), r1 = RowAt(bottom);
        return (_rows[r0], r1 + 1 < _rows.Count ? _rows[r1 + 1] - 1 : _pages.Count - 1);
    }

    /// <summary>The last row that begins above a height.</summary>
    private int RowAt(double y)
    {
        int lo = 0, hi = _rows.Count - 1;
        while (lo < hi)
        {
            var mid = (lo + hi + 1) / 2;
            if (_pages[_rows[mid]].Top <= y) lo = mid;
            else hi = mid - 1;
        }
        return lo;
    }

    /// <summary>The page at or closest to a place on the desk.</summary>
    public int Closest(Point p)
    {
        if (_pages.Count == 0) return -1;
        var r = RowAt(p.Y);
        // in the gap below a row the closer page counts
        if (r + 1 < _rows.Count && p.Y > _pages[_rows[r]].Bottom && _pages[_rows[r + 1]].Top - p.Y < p.Y - _pages[_rows[r]].Bottom) r++;
        int first = _rows[r], last = r + 1 < _rows.Count ? _rows[r + 1] - 1 : _pages.Count - 1, best = first;
        var away = double.MaxValue;
        for (var i = first; i <= last; i++)
        {
            var d = p.X < _pages[i].Left ? _pages[i].Left - p.X : Math.Max(0, p.X - _pages[i].Right);
            if (d < away) (best, away) = (i, d);
        }
        return best;
    }
}
