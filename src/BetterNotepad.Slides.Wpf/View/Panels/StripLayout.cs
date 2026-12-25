using System.Windows;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>An entry of a list of slides.</summary>
internal abstract record StripItem;

/// <summary>The heading of a section.</summary>
/// <param name="First">The place of its first slide.</param>
internal sealed record SectionItem(string Id, string Name, int First, int Count, bool Collapsed) : StripItem;

/// <summary>A slide, or in the master view a master or layout.</summary>
/// <param name="Index">Its place among the pages of the list.</param>
/// <param name="Number">The number at its side, null = none.</param>
/// <param name="Child">A layout below its master.</param>
internal sealed record PageItem(int Index, SlidePage Page, int? Number, bool Child) : StripItem;

/// <summary>An entry with its place: the whole field that reacts to the pointer, and the picture in it.</summary>
internal readonly record struct StripPlace(StripItem Item, Rect Box, Rect Picture);

/// <summary>Where the pictures of a list of slides stand: below each other in the panel, in rows in the sorter. No UI, so it can be tested.</summary>
internal sealed class StripLayout
{
    public const double NumberWidth = 30, Gap = 9, HeadingHeight = 28, Edge = 12;

    private readonly List<StripPlace> _places = [];
    private readonly Dictionary<string, int> _byPart = new(StringComparer.Ordinal);

    private StripLayout(bool rows, double width) => (IsRows, Width) = (rows, width);

    public bool IsRows { get; }
    public double Width { get; }
    public double Height { get; private set; }
    public IReadOnlyList<StripPlace> Places => _places;

    /// <summary>The entries of a presentation: headings of sections with their slides, those of closed ones left out.</summary>
    public static List<StripItem> ItemsOf(Presentation p, IReadOnlySet<string> collapsed)
    {
        var items = new List<StripItem>();
        if (p.Sections.IsEmpty)
        {
            for (var i = 0; i < p.Slides.Length; i++) items.Add(new PageItem(i, p.Slides[i], p.NumberOf(i), false));
            return items;
        }
        var at = 0;
        for (var s = 0; s < p.Sections.Length; s++)
        {
            var section = p.Sections[s];
            // slides follow each other as in the presentation; the section says how many are its own
            var ids = section.Slides.ToHashSet();
            var from = at;
            while (at < p.Slides.Length && ids.Contains(p.Slides[at].Id)) at++;
            // what no section names belongs to the last one
            if (s == p.Sections.Length - 1) at = p.Slides.Length;
            var closed = collapsed.Contains(section.Id);
            items.Add(new SectionItem(section.Id, section.Name, from, at - from, closed));
            if (closed) continue;
            for (var i = from; i < at; i++) items.Add(new PageItem(i, p.Slides[i], p.NumberOf(i), false));
        }
        return items;
    }

    /// <summary>Masters, each with its layouts below.</summary>
    public static List<StripItem> MastersOf(Presentation p)
    {
        var items = new List<StripItem>();
        for (var m = 0; m < p.Masters.Length; m++)
        {
            items.Add(new PageItem(items.Count, p.Masters[m], m + 1, false));
            foreach (var l in p.Masters[m].Layouts) items.Add(new PageItem(items.Count, l, null, true));
        }
        return items;
    }

    /// <param name="ratio">Height of a slide for a width of 1.</param>
    /// <param name="picture">Width of a picture in the sorter; 0 = one below the other, as wide as there is room.</param>
    public static StripLayout Make(IReadOnlyList<StripItem> items, double width, double ratio, double picture = 0)
    {
        var l = new StripLayout(picture > 0, width);
        if (picture > 0) l.Rows(items, ratio, picture);
        else l.Column(items, ratio);
        return l;
    }

    private void Column(IReadOnlyList<StripItem> items, double ratio)
    {
        var y = Gap;
        foreach (var item in items)
        {
            if (item is SectionItem)
            {
                Add(new StripPlace(item, new Rect(0, y, Width, HeadingHeight), Rect.Empty));
                y += HeadingHeight + 4;
                continue;
            }
            var indent = item is PageItem { Child: true } ? 16.0 : 0;
            double w = Math.Max(24, Math.Round(Width - NumberWidth - Edge - indent)), h = Math.Round(w * ratio);
            Add(new StripPlace(item, new Rect(0, y - Gap / 2, Width, h + Gap), new Rect(NumberWidth + indent, y, w, h)));
            y += h + Gap;
        }
        Height = y + 4;
    }

    private void Rows(IReadOnlyList<StripItem> items, double ratio, double picture)
    {
        const double between = 22, below = 24;
        picture = Math.Max(24, Math.Round(Math.Min(picture, Width - 2 * between)));
        double h = Math.Round(picture * ratio), y = between;
        var columns = Math.Max(1, (int)((Width - between) / (picture + between)));
        // the free room is shared between the columns
        var step = Math.Floor((Width - between - (picture + between) * columns) / columns) + picture + between;
        var column = 0;
        foreach (var item in items)
        {
            if (item is SectionItem)
            {
                if (column > 0) y += h + below + between;
                column = 0;
                Add(new StripPlace(item, new Rect(0, y - between / 2, Width, HeadingHeight), Rect.Empty));
                y += HeadingHeight + between / 2;
                continue;
            }
            if (column == columns)
            {
                column = 0;
                y += h + below + between;
            }
            var x = between + Math.Round((step - picture - between) / 2) + column * step;
            Add(new StripPlace(item, new Rect(x - between / 2, y - between / 2, picture + between, h + below + between), new Rect(x, y, picture, h)));
            column++;
        }
        Height = y + (column > 0 ? h + below + between : 0);
    }

    private void Add(StripPlace p)
    {
        if (p.Item is PageItem page) _byPart[page.Page.Part] = _places.Count;
        _places.Add(p);
    }

    public StripPlace? Find(string part) => _byPart.TryGetValue(part, out var i) ? _places[i] : null;

    /// <summary>The entry at a place of the list.</summary>
    public StripPlace? At(Point p)
    {
        foreach (var x in _places)
            if (x.Box.Contains(p)) return x;
        return null;
    }

    /// <summary>The entries between two heights.</summary>
    public IEnumerable<StripPlace> Between(double top, double bottom) => _places.Where(p => p.Box.Bottom >= top && p.Box.Top <= bottom);

    /// <summary>The line in front of or behind an entry.</summary>
    private Rect LineAt(StripPlace x, bool behind) => IsRows ? new Rect((behind ? x.Box.Right : x.Box.Left) - 1, x.Picture.Top, 2, x.Picture.Height) : new Rect(x.Picture.Left, (behind ? x.Box.Bottom : x.Box.Top) - 1, x.Picture.Width, 2);

    /// <summary>The line in front of a page, behind the last one for the place at the end.</summary>
    public Rect? LineBefore(int index)
    {
        StripPlace? before = null;
        foreach (var x in _places)
            if (x.Item is PageItem p)
            {
                if (p.Index == index) return LineAt(x, false);
                if (p.Index == index - 1) before = x;
            }
        return before is { } b ? LineAt(b, true) : null;
    }

    /// <summary>In front of which page something dropped here would come, and the line that shows it.</summary>
    public (int Index, Rect Line)? DropAt(Point p)
    {
        StripPlace? last = null;
        var best = double.MaxValue;
        (int, Rect)? found = null;
        foreach (var x in _places)
        {
            if (x.Item is SectionItem { Collapsed: true } closed)
            {
                // on the heading of a closed section: at its end
                if (x.Box.Contains(p)) return (closed.First + closed.Count, new Rect(NumberWidth, x.Box.Bottom, Math.Max(0, Width - NumberWidth - Edge), 2));
                continue;
            }
            if (x.Item is not PageItem page) continue;
            last = x;
            if (IsRows && (p.Y < x.Box.Top || p.Y > x.Box.Bottom)) continue;
            Try(Math.Abs(IsRows ? p.X - x.Box.Left : p.Y - x.Box.Top), page.Index, LineAt(x, false));
            Try(Math.Abs(IsRows ? p.X - x.Box.Right : p.Y - x.Box.Bottom), page.Index + 1, LineAt(x, true));
        }
        return found ?? (last is { Item: PageItem end } e ? (end.Index + 1, LineAt(e, true)) : null);

        void Try(double away, int index, Rect line)
        {
            if (away >= best) return;
            best = away;
            found = (index, line);
        }
    }

    /// <summary>The page an arrow key leads to from another one; null = there is none.</summary>
    public string? Next(string from, int dx, int dy)
    {
        if (!_byPart.TryGetValue(from, out var i)) return _places.Select(static p => (p.Item as PageItem)?.Page.Part).FirstOrDefault(static p => p is not null);
        if (dx != 0 || !IsRows)
        {
            var step = dx != 0 ? dx : dy;
            for (i += step; i >= 0 && i < _places.Count; i += step)
                if (_places[i].Item is PageItem p) return p.Page.Part;
            return null;
        }
        // in rows: the closest one in the row above or below
        var here = _places[i].Picture;
        return _places.Where(p => p.Item is PageItem && (dy > 0 ? p.Picture.Top > here.Bottom : p.Picture.Bottom < here.Top))
            .OrderBy(p => Math.Abs(p.Picture.Top - here.Top)).ThenBy(p => Math.Abs(p.Picture.Left - here.Left)).Select(static p => ((PageItem)p.Item).Page.Part).FirstOrDefault();
    }
}
