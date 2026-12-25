using System.Windows;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>A dashed line that is shown while edges or middles lie on it; points of the slide.</summary>
internal readonly record struct GuideLine(bool Vertical, double At, double From, double To);

/// <summary>A double arrow: this distance (or size) is the same as another one that is marked too.</summary>
internal readonly record struct GapMark(bool Horizontal, double From, double To, double Across);

/// <summary>Where something that is dragged sticks to, and what to show for it.</summary>
internal sealed record Snap(Vector By, IReadOnlyList<GuideLine> Lines, IReadOnlyList<GapMark> Gaps)
{
    public static readonly Snap None = new(default, [], []);
}

/// <summary>
/// What a moved or resized box sticks to: edges and middles of the slide and of other shapes, the user's guides, equal distances
/// between neighbors, equal sizes, else the grid. Works on plain rectangles in points of the slide.
/// </summary>
/// <param name="page">The slide.</param>
/// <param name="others">The other shapes.</param>
internal sealed class SmartGuides(Size page, IReadOnlyList<Rect> others)
{
    /// <summary>Lines that lie this close to each other are the same (rounding to whole EMU).</summary>
    private const double Same = 0.05;

    private readonly record struct Line(double At, double From, double To);

    /// <summary>Lines the user put on the slide: true = upright.</summary>
    public IReadOnlyList<(bool Vertical, double At)> Guides { get; init; } = [];

    /// <summary>Distance of the grid lines in points; 0 = no grid.</summary>
    public double Grid { get; init; }

    /// <summary>Other shapes and the slide count; without it only guides and grid do.</summary>
    public bool Smart { get; init; } = true;

    /// <summary>Moves a box the little way to the closest thing.</summary>
    /// <param name="reach">How far that may be, points.</param>
    /// <param name="across">It can move to the sides; with Shift only one direction is left.</param>
    public Snap Move(Rect r, double reach, bool across = true, bool down = true)
    {
        var x = across ? Closest(Lines(true), Gaps(r, true), [r.Left, r.Left + r.Width / 2, r.Right], r.Left, reach) : 0;
        var y = down ? Closest(Lines(false), Gaps(r, false), [r.Top, r.Top + r.Height / 2, r.Bottom], r.Top, reach) : 0;
        var now = r;
        now.Offset(x, y);
        return new Snap(new Vector(x, y), [.. across ? Touched(now, true) : [], .. down ? Touched(now, false) : []], [.. across ? Equal(now, true) : [], .. down ? Equal(now, false) : []]);
    }

    /// <summary>One moving side of a box that is resized: how far it still goes. <paramref name="side"/>: −1, 0 or 1 in each direction.</summary>
    public Snap Resize(Rect r, int sideX, int sideY, double reach)
    {
        double x = 0, y = 0;
        List<GapMark> sizes = [];
        if (sideX != 0)
        {
            var edge = sideX > 0 ? r.Right : r.Left;
            x = Closest(Lines(true), Sizes(r, sideX, true), [edge], edge, reach);
        }
        if (sideY != 0)
        {
            var edge = sideY > 0 ? r.Bottom : r.Top;
            y = Closest(Lines(false), Sizes(r, sideY, false), [edge], edge, reach);
        }
        double l = r.Left + (sideX < 0 ? x : 0), t = r.Top + (sideY < 0 ? y : 0), right = r.Right + (sideX > 0 ? x : 0), b = r.Bottom + (sideY > 0 ? y : 0);
        if (right < l || b < t) return Snap.None;
        var now = new Rect(new Point(l, t), new Point(right, b));
        List<GuideLine> lines = [];
        if (sideX != 0) lines.AddRange(Touched(now, true, sideX > 0 ? now.Right : now.Left));
        if (sideY != 0) lines.AddRange(Touched(now, false, sideY > 0 ? now.Bottom : now.Top));
        if (Smart && sideX != 0 && others.FirstOrDefault(o => Math.Abs(o.Width - now.Width) < Same) is { Width: > 0 } w) sizes.AddRange([new GapMark(true, w.Left, w.Right, w.Bottom), new GapMark(true, now.Left, now.Right, now.Bottom)]);
        if (Smart && sideY != 0 && others.FirstOrDefault(o => Math.Abs(o.Height - now.Height) < Same) is { Height: > 0 } h) sizes.AddRange([new GapMark(false, h.Top, h.Bottom, h.Right), new GapMark(false, now.Top, now.Bottom, now.Right)]);
        return new Snap(new Vector(x, y), lines, sizes);
    }

    /// <summary>A single point: the corner of a shape that is being drawn, the end of a line.</summary>
    public Snap Point(Point p, double reach)
    {
        var r = new Rect(p, new Size(0, 0));
        double x = Closest(Lines(true), [], [p.X], p.X, reach), y = Closest(Lines(false), [], [p.Y], p.Y, reach);
        r.Offset(x, y);
        return new Snap(new Vector(x, y), [.. Touched(r, true), .. Touched(r, false)], []);
    }

    // ───────────── what there is ─────────────

    private IEnumerable<Line> Lines(bool vertical)
    {
        var (size, length) = vertical ? (page.Width, page.Height) : (page.Height, page.Width);
        foreach (var (v, at) in Guides)
            if (v == vertical) yield return new Line(at, 0, length);
        if (!Smart) yield break;
        yield return new Line(size / 2, 0, length);
        yield return new Line(0, 0, length);
        yield return new Line(size, 0, length);
        foreach (var o in others)
        {
            var (from, to) = vertical ? (o.Top, o.Bottom) : (o.Left, o.Right);
            foreach (var at in vertical ? [o.Left, o.Left + o.Width / 2, o.Right] : new[] { o.Top, o.Top + o.Height / 2, o.Bottom }) yield return new Line(at, from, to);
        }
    }

    private static double From(Rect r, bool horizontal) => horizontal ? r.Left : r.Top;

    private static double To(Rect r, bool horizontal) => horizontal ? r.Right : r.Bottom;

    /// <summary>The shapes in one row (or column) with the box, in order.</summary>
    private List<Rect> Row(Rect r, bool horizontal) => !Smart ? [] : [.. others.Where(o => horizontal ? o.Top < r.Bottom && o.Bottom > r.Top : o.Left < r.Right && o.Right > r.Left).OrderBy(o => From(o, horizontal))];

    /// <summary>Distances between neighbors of a row, with the slide's edges as the outermost ones.</summary>
    private static IEnumerable<(double From, double To)> Free(List<Rect> row, bool horizontal)
    {
        for (var i = 1; i < row.Count; i++)
            if (From(row[i], horizontal) - To(row[i - 1], horizontal) is var gap && gap > Same) yield return (To(row[i - 1], horizontal), From(row[i], horizontal));
    }

    /// <summary>Places of the box's near edge at which its distances to the neighbors are equal, or equal to one that is there already.</summary>
    private List<double> Gaps(Rect r, bool horizontal)
    {
        var row = Row(r, horizontal);
        var places = new List<double>();
        if (row.Count == 0) return places;
        double size = To(r, horizontal) - From(r, horizontal), middle = From(r, horizontal) + size / 2;
        Rect? before = null, after = null;
        foreach (var o in row)
            if (To(o, horizontal) - (To(o, horizontal) - From(o, horizontal)) / 2 <= middle) before = o;
            else after ??= o;
        if (before is { } a && after is { } b && From(b, horizontal) - To(a, horizontal) >= size) places.Add((To(a, horizontal) + From(b, horizontal) - size) / 2);
        foreach (var (from, to) in Free(row, horizontal))
        {
            if (before is { } p) places.Add(To(p, horizontal) + (to - from));
            if (after is { } n) places.Add(From(n, horizontal) - (to - from) - size);
        }
        return places;
    }

    /// <summary>Places of the moving side at which the box is as wide (or high) as another one.</summary>
    private List<double> Sizes(Rect r, int side, bool horizontal) => !Smart ? [] :
        [.. others.Select(o => To(o, horizontal) - From(o, horizontal)).Where(static s => s > 1).Distinct().Select(s => side > 0 ? From(r, horizontal) + s : To(r, horizontal) - s)];

    // ───────────── choosing ─────────────

    private double Closest(IEnumerable<Line> lines, List<double> places, ReadOnlySpan<double> edges, double first, double reach)
    {
        double best = 0, away = reach;
        foreach (var l in lines)
            foreach (var e in edges) Try(l.At - e);
        // a line wins over a distance that is as close
        foreach (var p in places)
            if (Math.Abs(p - first) < away - Same) Try(p - first);
        if (away < reach || Grid <= 0) return best;
        return Math.Round(first / Grid) * Grid - first;

        void Try(double by)
        {
            if (Math.Abs(by) >= away) return;
            away = Math.Abs(by);
            best = by;
        }
    }

    /// <summary>The lines the box lies on now, long enough to reach from it to what it lines up with.</summary>
    private List<GuideLine> Touched(Rect r, bool vertical, double? only = null)
    {
        var found = new Dictionary<long, GuideLine>();
        var (from, to) = vertical ? (r.Top, r.Bottom) : (r.Left, r.Right);
        double[] edges = only is { } one ? [one] : vertical ? [r.Left, r.Left + r.Width / 2, r.Right] : [r.Top, r.Top + r.Height / 2, r.Bottom];
        foreach (var l in Lines(vertical))
            foreach (var e in edges)
            {
                if (Math.Abs(l.At - e) >= Same) continue;
                var key = (long)Math.Round(l.At / Same / 2);
                var g = new GuideLine(vertical, l.At, Math.Min(l.From, from), Math.Max(l.To, to));
                found[key] = found.TryGetValue(key, out var known) ? g with { From = Math.Min(g.From, known.From), To = Math.Max(g.To, known.To) } : g;
            }
        return [.. found.Values];
    }

    /// <summary>The distances that are equal now that the box is where it is.</summary>
    private List<GapMark> Equal(Rect r, bool horizontal)
    {
        var row = Row(r, horizontal);
        if (row.Count < 2) return [];
        double from = From(r, horizontal), to = To(r, horizontal);
        double? left = row.Where(o => To(o, horizontal) <= from + Same).Select(o => (double?)To(o, horizontal)).Max(), right = row.Where(o => From(o, horizontal) >= to - Same).Select(o => (double?)From(o, horizontal)).Min();
        var free = Free(row, horizontal).Where(f => f.To <= from + Same || f.From >= to - Same).ToList();
        double? before = from - left, after = right - to;
        var marks = new List<GapMark>();
        var across = horizontal ? r.Top + r.Height / 2 : r.Left + r.Width / 2;
        foreach (var gap in new[] { before, after })
        {
            if (gap is not { } g || g <= Same) continue;
            var same = free.Where(f => Math.Abs(f.To - f.From - g) < Same).ToList();
            var both = before is { } b && after is { } a && Math.Abs(a - b) < Same;
            if (same.Count == 0 && !both) continue;
            foreach (var f in same) Add(f.From, f.To);
            if (before is { } x && Math.Abs(x - g) < Same) Add(left!.Value, from);
            if (after is { } y && Math.Abs(y - g) < Same) Add(to, right!.Value);
        }
        return marks;

        void Add(double a, double b)
        {
            var m = new GapMark(horizontal, a, b, across);
            if (!marks.Contains(m)) marks.Add(m);
        }
    }
}
