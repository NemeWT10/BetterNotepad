using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>A guide line that is shown while something sticks to it; points of the page.</summary>
internal readonly record struct Guide(bool Vertical, double At, double From, double To);

/// <summary>
/// What a dragged or resized object sticks to on a page: margins, columns, the middle of the page, edges and sizes of the other
/// pictures. Two pictures dropped side by side line up by themselves.
/// </summary>
internal sealed class Snapper
{
    private readonly record struct Line(double At, double From, double To);

    private readonly List<Line> _x = [], _y = [];
    private readonly List<(double Width, double Height, Rect At)> _sizes = [];

    public Snapper(PageLayout page, Rect column, Func<Rect, bool> isSelf)
    {
        Column = column;
        var body = page.Body;
        foreach (var x in new[] { body.Left, body.Right, page.Width / 2, column.Left, column.Right, column.Left + column.Width / 2 }) _x.Add(new Line(x, 0, page.Height));
        foreach (var y in new[] { body.Top, body.Bottom, page.Height / 2 }) _y.Add(new Line(y, 0, page.Width));
        foreach (var r in page.Floats.Select(f => f.Bounds).Concat(page.Lines.Where(l => l.Paragraph.Paragraph.Objects.Length > 0).SelectMany(l => l.Objects()).Where(o => o.Object is Model.DrawingObject).Select(o => o.Bounds)))
        {
            if (isSelf(r) || r.Width < 4 || r.Height < 4) continue;
            foreach (var x in new[] { r.Left, r.Right, r.Left + r.Width / 2 }) _x.Add(new Line(x, r.Top, r.Bottom));
            foreach (var y in new[] { r.Top, r.Bottom, r.Top + r.Height / 2 }) _y.Add(new Line(y, r.Left, r.Right));
            _sizes.Add((r.Width, r.Height, r));
        }
    }

    public Rect Column { get; }

    /// <summary>Moves a rectangle the little way to the closest lines; <paramref name="reach"/> = how far that may be, in points.</summary>
    public Rect Move(Rect r, double reach, List<Guide> guides)
    {
        var (dx, vx) = Closest(_x, [r.Left, r.Left + r.Width / 2, r.Right], reach);
        var (dy, vy) = Closest(_y, [r.Top, r.Top + r.Height / 2, r.Bottom], reach);
        r.Offset(dx, dy);
        if (vx is { } a) guides.Add(new Guide(true, a.At, Math.Min(a.From, r.Top), Math.Max(a.To, r.Bottom)));
        if (vy is { } b) guides.Add(new Guide(false, b.At, Math.Min(b.From, r.Left), Math.Max(b.To, r.Right)));
        return r;
    }

    private static (double By, Line? At) Closest(List<Line> lines, ReadOnlySpan<double> edges, double reach)
    {
        double best = 0, away = reach;
        Line? found = null;
        foreach (var l in lines)
            foreach (var e in edges)
                if (Math.Abs(l.At - e) < away)
                {
                    away = Math.Abs(l.At - e);
                    best = l.At - e;
                    found = l;
                }
        return (best, found);
    }

    /// <summary>A width that equals the text column or another picture; the height goes along when the proportions are kept.</summary>
    public (double Width, Guide[] Guides)? Width(double left, double width, double top, double height, double reach)
    {
        if (Math.Abs(width - Column.Width) < reach) return (Column.Width, []);
        foreach (var s in _sizes)
            if (Math.Abs(s.Width - width) < reach) return (s.Width, [new Guide(false, s.At.Bottom + 4, s.At.Left, s.At.Right), new Guide(false, top + height + 4, left, left + s.Width)]);
        return null;
    }

    public (double Height, Guide[] Guides)? Height(double left, double width, double top, double height, double reach)
    {
        foreach (var s in _sizes)
            if (Math.Abs(s.Height - height) < reach) return (s.Height, [new Guide(true, s.At.Right + 4, s.At.Top, s.At.Bottom), new Guide(true, left + width + 4, top, top + s.Height)]);
        return null;
    }

    public static void Draw(DrawingContext dc, IEnumerable<Guide> guides, Func<Point, Point> toSurface, Skin skin)
    {
        var pen = new Pen(skin.Accent, 1) { DashStyle = new DashStyle([4, 3], 0) };
        pen.Freeze();
        foreach (var g in guides)
        {
            Point a = toSurface(g.Vertical ? new Point(g.At, g.From) : new Point(g.From, g.At)), b = toSurface(g.Vertical ? new Point(g.At, g.To) : new Point(g.To, g.At));
            a = new Point(Math.Round(a.X) + 0.5, Math.Round(a.Y) + 0.5);
            b = new Point(g.Vertical ? a.X : Math.Round(b.X) + 0.5, g.Vertical ? Math.Round(b.Y) + 0.5 : a.Y);
            dc.DrawLine(pen, a, b);
        }
    }
}
