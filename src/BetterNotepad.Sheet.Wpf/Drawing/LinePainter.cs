using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>
/// Draws the lines around cells in every kind Excel has. Positions are the pixel where the next cell begins: a thin line is the last
/// pixel before it, thicker ones grow to both sides, as in Excel. Dashes keep their rhythm across cells.
/// </summary>
internal static class LinePainter
{
    /// <summary>Pixels before and behind the edge a line takes (the edge is the first pixel of the next cell).</summary>
    public static (int Before, int Behind) Reach(LineKind kind, int unit) => kind switch
    {
        LineKind.None => (0, 0),
        LineKind.Medium or LineKind.MediumDashed or LineKind.MediumDashDot or LineKind.MediumDashDotDot or LineKind.SlantDashDot => (2 * unit, 0),
        LineKind.Thick or LineKind.Double => (2 * unit, unit),
        _ => (unit, 0),
    };

    /// <summary>On, off, on, off… in units of a pixel at 100 %.</summary>
    private static double[]? Pattern(LineKind kind) => kind switch
    {
        LineKind.Hair => [1, 1], LineKind.Dotted => [2, 2], LineKind.Dashed => [3, 1], LineKind.DashDot => [9, 3, 3, 3], LineKind.DashDotDot => [9, 3, 3, 3, 3, 3],
        LineKind.MediumDashed => [9, 3], LineKind.MediumDashDot => [9, 3, 3, 3], LineKind.MediumDashDotDot => [9, 3, 3, 3, 3, 3], LineKind.SlantDashDot => [9, 3, 3, 3], _ => null,
    };

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<(LineKind, uint, int, int), Pen> Dashes = new();

    /// <param name="edge">First pixel behind the line's place: y for a horizontal line, x for a vertical one.</param>
    /// <param name="phase">Distance of <paramref name="from"/> from the start of the sheet, so dashes of neighbours fit together.</param>
    /// <param name="paper">As Excel prints: a hairline is thin and whole, dots are half as long as on the screen.</param>
    public static void Draw(DrawingContext dc, LineKind kind, Rgba color, bool horizontal, double edge, double from, double to, int unit, long phase, bool paper = false)
    {
        if (kind == LineKind.None || to <= from) return;
        var (before, behind) = Reach(kind, unit);
        if (kind == LineKind.SlantDashDot)
        {
            Slanted(dc, color, horizontal, edge, from, to, unit, phase);
            return;
        }
        if (paper && kind == LineKind.Hair)
        {
            var thin = Math.Max(1, unit / 4.0);
            Box(edge - unit / 2.0 - thin / 2, thin);
            return;
        }
        if (paper && kind == LineKind.Dotted)
        {
            var dots = new Pen(Ink.Brush(color), unit) { DashStyle = new DashStyle([0.5, 0.5], phase % unit / (double)unit), DashCap = PenLineCap.Flat };
            dots.Freeze();
            var middle = edge - unit / 2.0;
            dc.DrawLine(dots, horizontal ? new Point(from, middle) : new Point(middle, from), horizontal ? new Point(to, middle) : new Point(middle, to));
            return;
        }
        double thick = before + behind;
        if (kind == LineKind.Double)
        {
            Box(edge - before, unit);
            Box(edge, unit);
            return;
        }
        if (Pattern(kind) is not { } dashes)
        {
            Box(edge - before, thick);
            return;
        }
        var period = (int)dashes.Sum() * unit;
        var shift = (int)((phase % period + period) % period);
        var pen = Dashes.GetOrAdd((kind, color.Value, unit, shift), k =>
        {
            // dash lengths are given in line widths
            var w = Reach(k.Item1, k.Item3) is var (b, h) ? b + h : 1;
            var p = new Pen(Ink.Brush(new Rgba(k.Item2)), w) { DashStyle = new DashStyle(Pattern(k.Item1)!.Select(d => d * k.Item3 / w), (double)k.Item4 / w), DashCap = PenLineCap.Flat };
            p.Freeze();
            return p;
        });
        if (Dashes.Count > 2000) Dashes.Clear();
        var at = edge - before + thick / 2;
        if (horizontal) dc.DrawLine(pen, new Point(from, at), new Point(to, at));
        else dc.DrawLine(pen, new Point(at, from), new Point(at, to));

        void Box(double start, double size) => dc.DrawRectangle(Ink.Brush(color), null, horizontal ? new Rect(from, start, to - from, size) : new Rect(start, from, size, to - from));
    }

    /// <summary>Dash and dot with slanted ends: every piece leans to the right going up, by as much as the line is thick.</summary>
    private static void Slanted(DrawingContext dc, Rgba color, bool horizontal, double edge, double from, double to, int unit, long phase)
    {
        double thick = 2 * unit, period = 18 * unit;
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            for (var start = from - (phase % period + period) % period - period; start < to; start += period)
                foreach (var (off, length) in new[] { (0, 9), (12, 3) })
                {
                    double a = start + off * unit, b = a + length * unit;
                    if (b + thick <= from || a >= to) continue;
                    c.BeginFigure(P(a, 0), true, true);
                    c.PolyLineTo([P(b, 0), P(b + thick, thick), P(a + thick, thick)], false, false);
                }
        }
        g.Freeze();
        var clip = new RectangleGeometry(horizontal ? new Rect(from, edge - thick, to - from, thick) : new Rect(edge - thick, from, thick, to - from));
        clip.Freeze();
        dc.PushClip(clip);
        dc.DrawGeometry(Ink.Brush(color), null, g);
        dc.Pop();

        // along the line, and across it from its lower (or right) side
        Point P(double along, double across) => horizontal ? new Point(along, edge - across) : new Point(edge - across, along);
    }

    /// <summary>The line across a cell from corner to corner.</summary>
    public static void Diagonal(DrawingContext dc, LineKind kind, Rgba color, Point a, Point b, int unit)
    {
        var (before, behind) = Reach(kind, unit);
        double w = kind == LineKind.Double ? unit : before + behind;
        if (w <= 0) return;
        var pen = new Pen(Ink.Brush(color), w);
        if (Pattern(kind) is { } dashes) pen.DashStyle = new DashStyle(dashes.Select(d => d * unit / w), 0);
        pen.Freeze();
        if (kind == LineKind.Double)
        {
            var d = b - a;
            d.Normalize();
            var n = new Vector(-d.Y, d.X) * 1.5 * unit;
            dc.DrawLine(pen, a + n, b + n);
            dc.DrawLine(pen, a - n, b - n);
        }
        else dc.DrawLine(pen, a, b);
    }
}
