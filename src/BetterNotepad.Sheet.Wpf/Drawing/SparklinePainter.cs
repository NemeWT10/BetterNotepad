using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Draws the tiny charts inside cells: lines, columns, win / loss.</summary>
internal static class SparklinePainter
{
    /// <param name="values">The numbers of its source; null = an empty cell.</param>
    public static void Draw(DrawingContext dc, SparklineGroup g, double?[] values, Rect cell, Palette palette, SheetInk ink, double scale, double? groupMin = null, double? groupMax = null)
    {
        var box = new Rect(cell.X + 3 * scale, cell.Y + 3 * scale, Math.Max(0, cell.Width - 6 * scale), Math.Max(0, cell.Height - 6 * scale));
        if (box.Width < 2 || box.Height < 2 || values.Length == 0) return;
        if (g.RightToLeft) Array.Reverse(values = (double?[])values.Clone());
        if (g.EmptyCells == "zero") values = values.Select(v => v ?? 0).Cast<double?>().ToArray();
        var known = values.Where(v => v is not null).Select(v => v!.Value).ToArray();
        if (known.Length == 0) return;
        Brush B(SheetColor c, uint fallback) => Ink.Brush(ink.Map(palette.Resolve(c) ?? new Rgba(fallback)));
        double min = g.MinAxis == "custom" ? g.ManualMin ?? known.Min() : groupMin ?? known.Min(), max = g.MaxAxis == "custom" ? g.ManualMax ?? known.Max() : groupMax ?? known.Max();
        double lowest = known.Min(), highest = known.Max();
        var line = B(g.Color, 0xFF376092);
        var axisBrush = B(g.AxisColor, 0xFF000000);

        SheetColor? Special(int i)
        {
            var v = values[i]!.Value;
            if (g.High && v == highest) return g.HighColor;
            if (g.Low && v == lowest) return g.LowColor;
            if (g.First && i == Array.FindIndex(values, x => x is not null)) return g.FirstColor;
            if (g.Last && i == Array.FindLastIndex(values, x => x is not null)) return g.LastColor;
            return g.Negative && v < 0 ? g.NegativeColor : null;
        }

        if (g.Kind == SparklineKind.Line)
        {
            if (max <= min) (min, max) = (min - 1, max + 1);
            var step = values.Length > 1 ? box.Width / (values.Length - 1) : 0;
            Point P(int i) => new(values.Length > 1 ? box.X + i * step : box.X + box.Width / 2, box.Bottom - (Math.Clamp(values[i]!.Value, min, max) - min) / (max - min) * box.Height);
            var geo = new StreamGeometry();
            using (var c = geo.Open())
            {
                var open = false;
                for (var i = 0; i < values.Length; i++)
                {
                    if (values[i] is null)
                    {
                        if (g.EmptyCells != "span") open = false;
                        continue;
                    }
                    if (open) c.LineTo(P(i), true, true);
                    else c.BeginFigure(P(i), false, false);
                    open = true;
                }
            }
            geo.Freeze();
            dc.PushClip(new RectangleGeometry(cell));
            dc.DrawGeometry(null, Ink.Round(line, Math.Max(1, g.LineWeight * 96 / 72 * scale)), geo);
            var dot = Math.Max(2, (g.LineWeight + 1.2) * scale * 1.2);
            for (var i = 0; i < values.Length; i++)
            {
                if (values[i] is null) continue;
                var special = Special(i);
                if (special is null && !g.Markers) continue;
                var at = P(i);
                var mark = new StreamGeometry();
                using (var m = mark.Open())
                {
                    m.BeginFigure(new Point(at.X, at.Y - dot), true, true);
                    m.PolyLineTo([new(at.X + dot, at.Y), new(at.X, at.Y + dot), new(at.X - dot, at.Y)], false, false);
                }
                mark.Freeze();
                dc.DrawGeometry(special is { } s ? B(s, 0xFFD00000) : B(g.MarkerColor, 0xFF376092), null, mark);
            }
            if (g.ShowAxis && min < 0 && max > 0)
            {
                var y = Math.Round(box.Bottom - (0 - min) / (max - min) * box.Height);
                dc.DrawRectangle(axisBrush, null, new Rect(box.X, y, box.Width, Math.Max(1, Math.Round(scale * 0.75))));
            }
            dc.Pop();
            return;
        }

        var win = g.Kind == SparklineKind.WinLoss;
        if (win) (min, max) = (-1, 1);
        else
        {
            // bars stand on zero, or on the lowest value when all lie on one side
            if (min > 0 && g.MinAxis != "custom") min = Math.Max(0, min - (max - min) * 0.15);
            if (max < 0) max = 0;
            if (max <= min) (min, max) = (Math.Min(0, min), Math.Max(min + 1, max));
        }
        var slot = box.Width / values.Length;
        var gap = Math.Max(1, Math.Round(slot * 0.3));
        double Y(double v) => box.Bottom - (Math.Clamp(v, min, max) - min) / (max - min) * box.Height;
        var zero = Y(Math.Clamp(0, min, max));
        for (var i = 0; i < values.Length; i++)
        {
            if (values[i] is not { } v) continue;
            if (win) v = Math.Sign(v);
            if (v == 0) continue;
            double a = Math.Round(box.X + i * slot), b = Math.Round(box.X + (i + 1) * slot) - gap, y = Y(v);
            double top = Math.Round(Math.Min(y, zero)), bottom = Math.Round(Math.Max(y, zero));
            if (bottom - top < 1) (top, bottom) = v >= 0 ? (bottom - 1, bottom) : (top, top + 1);
            dc.DrawRectangle(Special(i) is { } s ? B(s, 0xFFD00000) : line, null, new Rect(a, top, Math.Max(1, b - a), bottom - top));
        }
        if (g.ShowAxis && min <= 0 && max >= 0) dc.DrawRectangle(axisBrush, null, new Rect(box.X, Math.Round(zero), box.Width, Math.Max(1, Math.Round(scale * 0.75))));
    }
}
