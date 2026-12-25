using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Small things drawn into cells besides text: data bars, corners of notes, filter buttons. Device pixels.</summary>
internal static class CellMarks
{
    private static readonly Rgba Note = new(0xFFD13438), Comment = new(0xFF7B4FC9), Doubt = new(0xFF2E9E5B), ButtonFace = new(0xFFFDFDFD), ButtonLine = new(0xFFB4B4B4),
        ButtonInk = new(0xFF444444), ButtonActive = new(0xFF217346);

    public static void Bar(DrawingContext dc, in BarPaint b, Rect cell, SheetInk ink, int unit)
    {
        var r = new Rect(cell.X + unit, cell.Y + unit, Math.Max(0, cell.Width - 2 * unit), Math.Max(0, cell.Height - 2 * unit));
        if (r.Width <= 0 || r.Height <= 0) return;
        double x0 = Math.Round(r.X + r.Width * Math.Min(b.From, b.To)), x1 = Math.Round(r.X + r.Width * Math.Max(b.From, b.To));
        if (x1 > x0)
        {
            var box = new Rect(x0, r.Y, x1 - x0, r.Height);
            var color = Ink.ToColor(ink.Map(b.Color));
            // the number stands on the bar
            if (ink.IsDark) color = DarkPaper.Quiet(color, Ink.ToColor(ink.Text), Ink.ToColor(ink.Paper));
            Brush brush;
            if (b.Gradient)
            {
                var pale = Ink.ToRgba(color);
                var paper = ink.Paper;
                byte Mix(byte c, byte p) => (byte)(p + (c - p) * 0.12);
                var end = Color.FromRgb(Mix(pale.R, paper.R), Mix(pale.G, paper.G), Mix(pale.B, paper.B));
                brush = b.Leftwards ? new LinearGradientBrush(end, color, 0) : new LinearGradientBrush(color, end, 0);
                brush.Freeze();
            }
            else brush = Ink.Brush(Ink.ToRgba(color));
            dc.DrawRectangle(brush, null, box);
            if (b.Border is { } line)
            {
                var half = unit / 2.0;
                if (box.Width > unit && box.Height > unit) dc.DrawRectangle(null, Ink.Pen(ink.Map(line), unit), new Rect(box.X + half, box.Y + half, box.Width - unit, box.Height - unit));
            }
        }
        if (b.AxisColor is { } axis && b.Axis is > 0 and < 1)
        {
            var x = Math.Round(r.X + r.Width * b.Axis);
            LinePainter.Draw(dc, LineKind.Dashed, ink.Map(axis), false, x + unit, cell.Y, cell.Bottom, unit, 0);
        }
    }

    /// <summary>The corner of a cell with a note (red) or a conversation (violet).</summary>
    public static void NoteCorner(DrawingContext dc, Rect cell, bool comment, double scale)
    {
        var s = Math.Round(Math.Min(6 * scale, cell.Height / 2));
        Triangle(dc, Ink.Brush(comment ? Comment : Note), new Point(cell.Right - s, cell.Top), new Point(cell.Right, cell.Top), new Point(cell.Right, cell.Top + s));
    }

    /// <summary>The green corner: a number kept as text.</summary>
    public static void DoubtCorner(DrawingContext dc, Rect cell, double scale)
    {
        var s = Math.Round(Math.Min(5 * scale, cell.Height / 2));
        Triangle(dc, Ink.Brush(Doubt), cell.TopLeft, new Point(cell.Left + s, cell.Top), new Point(cell.Left, cell.Top + s));
    }

    public static Rect FilterButtonRect(Rect cell, double scale)
    {
        var s = Math.Min(Math.Round(17 * scale), Math.Min(cell.Height - 1, cell.Width));
        return new Rect(cell.Right - s, cell.Bottom - s, Math.Max(0, s), Math.Max(0, s));
    }

    /// <param name="state">As in <see cref="CellPaint.FilterButton"/>.</param>
    public static void FilterButton(DrawingContext dc, Rect r, int state, double scale)
    {
        if (r.Width < 4) return;
        var line = Math.Max(1, Math.Round(scale * 0.75));
        dc.DrawRoundedRectangle(Ink.Brush(ButtonFace), Ink.Pen(ButtonLine, line), new Rect(r.X + line / 2, r.Y + line / 2, r.Width - line, r.Height - line), 2 * scale, 2 * scale);
        double cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2, u = r.Width / 17;
        var filtered = state is 2 or 5 or 6;
        var up = state is 3 or 5;
        var sorted = state >= 3;
        if (!filtered && !sorted)
        {
            Triangle(dc, Ink.Brush(ButtonInk), new Point(cx - 3.5 * u, cy - 1.5 * u), new Point(cx + 3.5 * u, cy - 1.5 * u), new Point(cx, cy + 2.5 * u));
            return;
        }
        var active = Ink.Brush(ButtonActive);
        if (filtered)
        {
            var x = sorted ? cx - 2 * u : cx;
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(new Point(x - 4 * u, cy - 4 * u), true, true);
                c.PolyLineTo([new(x + 4 * u, cy - 4 * u), new(x + 1 * u, cy), new(x + 1 * u, cy + 4 * u), new(x - 1 * u, cy + 3 * u), new(x - 1 * u, cy)], false, false);
            }
            g.Freeze();
            dc.DrawGeometry(active, null, g);
        }
        if (sorted)
        {
            var x = filtered ? cx + 4.5 * u : cx;
            var pen = Ink.Round(active, 1.4 * u);
            double a = up ? cy - 4 * u : cy + 4 * u, b = up ? cy + 4 * u : cy - 4 * u, d = up ? 2.5 * u : -2.5 * u;
            dc.DrawLine(pen, new Point(x, b), new Point(x, a));
            dc.DrawLine(pen, new Point(x, a), new Point(x - 2.2 * u, a + d));
            dc.DrawLine(pen, new Point(x, a), new Point(x + 2.2 * u, a + d));
        }
    }

    /// <summary>The place of a "+" or "-": in the last step of the indent, just before the text.</summary>
    public static Rect FoldButtonRect(Rect cell, CellAlignment a, double indentStep, double scale)
    {
        // a little air between it and the text
        var s = Math.Min(Math.Round(8 * scale), cell.Height - 2);
        var x = cell.X + Math.Round(Math.Max(0, a.Indent - 1) * indentStep * scale);
        var y = a.Vertical switch { VerticalAlign.Top => cell.Y + Math.Round(4 * scale), VerticalAlign.Center => cell.Y + Math.Round((cell.Height - s) / 2), _ => cell.Bottom - Math.Round(4 * scale) - s };
        return new Rect(x, Math.Max(cell.Y + 1, y), Math.Max(0, Math.Min(s, cell.Right - x)), Math.Max(0, s));
    }

    /// <summary>
    /// In the compact form all labels stand one step further in, so there is room for the button; in the other forms only those with a
    /// button step aside.
    /// </summary>
    public static CellStyle WithFoldRoom(CellStyle shown, CellStyle own) => shown.Alignment.Indent > own.Alignment.Indent ? shown
        : shown with { Alignment = shown.Alignment with { Indent = shown.Alignment.Indent + 1, Horizontal = shown.Alignment.Horizontal is HorizontalAlign.General or HorizontalAlign.Center ? HorizontalAlign.Left : shown.Alignment.Horizontal } };

    public static void FoldButton(DrawingContext dc, Rect r, bool plus, SheetInk ink, double scale)
    {
        if (r.Width < 5 || r.Height < 5) return;
        var line = Math.Max(1, Math.Round(scale * 0.9));
        var pen = Ink.Pen(ink.IsDark ? ink.Text : ButtonInk, line);
        dc.DrawRoundedRectangle(Ink.Brush(ink.IsDark ? ink.Paper : ButtonFace), Ink.Pen(ButtonLine, line), new Rect(r.X + line / 2, r.Y + line / 2, r.Width - line, r.Height - line), 1.5 * scale, 1.5 * scale);
        double cx = Math.Floor(r.X + r.Width / 2) + (line % 2 == 1 ? 0.5 : 0), cy = Math.Floor(r.Y + r.Height / 2) + (line % 2 == 1 ? 0.5 : 0), arm = Math.Round(r.Width / 2 - 2 * scale);
        dc.DrawLine(pen, new Point(cx - arm, cy), new Point(cx + arm, cy));
        if (plus) dc.DrawLine(pen, new Point(cx, cy - arm), new Point(cx, cy + arm));
    }

    internal static void Triangle(DrawingContext dc, Brush brush, Point a, Point b, Point c)
    {
        var g = new StreamGeometry();
        using (var x = g.Open())
        {
            x.BeginFigure(a, true, true);
            x.LineTo(b, false, false);
            x.LineTo(c, false, false);
        }
        g.Freeze();
        dc.DrawGeometry(brush, null, g);
    }
}
