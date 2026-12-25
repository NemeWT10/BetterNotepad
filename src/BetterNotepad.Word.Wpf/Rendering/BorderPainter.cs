using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.Rendering;

/// <summary>Draws fills and border lines of paragraphs, tables and pages.</summary>
internal sealed class BorderPainter(DrawingContext dc, TextPainter colors)
{
    // ───────────── paragraphs ─────────────

    public void Paragraph(ParagraphBox p)
    {
        var props = p.Format.Props;
        if (props.Borders is null && props.Shading is null) return;
        var b = props.Borders;
        // the box inside of the borders: a little wider than the text, down to the next paragraph when both share it
        double left = p.Bounds.Left - ParagraphSpacing.SideGap - Space(b?.Left), right = p.Bounds.Right + ParagraphSpacing.SideGap + Space(b?.Right);
        double top = p.Bounds.Top - Space(p.BorderTop), bottom = p.Bounds.Bottom + Space(p.BorderBottom) + p.JoinedBelow;
        if (TablePlan.FillOf(props.Shading, colors.Theme) is { } fill) dc.DrawRectangle(colors.BrushOf(fill), null, new Rect(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top)));
        if (b is null) return;
        double wl = BorderMath.Thickness(b.Left), wr = BorderMath.Thickness(b.Right), wt = BorderMath.Thickness(p.BorderTop), wb = BorderMath.Thickness(p.BorderBottom);
        if (p.BorderTop is { } bt) Line(bt, new Rect(left - wl, top - wt, right - left + wl + wr, wt));
        if (p.BorderBottom is { } bb) Line(bb, new Rect(left - wl, bottom, right - left + wl + wr, wb));
        if (p.BorderBetween is { } m) Line(m, new Rect(left, p.Bounds.Top - m.Space - BorderMath.Thickness(m), right - left, BorderMath.Thickness(m)));
        if (b.Left is { Visible: true } bl) Line(bl, new Rect(left - wl, top, wl, bottom - top));
        if (b.Right is { Visible: true } br) Line(br, new Rect(right, top, wr, bottom - top));
        if (b.Bar is { Visible: true } bar) Line(bar, new Rect(p.ColumnLeft - bar.Space - BorderMath.Thickness(bar), top, BorderMath.Thickness(bar), bottom - top));

        static double Space(WBorder? x) => x is { Visible: true } ? x.Space : 0;
    }

    // ───────────── tables ─────────────

    public void Table(TableBox t)
    {
        Fills(t);
        if (t.Placed.Plan.Spacing > 0)
        {
            Apart(t);
            return;
        }
        for (var i = 0; i < t.Placed.Rows.Count; i++)
        {
            var row = t.Placed.Rows[i];
            var top = t.Origin.Y + row.Top;
            var last = i == t.Placed.Rows.Count - 1;
            foreach (var cell in t.Placed.Plan.Cells[row.Row])
            {
                double left = t.Origin.X + cell.X, right = left + cell.Width, bottom = top + row.Height;
                // horizontal lines hang below the row's upper edge, vertical ones stand on the column's edge
                if (cell.Top is { Visible: true } a && !(cell.Covered && row.HasStart && i > 0)) Line(a, new Rect(left - Half(cell.Left), top, right - left + Half(cell.Left) + Half(cell.Right), BorderMath.Thickness(a)));
                if (cell.Left is { Visible: true } l) Line(l, new Rect(left - BorderMath.Thickness(l) / 2, top, BorderMath.Thickness(l), bottom - top));
                if (cell.Right is { Visible: true } r) Line(r, new Rect(right - BorderMath.Thickness(r) / 2, top, BorderMath.Thickness(r), bottom - top));
                // a cell shows its lower line where the page or the table ends and where nothing stands below it
                var lower = cell.Bottom ?? (last && cell.At.TopRow + cell.At.Rows - 1 > row.Row ? Array.Find(t.Placed.Plan.Cells[cell.At.TopRow + cell.At.Rows - 1], q => q.At.Column == cell.At.Column)?.Bottom : null);
                var open = last || !t.Placed.Plan.Cells[t.Placed.Rows[i + 1].Row].Any(q => q.At.Column < cell.At.EndColumn && q.At.EndColumn > cell.At.Column);
                if (open && lower is { Visible: true } u) Line(u, new Rect(left - Half(cell.Left), bottom, right - left + Half(cell.Left) + Half(cell.Right), BorderMath.Thickness(u)));
                if (cell.Props.Borders?.DiagonalDown is { Visible: true } d) Diagonal(d, new Point(left, top), new Point(right, bottom));
                if (cell.Props.Borders?.DiagonalUp is { Visible: true } e) Diagonal(e, new Point(left, bottom), new Point(right, top));
            }
        }

        static double Half(WBorder? b) => BorderMath.Thickness(b) / 2;
    }

    /// <summary>
    /// The colors of the cells. Neighbors overlap by a hair, the later one painted over the earlier: exact edges would leave light
    /// seams between them on screen.
    /// </summary>
    private void Fills(TableBox t)
    {
        const double hair = 0.3;
        var cells = t.Rows.SelectMany(r => r.Cells).Where(c => t.Placed.Plan.Cells[c.Row][c.Cell].Fill is not null).ToList();
        if (cells.Count == 0) return;
        var apart = t.Placed.Plan.Spacing > 0;
        var filled = new HashSet<(int Row, int Column)>();
        foreach (var c in cells)
            for (var r = c.Row; r < c.Row + c.Rows; r++)
                for (var k = c.Column; k < c.Column + c.Span; k++) filled.Add((r, k));
        foreach (var c in cells)
        {
            var b = c.Bounds;
            if (!apart && filled.Contains((c.Row, c.Column + c.Span))) b.Width += hair;
            if (!apart && filled.Contains((c.Row + c.Rows, c.Column)) && b.Bottom + hair < t.Bounds.Bottom) b.Height += hair;
            dc.DrawRectangle(colors.BrushOf(t.Placed.Plan.Cells[c.Row][c.Cell].Fill!.Value), null, b);
        }
    }

    /// <summary>Cells standing apart: a box around each of them and one around all.</summary>
    private void Apart(TableBox t)
    {
        foreach (var row in t.Rows)
            foreach (var c in row.Cells)
            {
                var cell = t.Placed.Plan.Cells[c.Row][c.Cell];
                Box(c.Bounds, cell.Top, cell.Left, cell.Bottom, cell.Right);
            }
        if (t.Placed.Plan.Outer is not { } o || t.Placed.Rows.Count == 0) return;
        double l = BorderMath.Thickness(o.Left) / 2, r = BorderMath.Thickness(o.Right) / 2, bottom = t.Placed.Rows[^1].Top + t.Placed.Rows[^1].Height + t.Placed.Rows[^1].BorderBottom;
        Box(new Rect(t.Origin.X - l, t.Origin.Y, t.Placed.Plan.Width + l + r, bottom), o.Top, o.Left, o.Bottom, o.Right);

        void Box(Rect a, WBorder? top, WBorder? left, WBorder? under, WBorder? right)
        {
            if (top is { Visible: true }) Line(top, new Rect(a.Left, a.Top, a.Width, BorderMath.Thickness(top)));
            if (under is { Visible: true }) Line(under, new Rect(a.Left, a.Bottom - BorderMath.Thickness(under), a.Width, BorderMath.Thickness(under)));
            if (left is { Visible: true }) Line(left, new Rect(a.Left, a.Top, BorderMath.Thickness(left), a.Height));
            if (right is { Visible: true }) Line(right, new Rect(a.Right - BorderMath.Thickness(right), a.Top, BorderMath.Thickness(right), a.Height));
        }
    }

    private void Diagonal(WBorder b, Point from, Point to) => dc.DrawLine(PenOf(colors.BrushOf(b.Color.Resolve(colors.Theme) ?? Rgba.Black), Math.Max(0.25, b.Size / 8.0), null), from, to);

    // ───────────── lines ─────────────

    public void Draw(Decoration d)
    {
        var brush = colors.BrushOf(d.Color);
        if (d.Style == Decoration.Fill) dc.DrawRectangle(brush, null, d.Area);
        else Line(d.Style, brush, d.Area);
    }

    private void Line(WBorder b, Rect area) => Line(b.Style, colors.BrushOf(b.Color.Resolve(colors.Theme) ?? Rgba.Black), area);

    /// <summary>A line along the longer side of its area, in one of Word's styles.</summary>
    private void Line(string style, Brush brush, Rect a)
    {
        if (a.Width <= 0 || a.Height <= 0) return;
        var across = a.Width < a.Height;
        double thick = across ? a.Width : a.Height, length = across ? a.Height : a.Width;
        switch (style)
        {
            case "double" or "doubleWave": Bands((0, 1.0 / 3), (2.0 / 3, 1)); break;
            case "triple": Bands((0, 0.2), (0.4, 0.6), (0.8, 1)); break;
            case "thinThickSmallGap" or "thinThickMediumGap" or "thinThickLargeGap": Bands((0, 0.2), (0.4, 1)); break;
            case "thickThinSmallGap" or "thickThinMediumGap" or "thickThinLargeGap": Bands((0, 0.6), (0.8, 1)); break;
            case "thinThickThinSmallGap" or "thinThickThinMediumGap" or "thinThickThinLargeGap": Bands((0, 0.15), (0.3, 0.7), (0.85, 1)); break;
            case "dotted": Dashes([1, 1]); break;
            case "dashed": Dashes([4, 2]); break;
            case "dashSmallGap": Dashes([4, 1]); break;
            case "dotDash" or "dashDotStroked": Dashes([4, 2, 1, 2]); break;
            case "dotDotDash": Dashes([4, 2, 1, 2, 1, 2]); break;
            case "wave": Wave(); break;
            default: dc.DrawRectangle(brush, null, a); break;
        }

        void Bands(params ReadOnlySpan<(double From, double To)> parts)
        {
            foreach (var (f, t) in parts)
                dc.DrawRectangle(brush, null, across ? new Rect(a.X + f * thick, a.Y, (t - f) * thick, length) : new Rect(a.X, a.Y + f * thick, length, (t - f) * thick));
        }

        void Dashes(double[] dash)
        {
            double x = a.X + a.Width / 2, y = a.Y + a.Height / 2;
            dc.DrawLine(PenOf(brush, thick, dash), across ? new Point(x, a.Top) : new Point(a.Left, y), across ? new Point(x, a.Bottom) : new Point(a.Right, y));
        }

        void Wave()
        {
            if (!across) TextPainter.Wave(dc, brush, a.Left, a.Right, a.Y + thick / 2, 1.5, Math.Max(0.5, thick / 2));
            else dc.DrawRectangle(brush, null, a);
        }
    }

    internal static Pen PenOf(Brush brush, double thickness, double[]? dash)
    {
        var p = new Pen(brush, thickness) { DashCap = PenLineCap.Flat };
        if (dash is not null) p.DashStyle = new DashStyle(dash, 0);
        p.Freeze();
        return p;
    }
}
