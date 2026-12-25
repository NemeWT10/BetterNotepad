using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>
/// A small report in a pivot table style: heading, two groups with two items each, totals. Every cell gets the parts of the style that
/// cover it in a real report, the more important ones last.
/// </summary>
internal sealed record PivotLook(PivotLook.Cell[] Cells, Rgba Paper) : ChoiceLook
{
    public const int Rows = 8, Columns = 5;

    internal readonly record struct Cell(Rgba? Fill, Rgba Ink, Rgba? Top, Rgba? Bottom, Rgba? Left, Rgba? Right);

    public static PivotLook Of(TableStyle s, PivotStyle on, Palette p)
    {
        // heading, group, two items, group, two items, total
        ReadOnlySpan<int> kind = [0, 1, 2, 2, 1, 2, 2, 3];
        var paper = p.Theme.Color("lt1") ?? Rgba.White;
        var cells = new Cell[Rows * Columns];
        for (var r = 0; r < Rows; r++)
            for (var c = 0; c < Columns; c++)
            {
                Cell k = new(null, p.Theme.Color("dk1") ?? Rgba.Black, null, null, null, null);
                Add(TableElement.Whole, r == 0, r == Rows - 1, c == 0, c == Columns - 1);
                if (kind[r] is 1 or 2)
                {
                    if (on.ColumnStripes && c > 0) Add(c % 2 == 1 ? TableElement.ColumnStripe1 : TableElement.ColumnStripe2, r == 1, r == Rows - 2, true, true);
                    if (on.RowStripes) Add(r % 2 == 1 ? TableElement.RowStripe1 : TableElement.RowStripe2, true, true, c == 0, c == Columns - 1);
                }
                if (on.RowHeaders && c == 0) Add(TableElement.FirstColumn, r == 0, r == Rows - 1, true, true);
                if (on.ColumnHeaders && kind[r] == 0) Add(TableElement.Header, true, true, c == 0, c == Columns - 1);
                if (on.RowHeaders && kind[r] == 1) Add(TableElement.RowSubheading1, true, true, c == 0, c == Columns - 1);
                if (kind[r] == 3) Add(TableElement.Totals, true, true, c == 0, c == Columns - 1);
                cells[r * Columns + c] = k;

                // the outer lines of a part belong to its edge cells, the inner ones to all of them
                void Add(TableElement e, bool top, bool bottom, bool left, bool right)
                {
                    if (s[e]?.Style is not { } d) return;
                    Rgba? Line(BorderLine own, BorderLine inner, bool edge) => (edge ? own : inner) is { IsSet: true } l ? p.Resolve(l.Color) ?? Rgba.Black : null;
                    var b = d.Border;
                    k = k with
                    {
                        Fill = p.Resolve(d.FillColor) ?? k.Fill, Ink = p.Resolve(d.FontColor) ?? k.Ink, Top = b is null ? k.Top : Line(b.Top, b.Horizontal, top) ?? k.Top, Bottom = b is null ? k.Bottom : Line(b.Bottom, b.Horizontal, bottom) ?? k.Bottom,
                        Left = b is null ? k.Left : Line(b.Left, b.Vertical, left) ?? k.Left, Right = b is null ? k.Right : Line(b.Right, b.Vertical, right) ?? k.Right,
                    };
                }
            }
        return new PivotLook(cells, paper);
    }

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        double px = 1 / scale.Dpi, x = scale.Snap(box.X), y = scale.Snap(box.Y), cw = Math.Floor(box.Width * scale.Dpi / Columns) / scale.Dpi, ch = Math.Floor(box.Height * scale.Dpi / Rows) / scale.Dpi;
        dc.DrawRectangle(Skin.Solid(Rgb(Paper)), null, new Rect(x, y, cw * Columns, ch * Rows));
        for (var r = 0; r < Rows; r++)
            for (var c = 0; c < Columns; c++)
            {
                var k = Cells[r * Columns + c];
                var at = new Rect(x + c * cw, y + r * ch, cw, ch);
                if (k.Fill is { } f) dc.DrawRectangle(Skin.Solid(Rgb(f)), null, at);
                // labels of items stand a little further in, groups show no numbers
                var inner = c == 0 && r is 2 or 3 or 5 or 6 && c == 0;
                if (c == 0 || r is not (1 or 4)) dc.DrawRectangle(Skin.Solid(Rgb(k.Ink)), null, new Rect(scale.Snap(at.X + cw * (inner ? 0.36 : 0.2)), scale.Snap(at.Y + ch / 2), scale.Snap(cw * (c == 0 ? 0.55 : 0.6)), px));
            }
        for (var r = 0; r < Rows; r++)
            for (var c = 0; c < Columns; c++)
            {
                var k = Cells[r * Columns + c];
                double left = x + c * cw, top = y + r * ch;
                if (k.Top is { } t) dc.DrawRectangle(Skin.Solid(Rgb(t)), null, new Rect(left, top, cw, px));
                if (k.Bottom is { } b) dc.DrawRectangle(Skin.Solid(Rgb(b)), null, new Rect(left, top + ch - (r == Rows - 1 ? px : 0), cw, px));
                if (k.Left is { } l) dc.DrawRectangle(Skin.Solid(Rgb(l)), null, new Rect(left, top, px, ch));
                if (k.Right is { } g) dc.DrawRectangle(Skin.Solid(Rgb(g)), null, new Rect(left + cw - (c == Columns - 1 ? px : 0), top, px, ch));
            }
    }

    public bool Equals(PivotLook? other) => ReferenceEquals(this, other);
    public override int GetHashCode() => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(this);
}

/// <summary>A small slicer (or timeline) in one of the styles.</summary>
internal sealed record SlicerLook(SlicerColors Colors, bool Timeline) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var c = Colors;
        double x = scale.Snap(box.X), y = scale.Snap(box.Y), w = scale.Snap(box.Width), h = scale.Snap(box.Height), head = scale.Snap(h * 0.24);
        dc.DrawRectangle(Skin.Solid(Rgb(c.Ground)), c.Frame is { } f ? skin.Pen(Skin.Solid(Rgb(f)), 1) : null, new Rect(x + 0.5, y + 0.5, w - 1, h - 1));
        if (c.Head is { } hd) dc.DrawRectangle(Skin.Solid(Rgb(hd)), null, new Rect(x, y, w, head));
        dc.DrawRectangle(Skin.Solid(Rgb(c.HeadText)), null, new Rect(x + 4, scale.Snap(y + head / 2), w * 0.4, 1 / scale.Dpi));
        if (Timeline)
        {
            var tile = (w - 8) / 6;
            for (var i = 0; i < 6; i++) dc.DrawRectangle(Skin.Solid(Rgb(i is 1 or 2 or 3 ? c.Accent : new Rgba(0xFFD9D9D9))), null, new Rect(x + 4 + i * tile, y + h * 0.5, tile - 1, h * 0.28));
            return;
        }
        var row = (h - head - 5) / 4;
        for (var i = 0; i < 4; i++)
        {
            var k = i switch { 0 => c.On, 1 => c.Off, 2 => c.OnEmpty, _ => c.OffEmpty };
            var r = new Rect(x + 4, y + head + 3 + i * row, w - 8, Math.Max(2, row - 1.5));
            dc.DrawRectangle(Skin.Solid(Rgb(k.Fill)), skin.Pen(Skin.Solid(Rgb(k.Line)), 0.75), r);
            dc.DrawRectangle(Skin.Solid(Rgb(k.Text)), null, new Rect(r.X + 3, scale.Snap(r.Y + r.Height / 2), r.Width * 0.45, 1 / scale.Dpi));
        }
    }
}
