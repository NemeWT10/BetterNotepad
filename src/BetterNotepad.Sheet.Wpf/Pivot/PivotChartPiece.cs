using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

using FormattedText = System.Windows.Media.FormattedText; // number formats have one of the same name

/// <summary>A field button of a pivot chart. <see cref="Value"/> = the number of a value field, else -1.</summary>
internal sealed record ChartButton(string Text, PivotAxis Axis, int Field, int Value, bool Filtered);

/// <summary>
/// The field buttons of a pivot chart: filters and values in a strip above the chart, the fields of its axis and legend below. The chart
/// makes room for them, so nothing of it is covered.
/// </summary>
internal sealed class ChartStrips(IReadOnlyList<ChartButton> buttons, string font)
{
    private const double Strip = 17, Height = 14, Gap = 3;
    private (IPiece Inner, Size Size, IPiece Whole)? _last;

    public IReadOnlyList<ChartButton> Buttons { get; } = buttons;

    private static bool IsAbove(ChartButton b) => b.Axis is PivotAxis.Page or PivotAxis.Value;

    private double Top => Buttons.Any(IsAbove) ? Strip : 0;

    private double Bottom => Buttons.Any(static b => !IsAbove(b)) ? Strip : 0;

    /// <summary>The room that is left for the chart; a very small one keeps all of it.</summary>
    public Size Inside(Size size) => size.Height < 90 || size.Width < 60 ? size : new Size(size.Width, size.Height - Top - Bottom);

    public IPiece? Around(IPiece? chart, Size size)
    {
        if (chart is null || Inside(size) == size) return chart;
        if (_last is { } l && ReferenceEquals(l.Inner, chart) && l.Size == size) return l.Whole;
        var whole = new Piece(this, chart, size);
        _last = (chart, size, whole);
        return whole;
    }

    /// <summary>Buttons that do not fit into the width any more are left out.</summary>
    private IEnumerable<(ChartButton Button, Rect Place, FormattedText Text)> Places(Size size)
    {
        double above = 0, below = 0;
        foreach (var b in Buttons)
        {
            var text = SlicerText.Make(b.Text, font, 8, new Rgba(0xFF404040), 120);
            var width = Math.Ceiling(text.WidthIncludingTrailingWhitespace) + (b.Value >= 0 ? 10 : 20);
            ref var x = ref above;
            if (!IsAbove(b)) x = ref below;
            if (x + width > size.Width) continue;
            var place = new Rect(x, IsAbove(b) ? 0 : size.Height - Height, width, Height);
            x += width + Gap;
            yield return (b, place, text);
        }
    }

    public (ChartButton Button, Rect Place)? At(Point p, Size size)
    {
        if (Inside(size) == size) return null;
        foreach (var (button, place, _) in Places(size))
            if (place.Contains(p)) return (button, place);
        return null;
    }

    private sealed class Piece(ChartStrips strips, IPiece chart, Size size) : IPiece
    {
        public double Width => size.Width;
        public double Height => size.Height;
        public double Baseline => size.Height;

        public void Draw(DrawingContext dc)
        {
            dc.PushTransform(SlicerPiece.Frozen(new TranslateTransform(0, strips.Top)));
            chart.Draw(dc);
            dc.Pop();
            foreach (var (b, r, text) in strips.Places(size))
            {
                dc.DrawRoundedRectangle(Ink.Brush(new Rgba(0xFFF0F0F0)), Ink.Pen(new Rgba(0xFFC8C8C8), 0.75), new Rect(r.X + 0.4, r.Y + 0.4, r.Width - 0.8, r.Height - 0.8), 2.5, 2.5);
                dc.DrawText(text, new Point(r.X + 5, r.Y + (r.Height - text.Height) / 2));
                if (b.Value >= 0) continue;
                var ink = Ink.Brush(new Rgba(b.Filtered ? 0xFF217346 : 0xFF606060));
                double x = r.Right - 8.5, y = r.Y + r.Height / 2;
                CellMarks.Triangle(dc, ink, new Point(x - 3, y - 1.6), new Point(x + 3, y - 1.6), new Point(x, y + 2));
                if (b.Filtered) dc.DrawRectangle(ink, null, new Rect(x - 0.6, y, 1.2, 4));
            }
        }
    }
}
