using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

using FormattedText = System.Windows.Media.FormattedText; // number formats have one of the same name

/// <summary>What a point of a slicer or timeline is.</summary>
internal enum SlicerPart { None, Head, Several, Clear, Button, Track, Level, HandleFrom, HandleTo }

/// <summary>What only the screen knows of a slicer: how far it is scrolled, what the mouse and the keyboard are on, what is being dragged over.</summary>
internal sealed record SlicerState
{
    /// <summary>The first row of buttons in view (days since the beginning for a timeline).</summary>
    public double Scroll { get; init; } = -1;
    public SlicerPart Over { get; init; }
    public int OverIndex { get; init; } = -1;
    public int Focus { get; init; } = -1;
    /// <summary>Clicks add and take away single buttons.</summary>
    public bool Several { get; init; }
    /// <summary>While the button of the mouse is down: what would be chosen (numbers of buttons, or the first and last period).</summary>
    public IReadOnlySet<int>? Pending { get; init; }
    public (int From, int To)? PendingRange { get; init; }
}

/// <summary>Letters in slicers and timelines: the body font of the workbook's theme, sizes in points.</summary>
internal static class SlicerText
{
    public static FormattedText Make(string text, string font, double size, Rgba color, double width, bool bold = false) => new(text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight,
        new Typeface(new FontFamily(font + ", Segoe UI"), FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal), size, Ink.Brush(color), null, TextFormattingMode.Ideal, 1)
    {
        MaxTextWidth = Math.Max(1, width), MaxLineCount = 1, Trimming = TextTrimming.CharacterEllipsis,
    };

    /// <summary>The funnel with a cross: gray while nothing is filtered.</summary>
    public static void Clear(DrawingContext dc, Rect r, bool on, Rgba ink)
    {
        dc.PushOpacity(on ? 1 : 0.35);
        double k = r.Height / 12, x = r.X, y = r.Y;
        var pen = Ink.Round(Ink.Brush(ink), 1.1 * k);
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(new Point(x + 1 * k, y + 1.5 * k), false, true);
            c.PolyLineTo([new(x + 9.5 * k, y + 1.5 * k), new(x + 6.4 * k, y + 5.6 * k), new(x + 6.4 * k, y + 10.5 * k), new(x + 4.1 * k, y + 9.2 * k), new(x + 4.1 * k, y + 5.6 * k)], true, false);
        }
        g.Freeze();
        dc.DrawGeometry(null, pen, g);
        var cross = Ink.Round(Ink.Brush(on && ink.Luma < 0.6 ? new Rgba(0xFFD13438) : ink), 1.3 * k);
        dc.DrawLine(cross, new Point(x + 8.4 * k, y + 7.4 * k), new Point(x + 11.4 * k, y + 10.4 * k));
        dc.DrawLine(cross, new Point(x + 11.4 * k, y + 7.4 * k), new Point(x + 8.4 * k, y + 10.4 * k));
        dc.Pop();
    }

    /// <summary>A soft plate under a small button.</summary>
    public static void Plate(DrawingContext dc, Rect r, Rgba ink, bool on, bool over)
    {
        if (!on && !over) return;
        dc.DrawRoundedRectangle(Ink.Brush(Rgba.From(on ? (byte)0x38 : (byte)0x1C, ink.R, ink.G, ink.B)), null, Rect.Inflate(r, 2.5, 2.5), 2, 2);
    }
}

/// <summary>
/// A slicer ready to be drawn: header with its two small buttons, the buttons in columns, a scroll bar when they do not all fit. Measures
/// are points from its corner; the mouse asks the same object what is where. The screen and paper draw the same.
/// </summary>
internal sealed class SlicerPiece : IPiece
{
    private const double Edge = 5.25, Gap = 1.5, HeadHeight = 22.5, Bar = 7;
    private readonly SheetSlicer _slicer;
    private readonly SlicerColors _colors;
    private readonly string _font;
    private readonly double _rowHeight, _rowsTop, _buttonWidth;
    private readonly int _columns, _rows, _first;

    public SlicerPiece(SheetSlicer slicer, IReadOnlyList<SlicerButton> buttons, string caption, SlicerColors colors, string font, Size size, SlicerState state)
    {
        (_slicer, Buttons, Caption, _colors, _font, Width, Height, State) = (slicer, buttons, caption, colors, font, size.Width, size.Height, state);
        _columns = Math.Clamp(slicer.Columns, 1, 20000);
        _rowHeight = Math.Max(4, slicer.RowHeight / (double)Units.EmuPerPoint);
        _rowsTop = slicer.ShowCaption ? HeadHeight + 5 : Edge;
        _rows = (Buttons.Count + _columns - 1) / _columns;
        RowsInView = Math.Max(1, (int)Math.Floor((Height - _rowsTop - Edge + Gap + 0.5) / (_rowHeight + Gap)));
        MaxScroll = Math.Max(0, _rows - RowsInView);
        _first = (int)Math.Clamp(state.Scroll < 0 ? slicer.FirstItem / _columns : state.Scroll, 0, MaxScroll);
        _buttonWidth = Math.Max(1, (Width - 2 * Edge - (MaxScroll > 0 ? Bar + 3 : 0) - (_columns - 1) * Gap) / _columns);
    }

    public IReadOnlyList<SlicerButton> Buttons { get; }
    public string Caption { get; }
    public SlicerState State { get; }
    public double Width { get; }
    public double Height { get; }
    public double Baseline => Height;
    public int RowsInView { get; }
    public int MaxScroll { get; }
    public int FirstRow => _first;
    public int Columns => _columns;

    /// <summary>Some buttons are not chosen.</summary>
    public bool IsFiltered => Buttons.Any(static b => !b.Selected);

    private Rect ClearRect => new(Width - Edge - 12.5, (HeadHeight - 12) / 2, 12, 12);

    private Rect SeveralRect => new(Width - Edge - 32, (HeadHeight - 12) / 2, 12, 12);

    private Rect TrackRect => new(Width - Edge - Bar + 1.5, _rowsTop, Bar, Math.Max(0, Height - _rowsTop - Edge));

    public Rect RectOf(int button)
    {
        int row = button / _columns - _first, column = button % _columns;
        return row < 0 || row >= RowsInView ? Rect.Empty : new Rect(Edge + column * (_buttonWidth + Gap), _rowsTop + row * (_rowHeight + Gap), _buttonWidth, Math.Min(_rowHeight, Math.Max(0, Height - _rowsTop - Edge)));
    }

    public (SlicerPart Part, int Index) At(Point p)
    {
        if (p.X < 0 || p.Y < 0 || p.X > Width || p.Y > Height) return (SlicerPart.None, -1);
        if (_slicer.ShowCaption && p.Y < HeadHeight)
            return (Rect.Inflate(ClearRect, 3, 4).Contains(p) ? SlicerPart.Clear : Rect.Inflate(SeveralRect, 3, 4).Contains(p) ? SlicerPart.Several : SlicerPart.Head, -1);
        if (MaxScroll > 0 && p.X >= TrackRect.Left - 2 && p.Y >= _rowsTop) return (SlicerPart.Track, -1);
        var at = Nearest(p);
        return at >= 0 && RectOf(at).Contains(p) ? (SlicerPart.Button, at) : (SlicerPart.Head, -1);
    }

    /// <summary>The button at or nearest to a point (while the mouse is dragged over several).</summary>
    public int Nearest(Point p)
    {
        if (Buttons.Count == 0) return -1;
        int row = Math.Clamp((int)Math.Floor((p.Y - _rowsTop) / (_rowHeight + Gap)), 0, RowsInView - 1) + _first, column = Math.Clamp((int)Math.Floor((p.X - Edge) / (_buttonWidth + Gap)), 0, _columns - 1);
        return Math.Clamp(row * _columns + column, 0, Buttons.Count - 1);
    }

    /// <summary>The row that comes first when the thumb is pulled to a height.</summary>
    public double ScrollAt(double y)
    {
        var (t, length) = (TrackRect, Thumb.Height);
        return MaxScroll == 0 ? 0 : Math.Round(Math.Clamp((y - t.Top - length / 2) / Math.Max(1, t.Height - length), 0, 1) * MaxScroll);
    }

    private Rect Thumb
    {
        get
        {
            var t = TrackRect;
            var length = Math.Min(t.Height, Math.Max(14, t.Height * RowsInView / Math.Max(1, _rows)));
            return new Rect(t.X, t.Y + (t.Height - length) * (MaxScroll == 0 ? 0 : (double)_first / MaxScroll), t.Width, length);
        }
    }

    public void Draw(DrawingContext dc)
    {
        var c = _colors;
        dc.DrawRoundedRectangle(Ink.Brush(c.Ground), c.Frame is { } f ? Ink.Pen(f, 0.75) : null, new Rect(0.375, 0.375, Math.Max(0, Width - 0.75), Math.Max(0, Height - 0.75)), 2.5, 2.5);
        if (_slicer.ShowCaption)
        {
            if (c.Head is { } head)
            {
                dc.PushClip(Frozen(new RectangleGeometry(new Rect(0, 0, Width, HeadHeight))));
                dc.DrawRoundedRectangle(Ink.Brush(head), null, new Rect(0, 0, Width, HeadHeight + 4), 2.5, 2.5);
                dc.Pop();
            }
            else if (c.HeadLine is { } line) dc.DrawRectangle(Ink.Brush(line), null, new Rect(Edge, HeadHeight, Math.Max(0, Width - 2 * Edge), 0.75));
            var text = SlicerText.Make(Caption, _font, 11, c.HeadText, Math.Max(4, SeveralRect.Left - Edge - 6), bold: true);
            dc.DrawText(text, new Point(Edge + 1, (HeadHeight - text.Height) / 2));
            SlicerText.Plate(dc, SeveralRect, c.HeadText, State.Several, State.Over == SlicerPart.Several);
            var (s, pen) = (SeveralRect, Ink.Round(Ink.Brush(c.HeadText), 1.1));
            for (var i = 0; i < 3; i++)
            {
                var y = s.Y + 2 + i * 4;
                dc.DrawLine(pen, new Point(s.X + 5.5, y), new Point(s.Right - 0.5, y));
                dc.DrawLine(pen, new Point(s.X + 0.5, y - 0.2), new Point(s.X + 1.5, y + 1));
                dc.DrawLine(pen, new Point(s.X + 1.5, y + 1), new Point(s.X + 3.4, y - 1.4));
            }
            SlicerText.Plate(dc, ClearRect, c.HeadText, false, IsFiltered && State.Over == SlicerPart.Clear);
            SlicerText.Clear(dc, ClearRect, IsFiltered, c.HeadText);
        }
        var last = Math.Min(Buttons.Count, (_first + RowsInView) * _columns);
        for (var i = _first * _columns; i < last; i++)
        {
            var (b, r) = (Buttons[i], RectOf(i));
            if (r.IsEmpty || r.Height <= 0) continue;
            var on = State.Pending is { } p ? p.Contains(i) : b.Selected;
            var k = on ? b.HasData ? c.On : c.OnEmpty : b.HasData ? c.Off : c.OffEmpty;
            var over = State.Over == SlicerPart.Button && State.OverIndex == i;
            var fill = over ? on ? ColorMath.ExcelTint(k.Fill, 0.15) : Blend(k.Fill, c.Accent, 0.16) : k.Fill;
            dc.DrawRoundedRectangle(Ink.Brush(fill), Ink.Pen(over ? c.Accent : k.Line, 0.75), new Rect(r.X + 0.375, r.Y + 0.375, Math.Max(0, r.Width - 0.75), Math.Max(0, r.Height - 0.75)), 2, 2);
            if (State.Focus == i) dc.DrawRoundedRectangle(null, Ink.Pen(k.Text, 1), new Rect(r.X + 2, r.Y + 2, Math.Max(0, r.Width - 4), Math.Max(0, r.Height - 4)), 1.5, 1.5);
            var text = SlicerText.Make(b.Text.ReplaceLineEndings(" "), _font, 11, k.Text, r.Width - 10);
            dc.PushClip(Frozen(new RectangleGeometry(r)));
            dc.DrawText(text, new Point(r.X + 5, r.Y + (r.Height - text.Height) / 2));
            dc.Pop();
        }
        if (MaxScroll == 0) return;
        dc.DrawRoundedRectangle(Ink.Brush(Rgba.From(State.Over == SlicerPart.Track ? (byte)0x90 : (byte)0x55, 0x80, 0x80, 0x80)), null, Rect.Inflate(Thumb, -1.25, 0), 2, 2);
    }

    internal static Rgba Blend(Rgba a, Rgba b, double t) => Rgba.From(0xFF, (byte)(a.R + (b.R - a.R) * t), (byte)(a.G + (b.G - a.G) * t), (byte)(a.B + (b.B - a.B) * t));

    internal static T Frozen<T>(T g) where T : Freezable
    {
        g.Freeze();
        return g;
    }
}
