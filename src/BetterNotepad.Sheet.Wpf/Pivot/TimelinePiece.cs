using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

using FormattedText = System.Windows.Media.FormattedText; // number formats have one of the same name

/// <summary>The words a timeline is drawn with.</summary>
internal sealed record TimelineWords(CultureInfo Culture, string All, string[] Levels, string Quarter);

/// <summary>
/// A timeline ready to be drawn: header, the chosen stretch in words, the unit, and a band of years, quarters, months or days that is
/// scrolled sideways. Periods are counted from the first one; measures are points.
/// </summary>
internal sealed class TimelinePiece : IPiece
{
    private const double Edge = 6, HeadHeight = 22.5, Bar = 7;
    private readonly SheetTimeline _timeline;
    private readonly SlicerColors _colors;
    private readonly string _font;
    private readonly TimelineWords _words;
    private readonly double _bandTop, _labels, _scroll;

    public TimelinePiece(SheetTimeline timeline, TimelineFilter filter, string caption, SlicerColors colors, string font, TimelineWords words, Size size, SlicerState state)
    {
        (_timeline, Filter, Caption, _colors, _font, _words, Width, Height, State) = (timeline, filter, caption, colors, font, words, size.Width, size.Height, state);
        Level = timeline.Level;
        First = StartOf(filter.First);
        // files name the first day that is not in it any more
        Count = Math.Max(1, IndexOf(filter.Last is { Month: 1, Day: 1 } end && end > filter.First ? end.AddDays(-1) : filter.Last) + 1);
        PeriodWidth = Level switch { TimelineLevel.Years => 54, TimelineLevel.Quarters => 36, TimelineLevel.Months => 36, _ => 22 };
        View = Math.Max(10, Width - 2 * Edge);
        MaxScroll = Math.Max(0, Count * PeriodWidth - View);
        var start = state.Scroll >= 0 ? state.Scroll : timeline.ScrolledTo is { } to ? IndexOf(to) * PeriodWidth : filter.From is { } from ? IndexOf(from) * PeriodWidth - PeriodWidth : 0;
        _scroll = Math.Clamp(start, 0, MaxScroll);
        _bandTop = (timeline.ShowCaption ? HeadHeight : 3) + (timeline.ShowSelection || timeline.ShowLevel ? 19 : 0) + (Level == TimelineLevel.Years ? 2 : 13);
        _labels = 13;
    }

    public TimelineFilter Filter { get; }
    public string Caption { get; }
    public SlicerState State { get; }
    public TimelineLevel Level { get; }
    public double Width { get; }
    public double Height { get; }
    public double Baseline => Height;
    public DateTime First { get; }
    public int Count { get; }
    public double PeriodWidth { get; }
    public double View { get; }
    public double MaxScroll { get; }
    public double Scroll => _scroll;

    /// <summary>The chosen periods, first and last; null = nothing is filtered.</summary>
    public (int From, int To)? Chosen => State.PendingRange ?? (Filter is { From: { } a, To: { } b } ? (Math.Clamp(IndexOf(a), 0, Count - 1), Math.Clamp(IndexOf(b), 0, Count - 1)) : null);

    // ───────────── periods ─────────────

    private DateTime StartOf(DateTime d) => Level switch
    {
        TimelineLevel.Years => new DateTime(d.Year, 1, 1), TimelineLevel.Quarters => new DateTime(d.Year, (d.Month - 1) / 3 * 3 + 1, 1), TimelineLevel.Months => new DateTime(d.Year, d.Month, 1), _ => d.Date,
    };

    public int IndexOf(DateTime d) => Level switch
    {
        TimelineLevel.Years => d.Year - First.Year, TimelineLevel.Quarters => (d.Year - First.Year) * 4 + (d.Month - 1) / 3 - (First.Month - 1) / 3, TimelineLevel.Months => (d.Year - First.Year) * 12 + d.Month - First.Month,
        _ => (int)Math.Floor((d.Date - First).TotalDays),
    };

    /// <summary>First day of a period.</summary>
    public DateTime StartOf(int index) => Level switch
    {
        TimelineLevel.Years => First.AddYears(index), TimelineLevel.Quarters => First.AddMonths(3 * index), TimelineLevel.Months => First.AddMonths(index), _ => First.AddDays(index),
    };

    public DateTime EndOf(int index) => StartOf(index + 1).AddDays(-1);

    private string NameOf(int index)
    {
        var d = StartOf(index);
        return Level switch
        {
            TimelineLevel.Years => d.Year.ToString(CultureInfo.InvariantCulture), TimelineLevel.Quarters => string.Format(CultureInfo.InvariantCulture, _words.Quarter, (d.Month - 1) / 3 + 1),
            TimelineLevel.Months => _words.Culture.DateTimeFormat.AbbreviatedMonthNames[d.Month - 1].TrimEnd('.').ToUpper(_words.Culture), _ => d.Day.ToString(CultureInfo.InvariantCulture),
        };
    }

    /// <summary>The chosen stretch in words: "sty – mar 2025", "K1 2024 – K2 2025", "2024".</summary>
    public string Selection
    {
        get
        {
            if (Chosen is not var (a, b)) return _words.All;
            DateTime from = StartOf(a), to = StartOf(b);
            string Long(DateTime d, bool year)
            {
                var y = year ? " " + d.Year.ToString(CultureInfo.InvariantCulture) : "";
                return Level switch
                {
                    TimelineLevel.Years => d.Year.ToString(CultureInfo.InvariantCulture), TimelineLevel.Quarters => string.Format(CultureInfo.InvariantCulture, _words.Quarter, (d.Month - 1) / 3 + 1) + y,
                    TimelineLevel.Months => _words.Culture.DateTimeFormat.AbbreviatedMonthNames[d.Month - 1].TrimEnd('.') + y, _ => d.ToString("d MMM", _words.Culture).TrimEnd('.') + y,
                };
            }
            return a == b ? Long(from, true) : Long(from, from.Year != to.Year) + " – " + Long(to, true);
        }
    }

    // ───────────── places ─────────────

    private Rect ClearRect => new(Width - Edge - 12, (HeadHeight - 12) / 2, 12, 12);

    private Rect LevelRect => new(Width - Edge - 78, (_timeline.ShowCaption ? HeadHeight : 3) + 3, 78, 14);

    private Rect Band => new(Edge, _bandTop + (Level == TimelineLevel.Years ? 0 : 0), View, Math.Max(8, Height - _bandTop - _labels - (_timeline.ShowScrollBar && MaxScroll > 0 ? Bar + 6 : 6)));

    private double X(int index) => Edge + index * PeriodWidth - _scroll;

    private Rect TrackRect => new(Edge, Height - Bar - 5, View, Bar);

    public Rect RectOf(int index) => new(X(index), Band.Y + _labels, PeriodWidth, Band.Height);

    public int Nearest(Point p) => Math.Clamp((int)Math.Floor((p.X - Edge + _scroll) / PeriodWidth), 0, Count - 1);

    public (SlicerPart Part, int Index) At(Point p)
    {
        if (p.X < 0 || p.Y < 0 || p.X > Width || p.Y > Height) return (SlicerPart.None, -1);
        if (_timeline.ShowCaption && p.Y < HeadHeight) return (Rect.Inflate(ClearRect, 3, 4).Contains(p) ? SlicerPart.Clear : SlicerPart.Head, -1);
        if (_timeline.ShowLevel && Rect.Inflate(LevelRect, 2, 2).Contains(p)) return (SlicerPart.Level, -1);
        if (_timeline.ShowScrollBar && MaxScroll > 0 && p.Y >= TrackRect.Top - 2) return (SlicerPart.Track, -1);
        var tile = RectOf(Nearest(p));
        if (p.Y < tile.Top - _labels || p.Y > tile.Bottom + 2 || p.X < Edge || p.X > Edge + View) return (SlicerPart.Head, -1);
        if (Chosen is var (a, b) && State.PendingRange is null)
        {
            if (Math.Abs(p.X - X(a)) < 4) return (SlicerPart.HandleFrom, a);
            if (Math.Abs(p.X - X(b + 1)) < 4) return (SlicerPart.HandleTo, b);
        }
        return (SlicerPart.Button, Nearest(p));
    }

    private Rect Thumb
    {
        get
        {
            var t = TrackRect;
            var length = Math.Max(24, t.Width * View / (View + MaxScroll));
            return new Rect(t.X + (t.Width - length) * (MaxScroll == 0 ? 0 : _scroll / MaxScroll), t.Y, length, t.Height);
        }
    }

    public double ScrollAt(double x)
    {
        var (t, length) = (TrackRect, Thumb.Width);
        return Math.Clamp((x - t.Left - length / 2) / Math.Max(1, t.Width - length), 0, 1) * MaxScroll;
    }

    // ───────────── drawing ─────────────

    public void Draw(DrawingContext dc)
    {
        var c = _colors;
        var ink = c.Off.Text;
        dc.DrawRoundedRectangle(Ink.Brush(c.Ground), c.Frame is { } f ? Ink.Pen(f, 0.75) : null, new Rect(0.375, 0.375, Math.Max(0, Width - 0.75), Math.Max(0, Height - 0.75)), 2.5, 2.5);
        var top = 3.0;
        if (_timeline.ShowCaption)
        {
            if (c.Head is { } head)
            {
                dc.PushClip(SlicerPiece.Frozen(new RectangleGeometry(new Rect(0, 0, Width, HeadHeight))));
                dc.DrawRoundedRectangle(Ink.Brush(head), null, new Rect(0, 0, Width, HeadHeight + 4), 2.5, 2.5);
                dc.Pop();
            }
            else if (c.HeadLine is { } line) dc.DrawRectangle(Ink.Brush(line), null, new Rect(Edge, HeadHeight, View, 0.75));
            var text = SlicerText.Make(Caption, _font, 11, c.HeadText, ClearRect.Left - Edge - 6, bold: true);
            dc.DrawText(text, new Point(Edge + 1, (HeadHeight - text.Height) / 2));
            SlicerText.Plate(dc, ClearRect, c.HeadText, false, Filter.From is not null && State.Over == SlicerPart.Clear);
            SlicerText.Clear(dc, ClearRect, Filter.From is not null, c.HeadText);
            top = HeadHeight;
        }
        if (_timeline.ShowSelection) dc.DrawText(SlicerText.Make(Selection, _font, 9.5, c.Head is null && c.Frame is not null ? ColorMath.ExcelTint(c.Accent, -0.25) : ink, Math.Max(10, LevelRect.Left - Edge - 6)), new Point(Edge + 1, top + 4));
        if (_timeline.ShowLevel)
        {
            var r = LevelRect;
            SlicerText.Plate(dc, r, ink, false, State.Over == SlicerPart.Level);
            var text = SlicerText.Make(_words.Levels[(int)Level], _font, 8.5, ink, r.Width - 11);
            dc.DrawText(text, new Point(r.Right - 11 - text.WidthIncludingTrailingWhitespace, r.Y + (r.Height - text.Height) / 2));
            CellMarks.Triangle(dc, Ink.Brush(ink), new Point(r.Right - 7, r.Y + 5.5), new Point(r.Right - 1, r.Y + 5.5), new Point(r.Right - 4, r.Y + 9));
        }
        var band = Band;
        dc.PushClip(SlicerPiece.Frozen(new RectangleGeometry(new Rect(Edge - 4, 0, View + 8, Height))));
        dc.PushClip(SlicerPiece.Frozen(new RectangleGeometry(new Rect(Edge - 1, 0, View + 2, Height))));
        int from = Math.Max(0, (int)Math.Floor(_scroll / PeriodWidth)), to = Math.Min(Count - 1, (int)Math.Ceiling((_scroll + View) / PeriodWidth));
        var chosen = Chosen;
        var seen = "";
        for (var i = from; i <= to; i++)
        {
            var r = RectOf(i);
            var d = StartOf(i);
            // the longer unit above its first period, and at the left edge while it is scrolled into
            var above = Level switch { TimelineLevel.Years => "", TimelineLevel.Days => d.ToString("MMM yyyy", _words.Culture), _ => d.Year.ToString(CultureInfo.InvariantCulture) };
            if (above != seen)
            {
                seen = above;
                if (above.Length > 0) dc.DrawText(SlicerText.Make(above, _font, 8, new Rgba(0xFF7F7F7F), 80), new Point(Math.Max(Edge, r.X) + 1, band.Y - 12));
                if (i > from) dc.DrawRectangle(Ink.Brush(new Rgba(0xFFBFBFBF)), null, new Rect(r.X - 0.25, band.Y - 11, 0.5, 11 + _labels));
            }
            var name = SlicerText.Make(NameOf(i), _font, 8, ink, PeriodWidth);
            dc.DrawText(name, new Point(r.X + (PeriodWidth - name.WidthIncludingTrailingWhitespace) / 2, band.Y + 1));
            var on = chosen is var (a, b) && i >= a && i <= b;
            var over = State.Over == SlicerPart.Button && State.OverIndex == i;
            var fill = on || chosen is null ? c.Head is null && chosen is null ? ColorMath.ExcelTint(c.Accent, 0.4) : c.Accent : new Rgba(0xFFD9D9D9);
            if (over) fill = SlicerPiece.Blend(fill, on ? Rgba.White : c.Accent, on ? 0.18 : 0.35);
            dc.DrawRectangle(Ink.Brush(fill), null, new Rect(r.X + 0.4, r.Y, Math.Max(0.5, r.Width - 0.8), r.Height));
            if (State.Focus == i) dc.DrawRectangle(null, Ink.Pen(ink, 1), new Rect(r.X + 1.5, r.Y + 1.5, Math.Max(0, r.Width - 3), Math.Max(0, r.Height - 3)));
        }
        dc.Pop();
        if (chosen is var (first, last))
            foreach (var x in new[] { X(first), X(last + 1) })
            {
                if (x < Edge - 2 || x > Edge + View + 2) continue;
                var h = new Rect(x - 2, band.Y + _labels - 1.5, 4, band.Height + 3);
                dc.DrawRoundedRectangle(Ink.Brush(c.Ground), Ink.Pen(ColorMath.ExcelTint(c.Accent, -0.25), 0.9), h, 1.5, 1.5);
            }
        dc.Pop();
        if (!_timeline.ShowScrollBar || MaxScroll <= 0) return;
        dc.DrawRoundedRectangle(Ink.Brush(Rgba.From(State.Over == SlicerPart.Track ? (byte)0x90 : (byte)0x55, 0x80, 0x80, 0x80)), null, Rect.Inflate(Thumb, 0, -1.25), 2, 2);
    }
}
