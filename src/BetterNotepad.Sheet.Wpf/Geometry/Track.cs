namespace BetterNotepad.Sheet.Wpf.Geometry;

/// <summary>
/// One strip of the view along an axis: all columns shown left (or right) of the frozen line, all rows above (or below) it. Two of
/// them per axis at most; a pane is where a row strip crosses a column strip. Device pixels.
/// </summary>
public sealed class Track(AxisMap axis)
{
    public AxisMap Axis { get; set; } = axis;

    /// <summary>Where it starts on the screen (after the headings).</summary>
    public int Start { get; set; }

    public int Length { get; set; }

    /// <summary>Frozen: shows the same rows / columns whatever is scrolled.</summary>
    public bool Fixed { get; set; }

    /// <summary>The first and last row / column it can show.</summary>
    public int From { get; set; }

    public int To { get; set; } = axis.Count - 1;

    /// <summary>The distance on the sheet that is at <see cref="Start"/>.</summary>
    public long Scroll { get; private set; }

    public int End => Start + Length;

    public long MinScroll => Axis.Offset(From);

    /// <summary>The last row / column can come up to the start of the strip, as in Excel.</summary>
    public long MaxScroll => Math.Max(MinScroll, Axis.Offset(Math.Max(From, Axis.Previous(To + 1))));

    public bool ScrollTo(long position)
    {
        position = Fixed ? MinScroll : Math.Clamp(position, MinScroll, MaxScroll);
        if (position == Scroll) return false;
        Scroll = position;
        return true;
    }

    public int FirstVisible => Axis.IndexAt(Scroll);

    public int LastVisible => Math.Min(To, Axis.IndexAt(Scroll + Math.Max(0, Length - 1)));

    /// <summary>The last one that fits completely (at least the first visible).</summary>
    public int LastWhole
    {
        get
        {
            var last = LastVisible;
            if (Axis.Offset(last + 1) - Scroll > Length && Axis.Previous(last) is var p && p >= FirstVisible) last = p;
            return last;
        }
    }

    public int ToScreen(long position) => (int)Math.Clamp(position - Scroll + Start, int.MinValue / 2, int.MaxValue / 2);

    public int ScreenOf(int index) => ToScreen(Axis.Offset(index));

    /// <summary>What lies at a screen position; positions outside give what would be there.</summary>
    public int IndexAt(double screen) => Math.Clamp(Axis.IndexAt(Scroll + (long)Math.Floor(screen) - Start), From, To);

    /// <summary>The scroll position that brings an item into view with the smallest move; the current one when it is already there.</summary>
    public long Reveal(int index)
    {
        if (Fixed || index < From) return Scroll;
        long a = Axis.Offset(index), b = Axis.Offset(index + 1);
        if (a < Scroll) return a;
        if (b <= Scroll + Length) return Scroll;
        // the first item from which everything up to this one fits
        var first = Axis.IndexAt(Math.Max(0, b - Length));
        if (Axis.Offset(first) < b - Length && Axis.Next(first) is var n && n >= 0 && n <= index) first = n;
        return Math.Min(a, Axis.Offset(first));
    }
}
