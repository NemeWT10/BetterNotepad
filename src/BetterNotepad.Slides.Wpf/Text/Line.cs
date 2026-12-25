using System.Collections.Concurrent;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Where a tab character ended up in a line.</summary>
internal readonly record struct TabPlace(int Offset, float Width);

/// <summary>A stretch of a line in one direction, in the order seen from left to right.</summary>
internal readonly record struct VisualRun(int Start, int End, double Left, double Width, bool RightToLeft);

/// <summary>
/// One line of a paragraph: which characters, how high, how the spaces were stretched. Places are relative to the left edge of the
/// column and the top of the line, so the line stays valid when the text around it changes.
/// </summary>
internal sealed class Line
{
    public int Start, End;
    /// <summary>End of what is seen: trailing spaces and the break come after it.</summary>
    public int TextEnd;
    /// <summary>The last place of the caret in this line.</summary>
    public int CaretEnd;
    public bool First, Last;
    /// <summary>The line was ended by a break character, not by wrapping.</summary>
    public bool Broken;
    /// <summary>The line ends inside a word at a soft hyphen, which shows then.</summary>
    public bool Hyphen;
    public double Left, Width;
    public double BulletLeft;

    /// <summary>The height with its line spacing and where the baseline is in it.</summary>
    public double Height, Baseline;
    /// <summary>The height without line spacing, and the part of it below the baseline.</summary>
    public double Natural, Descent;

    /// <summary>Added to every space from <see cref="StretchFrom"/> to <see cref="TextEnd"/>.</summary>
    public double SpaceAdd;
    public int StretchFrom;
    /// <summary>Added to every character (distributed text).</summary>
    public double CharAdd;
    public TabPlace[] Tabs = [];
    public VisualRun[]? Runs;
    /// <summary>The equation at <see cref="FittedAt"/>, made for the width of its own line, or only its first part.</summary>
    public IPiece? Fitted;
    public int FittedAt = -1;
    /// <summary>The rest of the equation the line before ended in, at the beginning of this one.</summary>
    public IPiece? Lead;
    /// <summary>The next line begins with this segment of the equation at the end of this one; 0 = it does not.</summary>
    public int NextLead;

    private ConcurrentDictionary<int, DrawingGroup>? _painted;

    /// <summary>Letters with effects as they were painted, the start of their baseline at (0, 0), kept by their first character: soft edges cost time.</summary>
    public DrawingGroup Painted(int from, Func<DrawingGroup> paint)
    {
        var all = _painted ?? Interlocked.CompareExchange(ref _painted, new ConcurrentDictionary<int, DrawingGroup>(), null) ?? _painted;
        return all.GetOrAdd(from, static (_, make) => make(), paint);
    }

    private double Origin => Left + (Lead?.Width ?? 0);

    /// <summary>Where the text of a shape ends when this is its last line: the spacing below it does not count.</summary>
    public double Bottom => Baseline + Descent;

    public IPiece? DrawingOf(Piece p) => FittedAt >= 0 && FittedAt == p.Start ? Fitted : p.Drawing;

    /// <summary>Width of one character as it stands in this line.</summary>
    public double AdvanceOf(ShapedParagraph t, int i)
    {
        var c = t.Text[i];
        if (Tabs.Length > 0 && c is TextParagraph.Tab or TextParagraph.Object)
            foreach (var tab in Tabs)
                if (tab.Offset == i) return tab.Width;
        if (c == TextParagraph.Tab) return 0;
        double a = t.Advances[i];
        if (t.Kerning is { } kerning && i + 1 < End) a += kerning[i];
        if (i < StretchFrom || i >= TextEnd) return a;
        if (SpaceAdd != 0 && c is ' ' or '\u00A0') a += SpaceAdd;
        if (CharAdd != 0 && i < TextEnd - 1 && t.Glyphs[i] != ShapedParagraph.Joined) a += CharAdd;
        return a;
    }

    public double Sum(ShapedParagraph t, int from, int to)
    {
        var x = 0.0;
        for (var i = from; i < to; i++) x += AdvanceOf(t, i);
        return x;
    }

    /// <summary>Where the caret stands before a character.</summary>
    public double XOf(ShapedParagraph t, int offset)
    {
        offset = Math.Clamp(offset, Start, End);
        if (Runs is null) return Origin + Sum(t, Start, offset);
        VisualRun? last = null;
        foreach (var r in Runs)
        {
            if (offset >= r.Start && offset < r.End) return r.RightToLeft ? r.Left + r.Width - Sum(t, r.Start, offset) : r.Left + Sum(t, r.Start, offset);
            if (offset == r.End) last = r;
        }
        return last is { } l ? l.RightToLeft ? l.Left : l.Left + l.Width : t.Look.RightToLeft ? Left + Width : Left;
    }

    /// <summary>The place of the caret nearest to an x.</summary>
    public int OffsetAt(ShapedParagraph t, double x)
    {
        if (Runs is null)
        {
            var at = Origin;
            for (var i = Start; i < CaretEnd;)
            {
                var next = Math.Min(CaretEnd, BreakRules.NextCharacter(t.Text, i));
                var a = Sum(t, i, next);
                if (x < at + a / 2) return i;
                at += a;
                i = next;
            }
            return CaretEnd;
        }
        var best = Start;
        var distance = double.PositiveInfinity;
        for (var i = Start; ; i = Math.Min(CaretEnd, BreakRules.NextCharacter(t.Text, i)))
        {
            if (Math.Abs(XOf(t, i) - x) is var d && d < distance) (best, distance) = (i, d);
            if (i >= CaretEnd) return best;
        }
    }

    /// <summary>The stretches some characters cover, one per direction.</summary>
    public IEnumerable<(double Left, double Right)> Cover(ShapedParagraph t, int from, int to)
    {
        if (from >= to) yield break;
        if (Runs is null)
        {
            var a = XOf(t, from);
            yield return (a, a + Sum(t, from, to));
            yield break;
        }
        foreach (var r in Runs)
        {
            int f = Math.Max(from, r.Start), e = Math.Min(to, r.End);
            if (f >= e) continue;
            double before = Sum(t, r.Start, f), inside = Sum(t, f, e);
            yield return r.RightToLeft ? (r.Left + r.Width - before - inside, r.Left + r.Width - before) : (r.Left + before, r.Left + before + inside);
        }
    }
}
