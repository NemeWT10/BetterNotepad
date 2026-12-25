using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

internal enum PieceKind : byte { Text, Tab, Break, Object, Hidden }

/// <summary>Glyphs drawn in place of one character or field result: a note number, a page number.</summary>
internal sealed record Substitute(string Text, ushort[] Glyphs, float[] Advances)
{
    public double Width { get; } = Advances.Sum(a => (double)a);
}

/// <summary>A stretch of a paragraph with one format, one font file and one direction. Measures in points.</summary>
internal sealed class Piece
{
    public int Start, End;
    public PieceKind Kind;
    public required RunFormat Format;
    public required FontFace Face;
    /// <summary>Size the glyphs are drawn with (smaller for superscript and small capitals).</summary>
    public double Size;
    /// <summary>Glyphs above the line's baseline (+) or below (−).</summary>
    public double Raise;
    /// <summary>What the stretch needs above and below the baseline.</summary>
    public double Ascent, Descent;
    public byte Level;
    public IPiece? Drawing;
    /// <summary>Makes the drawing for the width of its line (equations on lines of their own); <see cref="Drawing"/> is null then.</summary>
    public Func<double, IPiece>? Fit;
    /// <summary>An equation in the text, in the parts a line may end between; <see cref="Drawing"/> is all of it.</summary>
    public IReadOnlyList<MathSegment>? Segments;
    public Substitute? Shown;

    public bool RightToLeft => (Level & 1) != 0;
}

/// <summary>
/// A paragraph as glyphs with their widths, not yet broken into lines: independent of the width it will get, so it is kept as
/// long as the paragraph instance lives and its number or fields do not change.
/// </summary>
internal sealed class ShapedText
{
    /// <summary>In <see cref="Glyphs"/>: this character belongs to the glyph of the one before (a ligature, the second half of a surrogate pair).</summary>
    public const ushort Joined = 0xFFFF;

    public required Paragraph Paragraph { get; init; }
    public required ParaFormat Format { get; init; }
    public required TableContext? Table { get; init; }
    public required Piece[] Pieces { get; init; }

    /// <summary>One glyph per character, 0 where nothing is drawn.</summary>
    public required ushort[] Glyphs { get; init; }

    /// <summary>One width per character; tabs get theirs when the line is made.</summary>
    public required float[] Advances { get; init; }

    /// <summary>The paragraph mark: what an empty paragraph is as high as.</summary>
    public required Piece Mark { get; init; }

    public ShapedLabel? Label { get; init; }

    /// <summary>Holds right-to-left text: lines have to be put in visual order.</summary>
    public bool Bidi { get; init; }
    public byte[]? Levels { get; init; }

    /// <summary>Null = the words of this paragraph stay whole.</summary>
    public HyphenRules? Hyphens { get; init; }

    /// <summary>The lines at the width (and grid) asked for last; most paragraphs only ever see one.</summary>
    internal (double Width, double Pitch, Line[] Lines)? Broken;

    public string Text => Paragraph.Text;

    public int PieceIndexAt(int offset)
    {
        int lo = 0, hi = Pieces.Length - 1;
        while (lo < hi)
        {
            var mid = (lo + hi) / 2;
            if (Pieces[mid].End > offset) hi = mid;
            else lo = mid + 1;
        }
        return lo;
    }

}

/// <summary>A list number or bullet ready to be drawn in front of the first line.</summary>
internal sealed class ShapedLabel
{
    public required string Text { get; init; }
    public required Piece[] Pieces { get; init; }
    public required ushort[] Glyphs { get; init; }
    public required float[] Advances { get; init; }
    public required double Width { get; init; }
    public required NumberLevel Level { get; init; }
}

/// <summary>Where a tab character ended up in a line.</summary>
internal readonly record struct TabPlace(int Offset, float Width, string? Leader);

/// <summary>A stretch of a line in one direction, in the order seen from left to right.</summary>
internal readonly record struct VisualRun(int Start, int End, double Left, double Width, bool RightToLeft);

/// <summary>One line of a paragraph: which characters, how high, how the spaces were stretched. Horizontal places are relative to the column.</summary>
internal sealed class Line
{
    public int Start, End;
    /// <summary>End of what is seen: trailing spaces, the break and the paragraph mark come after it.</summary>
    public int TextEnd;
    public int CaretEnd;
    public bool First, Last;
    public double Left, Width;
    /// <summary>The line's height with its spacing; <see cref="Ascent"/> = from its top to the baseline.</summary>
    public double Height, Ascent;
    /// <summary>What must fit on the page: the extra space under a line with multiple spacing may hang over the end.</summary>
    public double Needed;
    /// <summary>Added to every space (negative = squeezed) from <see cref="StretchFrom"/> to <see cref="TextEnd"/>.</summary>
    public double SpaceAdd;
    public int StretchFrom;
    /// <summary>Added to every character (distributed text).</summary>
    public double CharAdd;
    public double LabelLeft;
    public TabPlace[] Tabs = [];
    public VisualRun[]? Runs;
    /// <summary>The equation at <see cref="FittedAt"/> as it is drawn here: made for the width of its own line, or only its first part.</summary>
    public IPiece? Fitted;
    public int FittedAt = -1;
    /// <summary>The line begins with the rest of the equation the line before ended in, from this segment on (0 = it does not).</summary>
    public int LeadFrom;
    public IPiece? Lead;
    /// <summary>The next line has to begin with this segment of the equation.</summary>
    public int NextLead;
    public double LeadWidth => Lead?.Width ?? 0;
    /// <summary>A word was cut because it is longer than the line.</summary>
    public bool Cut;
    /// <summary>The line ends inside a word, at an optional hyphen or where the word may be divided: a hyphen shows there.</summary>
    public bool Hyphen;
    /// <summary>Kerning between the last letter and that hyphen.</summary>
    public double HyphenShift;
    /// <summary>How many hyphenated lines end with this one, one after the other.</summary>
    public int HyphensInRow;
    /// <summary>The edges a hyphenated line was made between: at the end of a page it may have to be made again.</summary>
    public Tuple<double, double>? Edges;
    /// <summary>The break character that ended the line ('\n', '\f' = page, '\v' = column), '\0' when it was wrapped.</summary>
    public char Break;
    /// <summary>The next line stands beside this one (text on both sides of a drawing).</summary>
    public bool SameRow;

    /// <summary>What is drawn for a piece that is an object, null for text.</summary>
    public IPiece? DrawingOf(Piece p) => FittedAt == p.Start && FittedAt >= 0 ? Fitted : p.Drawing;

    /// <summary>Width of one character as it stands in this line.</summary>
    public double AdvanceOf(ShapedText t, int i)
    {
        var c = t.Text[i];
        if (c == Paragraph.Tab && Tabs.Length > 0)
        {
            foreach (var tab in Tabs)
                if (tab.Offset == i) return tab.Width;
            return 0;
        }
        double a = t.Advances[i];
        if (c == Paragraph.Object && Tabs.Length > 0)
            foreach (var tab in Tabs)
                if (tab.Offset == i) return tab.Width;
        if (i >= StretchFrom && i < TextEnd)
        {
            if (c == ' ') a += SpaceAdd;
            if (CharAdd != 0 && i < TextEnd - 1 && t.Glyphs[i] != ShapedText.Joined) a += CharAdd;
        }
        return a;
    }

    private double Sum(ShapedText t, int from, int to)
    {
        var x = 0.0;
        for (var i = from; i < to; i++) x += AdvanceOf(t, i);
        return x;
    }

    public double XOf(ShapedText t, int offset)
    {
        offset = Math.Clamp(offset, Start, End);
        if (Runs is null) return Left + LeadWidth + Sum(t, Start, offset);
        VisualRun? last = null;
        foreach (var r in Runs)
        {
            if (offset >= r.Start && offset < r.End)
                return r.RightToLeft ? r.Left + r.Width - Sum(t, r.Start, offset) : r.Left + Sum(t, r.Start, offset);
            if (offset == r.End) last = r;
        }
        return last is { } l ? l.RightToLeft ? l.Left : l.Left + l.Width : Left;
    }

    public int CharacterAt(ShapedText t, double x)
    {
        foreach (var r in Runs ?? [new VisualRun(Start, End, Left + LeadWidth, double.PositiveInfinity, false)])
        {
            if (x < r.Left || x >= r.Left + r.Width) continue;
            var at = r.RightToLeft ? r.Left + r.Width : r.Left;
            for (var i = r.Start; i < r.End; i++)
            {
                var a = AdvanceOf(t, i);
                if (r.RightToLeft ? x >= at - a : x < at + a) return i < TextEnd || x < Left + Width + a ? i : -1;
                at += r.RightToLeft ? -a : a;
            }
        }
        return -1;
    }

    public int OffsetAt(ShapedText t, double x)
    {
        if (Runs is null)
        {
            var at = Left + LeadWidth;
            for (var i = Start; i < CaretEnd; i++)
            {
                var a = AdvanceOf(t, i);
                if (x < at + a / 2) return i;
                at += a;
            }
            return CaretEnd;
        }
        int best = Start;
        var distance = double.PositiveInfinity;
        for (var i = Start; i <= CaretEnd; i++)
            if (Math.Abs(XOf(t, i) - x) is var d && d < distance) (best, distance) = (i, d);
        return best;
    }

    public (double Ascent, double Descent) CaretExtent(ShapedText t, int offset)
    {
        // the caret looks like the character before it (what typing continues), at the start of a line like the one after it
        var at = offset > Start && offset > 0 ? offset - 1 : offset;
        var p = t.Pieces.Length == 0 || at >= t.Text.Length ? t.Mark : t.Pieces[t.PieceIndexAt(at)];
        if (p.Kind is PieceKind.Object or PieceKind.Break && at + 1 < t.Text.Length && at + 1 < End) p = t.Pieces[t.PieceIndexAt(at + 1)];
        double size = p.Size, asc = p.Face.Ascent * size + p.Raise, desc = p.Face.Descent * size - p.Raise;
        return (Math.Min(asc, Math.Max(Ascent, asc / 2)), Math.Min(desc, Math.Max(Height - Ascent, desc / 2)));
    }

    public IEnumerable<(double Left, double Right)> Cover(ShapedText t, int from, int to)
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
