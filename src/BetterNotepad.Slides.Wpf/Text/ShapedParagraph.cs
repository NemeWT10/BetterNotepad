using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

internal enum PieceKind : byte { Text, Tab, Break, Object }

/// <summary>Glyphs drawn in place of one character: the text of a field.</summary>
internal sealed record Substitute(string Text, ushort[] Glyphs, float[] Advances)
{
    public double Width { get; } = Advances.Sum(static a => (double)a);
}

/// <summary>A stretch of a paragraph with one look, one font file and one direction. Measures in points.</summary>
internal sealed class Piece
{
    public int Start, End;
    public PieceKind Kind;
    public required RunLook Look;
    public required FontFace Face;
    /// <summary>The size glyphs are drawn with: smaller for raised text and small capitals.</summary>
    public double Size;
    /// <summary>The size the line counts with.</summary>
    public double Full;
    /// <summary>Glyphs above the line's baseline (+) or below (−).</summary>
    public double Raise;
    public byte Level;
    /// <summary>Chinese, Japanese or Korean characters: they stand upright in vertical text of those languages.</summary>
    public bool Ideographs;
    /// <summary>Emoji, drawn in color.</summary>
    public bool Pictures;
    /// <summary>An equation.</summary>
    public IPiece? Drawing;
    /// <summary>Makes the drawing for the width of its line (equations on lines of their own); <see cref="Drawing"/> is null then.</summary>
    public Func<double, IPiece>? Fit;
    /// <summary>An equation in the text, in the parts a line may end between; <see cref="Drawing"/> is all of it.</summary>
    public IReadOnlyList<MathSegment>? Segments;
    public Substitute? Shown;

    public bool RightToLeft => (Level & 1) != 0;

    /// <summary>The height of a line as a share of the size: the same for every font, except for letters that stand one below the other.</summary>
    public double Single = LineRules.Single;

    public double Natural => Full * Single;

    /// <summary>What of its height a line counts: raised and lowered letters are two thirds as large, however far they are moved.</summary>
    public double Share => Look.Baseline != 0 ? LineRules.RaisedSize : 1;

    /// <summary>The part of <see cref="Natural"/> above the baseline: that of the font's own height.</summary>
    public double Ascent => Drawing?.Baseline ?? LineRules.AscentOf(Face) * Natural;

    public double Descent => Drawing is { } d ? d.Height - d.Baseline : Natural - Ascent;
}

/// <summary>What stands in front of a paragraph, ready to be drawn.</summary>
internal sealed class ShapedBullet
{
    public required Piece[] Pieces { get; init; }
    public required ushort[] Glyphs { get; init; }
    public required float[] Advances { get; init; }
    public required string Text { get; init; }
    public required double Width { get; init; }
}

/// <summary>
/// A paragraph as glyphs with their widths, not yet broken into lines: independent of the width it will get.
/// </summary>
internal sealed class ShapedParagraph
{
    /// <summary>In <see cref="Glyphs"/>: this character belongs to the glyph of the one before (a ligature, the second half of a surrogate pair).</summary>
    public const ushort Joined = 0xFFFF;

    public required TextParagraph Paragraph { get; init; }
    public required ParaLook Look { get; init; }
    public required Piece[] Pieces { get; init; }

    /// <summary>One glyph per character, 0 where nothing is drawn.</summary>
    public required ushort[] Glyphs { get; init; }

    /// <summary>One width per character; tabs get theirs when the line is made.</summary>
    public required float[] Advances { get; init; }

    /// <summary>What a character moves towards the next one on its line; null when nothing is kerned.</summary>
    public float[]? Kerning { get; init; }

    /// <summary>The end of the paragraph: what an empty one is as high as.</summary>
    public required Piece Mark { get; init; }

    public ShapedBullet? Bullet { get; init; }

    /// <summary>Embedding levels of right-to-left text, null when there is none.</summary>
    public byte[]? Levels { get; init; }

    /// <summary>Where a piece begins that is ordered on its own inside a level (<see cref="Directions"/>).</summary>
    public bool[]? Breaks { get; init; }

    /// <summary>Line spacing after what autofit takes off.</summary>
    public required TextSpacing LineSpacing { get; init; }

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

    /// <summary>The piece a character belongs to; the end mark behind the last one.</summary>
    public Piece PieceAt(int offset) => offset >= Text.Length || Pieces.Length == 0 ? Mark : Pieces[PieceIndexAt(offset)];
}

/// <summary>PowerPoint's rules for the height of lines, found out by measuring its own output.</summary>
internal static class LineRules
{
    /// <summary>A single-spaced line is as high as 1.2 times its font size, whatever the font says.</summary>
    public const double Single = 1.2;

    /// <summary>Raised and lowered letters are this much smaller.</summary>
    public const double RaisedSize = 2.0 / 3;

    /// <summary>In lines set wider or much tighter than single, this share of the height is above the baseline.</summary>
    public const double AboveBaseline = 0.75;

    /// <summary>Shapes that grow with their text are saved this much larger than text and insets.</summary>
    public const double GrowFactor = 1034.0 / 1024;

    /// <summary>The width of a glyph: PowerPoint counts in eighths of a point.</summary>
    public static double Advance(FontFace face, ushort glyph, double size) => Math.Floor(face.AdvanceOnSlides(glyph) * size * 8 + 0.5) / 8;

    /// <summary>The way down from letter to letter in stacked text, as a share of the font size: a sixth more than the letters, above them.</summary>
    public static double StackedAdvance(FontFace face) => (face.Ascent + face.Descent) * 7 / 6;

    /// <summary>The share of a line above the baseline: that of the font's ascent in its whole height.</summary>
    public static double AscentOf(FontFace face)
    {
        double a = face.Ascent, d = face.Descent;
        return a + d > 0 ? a / (a + d) : 0.8;
    }
}
