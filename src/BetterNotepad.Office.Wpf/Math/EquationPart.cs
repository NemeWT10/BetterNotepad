using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>
/// The part of an equation that stands on one line, when the equation did not fit on the rest of a line of text: neighboring
/// segments of it with their distances. The other parts are on the lines around.
/// </summary>
public sealed class EquationPart : IPiece
{
    public EquationPart(IReadOnlyList<MathSegment> segments)
    {
        var list = new (MathSegment Segment, double X)[segments.Count];
        for (var i = 0; i < list.Length; i++)
        {
            // the gap in front counts only between two segments on one line
            if (i > 0) Width += segments[i].SpaceBefore;
            list[i] = (segments[i], Width);
            Width += segments[i].Width;
            Baseline = Math.Max(Baseline, segments[i].Baseline);
        }
        Height = Baseline + segments.Max(s => s.Height - s.Baseline);
        Segments = list;
    }

    /// <summary>The segments with their distance from the left edge of this part.</summary>
    public IReadOnlyList<(MathSegment Segment, double X)> Segments { get; }

    public double Width { get; }
    public double Height { get; }
    public double Baseline { get; }

    public void Draw(DrawingContext dc)
    {
        foreach (var (s, x) in Segments)
        {
            dc.PushTransform(new TranslateTransform(x, Baseline - s.Baseline));
            s.Draw(dc);
            dc.Pop();
        }
    }
}
