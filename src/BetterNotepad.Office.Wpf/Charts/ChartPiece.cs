using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Office.Wpf.Charts;

/// <summary>
/// A chart at a size: laid out once, on the first drawing, then a frozen picture. The model is let go after that: the parsed values
/// of a long series take far more memory than the lines drawn from them.
/// </summary>
public sealed class ChartPiece : IPiece
{
    private readonly Lazy<DrawingGroup> _drawing;

    /// <param name="format">Shows numbers with their format codes; null = the simple formatter.</param>
    /// <param name="onSlide">As PowerPoint shows charts: no ground and frame of their own accord, distances that follow the size of the text.</param>
    public ChartPiece(ChartModel model, Size sizeInPoints, Theme theme, NumberFormatter? format = null, DrawingLabels? labels = null, bool onSlide = false)
    {
        (Width, Height) = (sizeInPoints.Width, sizeInPoints.Height);
        _drawing = new Lazy<DrawingGroup>(() => ChartRenderer.Render(model, sizeInPoints, theme, format, labels ?? new DrawingLabels(), onSlide));
    }

    public double Width { get; }
    public double Height { get; }
    public double Baseline => Height;

    public void Draw(DrawingContext dc) => dc.DrawDrawing(_drawing.Value);
}
