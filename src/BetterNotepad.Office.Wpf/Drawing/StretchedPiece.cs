using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>Text stretched until its letters fill a rectangle (WordArt).</summary>
internal sealed class StretchedPiece(IPiece inner, double width, double height) : IPiece
{
    private DrawingGroup? _letters;

    public double Width => width;
    public double Height => height;
    public double Baseline => height;

    /// <summary>The text itself.</summary>
    public IPiece Inner => inner;

    /// <summary>From the text to where its letters are drawn; null = there are none.</summary>
    public Matrix? Stretch
    {
        get
        {
            if (_letters is null)
            {
                var g = new DrawingGroup();
                using (var into = g.Open()) inner.Draw(into);
                g.Freeze();
                _letters = g;
            }
            var ink = _letters.Bounds;
            if (ink.IsEmpty || ink.Width < 0.1 || ink.Height < 0.1) return null;
            return new Matrix(width / ink.Width, 0, 0, height / ink.Height, -ink.X * width / ink.Width, -ink.Y * height / ink.Height);
        }
    }

    public void Draw(DrawingContext dc)
    {
        if (Stretch is not { } m) return;
        dc.PushTransform(new MatrixTransform(m));
        dc.DrawDrawing(_letters);
        dc.Pop();
    }
}
