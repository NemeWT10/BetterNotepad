using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf;

/// <summary>Where a text made by <see cref="ITextLayout"/> stands in a drawing: for the caret and clicks of an editor.</summary>
/// <param name="Text">The piece the text layout gave.</param>
/// <param name="Place">From the measures of the text to those of the drawing (moved, turned, for ornamental text also stretched).</param>
/// <param name="Cut">What of the text can be seen, in the measures of the text; null = all.</param>
/// <param name="Room">The rectangle of the shape the text may stand in, up to its edge, in the measures of the shape.</param>
/// <param name="Shape">From the measures of the shape to those of the drawing.</param>
public readonly record struct TextPlace(IPiece Text, Matrix Place, Rect? Cut, Rect Room, Matrix Shape);

/// <summary>A drawing that may hold text.</summary>
public interface ITextHolder : IPiece
{
    IReadOnlyList<TextPlace> Texts { get; }

    /// <summary>How far the whole drawing is turned around its middle, in degrees.</summary>
    double Angle { get; }
}

/// <summary>A text for a shape nobody wrote into yet: there for the caret, but the shape does not follow its size.</summary>
public interface IOptionalText : IPiece
{
    bool IsThere { get; }
}
