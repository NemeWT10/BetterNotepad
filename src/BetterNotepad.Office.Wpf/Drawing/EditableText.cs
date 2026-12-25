using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf;

/// <summary>How letters look, everything they inherit included.</summary>
public sealed record LetterLook(string Font, double Size, bool Bold, bool Italic, string Underline, bool Strike, Rgba Color, double Baseline = 0);

/// <summary>
/// Laid out text of a shape an editor can work in: it draws as always and answers where the caret, a click or a selection is. In its own
/// measures; <see cref="TextPlace.Place"/> leads to the drawing.
/// </summary>
public interface IEditableText : IPiece
{
    /// <summary>The a:txBody it was made from.</summary>
    XElem Content { get; }

    /// <summary>The caret: a box without width.</summary>
    Rect CaretAt(TextSpot at);

    TextSpot HitTest(Point p);

    /// <summary>A point is on the letters of a line.</summary>
    bool IsOnText(Point p);

    /// <summary>Boxes of a selection, one per line.</summary>
    IReadOnlyList<Rect> BoxesOf(TextSpot from, TextSpot to);

    /// <summary>One line up or down, keeping the distance from the left; null at the end of the text.</summary>
    /// <param name="x">Where the caret stood when the moves began.</param>
    TextSpot? MoveLine(TextSpot from, int lines, double x);

    /// <summary>Start and end of the line a place is in.</summary>
    (TextSpot Start, TextSpot End) LineOf(TextSpot at);

    /// <summary>The looks between two places in order, each with where it ends; for an empty range that of the letter before it.</summary>
    IReadOnlyList<(TextSpot From, TextSpot To, LetterLook Look)> LooksOf(TextSpot from, TextSpot to);

    /// <summary>"l", "ctr", "r"…</summary>
    string AlignOf(int paragraph);
}
