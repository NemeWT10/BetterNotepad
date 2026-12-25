using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf;

/// <summary>
/// Something ready to be drawn that a page or sheet places as a box: a picture, a shape, a chart, an equation. All measures are
/// points; <see cref="Draw"/> paints with the box's top left corner at (0, 0) — the caller sets the transform (position, zoom,
/// points to pixels). Made off the UI thread or on it; frozen content only, so a page can be recorded in the background.
/// </summary>
public interface IPiece
{
    double Width { get; }

    double Height { get; }

    /// <summary>Distance from the top to the text baseline (the bottom for pictures).</summary>
    double Baseline { get; }

    void Draw(DrawingContext dc);
}

/// <summary>Where a drawing comes from: relationship ids inside it belong to <see cref="Part"/>, colors to the theme.</summary>
public sealed record DrawingScope(OfficePackage Package, string Part, Theme Theme)
{
    /// <summary>Lays out the text inside shapes (Word paragraphs or DrawingML text); null = shapes stay without text.</summary>
    public ITextLayout? Text { get; init; }

    /// <summary>Text that does not fit into its shape is not cut, and ornamental text stands in plain lines: while somebody writes it.</summary>
    public bool ShowsAllText { get; init; }
}

/// <summary>Lays out the text of a shape: w:txbxContent in Word, a:txBody elsewhere.</summary>
public interface ITextLayout
{
    /// <summary>The text in lines of at most <paramref name="width"/> points; its height tells the caller whether a shape has to grow.</summary>
    IPiece Layout(XElem content, double width, Rgba? defaultColor);

    /// <summary>The same for a layout that wants to know more of the shape. Null = nothing stands in it.</summary>
    IPiece? LayoutIn(TextRoom room) => room.Content is { } c ? Layout(c, room.Width, room.Color) : null;
}

/// <summary>The room for text in a shape, in the direction of its lines.</summary>
/// <param name="Shape">The element of the shape (wps:wsp, v:textbox).</param>
/// <param name="Content">Its text, null when it has none (yet).</param>
/// <param name="WholeLines">A line that does not fit into the height is left out completely.</param>
/// <param name="Wraps">False = lines end only where the text says so.</param>
public readonly record struct TextRoom(XElem Shape, XElem? Content, double Width, double Height, bool WholeLines, bool Wraps, Rgba? Color);

/// <summary>Turns DrawingML / VML elements into pieces. One instance per document; decoded pictures are cached weakly.</summary>
public interface IDrawingFactory
{
    /// <summary>
    /// <paramref name="element"/>: w:drawing's a:graphic, w:pict, w:object, xdr:pic / xdr:sp / xdr:graphicFrame / xdr:grpSp.
    /// Never throws for odd content: what cannot be drawn becomes an outlined placeholder of the right size.
    /// </summary>
    IPiece Create(XElem element, Size sizeInPoints, DrawingScope scope);
}

/// <summary>Turns m:oMath into a piece.</summary>
public interface IMathFactory
{
    /// <param name="math">m:oMath or m:oMathPara.</param>
    /// <param name="fontSize">Points.</param>
    /// <param name="display">On a line of its own (large operators, limits above and below).</param>
    /// <param name="maxWidth">Longer equations break at operators; infinity = never.</param>
    IPiece Create(XElem math, double fontSize, Color color, bool display, double maxWidth);
}
