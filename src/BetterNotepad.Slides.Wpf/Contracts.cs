using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

// The seams between the parts of this library. Text layout knows nothing of slides, drawing nothing of editing; the canvas, the
// thumbnails, the show with its animations, printing and PDF all draw through the same scene. All measures are points; whoever draws
// sets the transform to pixels.
namespace BetterNotepad.Slides.Wpf;

// ───────────── text (Text/) ─────────────

/// <summary>A place in laid out text. <paramref name="AtLineEnd"/>: where a line ends by wrapping, the caret stands at its end, not at the start of the next.</summary>
public readonly record struct TextPoint(int Paragraph, int Offset, bool AtLineEnd = false);

/// <summary>One text to be laid out.</summary>
/// <param name="Styles">Keep results per (paragraph, styles, width): both are the same objects as long as nothing about them changed.</param>
/// <param name="Room">The text rectangle of the shape or cell, insets not yet taken off. An infinite height = as high as it gets.</param>
public sealed record TextRequest(TextBody Body, TextStyles Styles, BodyLook Look, Size Room)
{
    /// <summary>Pictures of bullets are read from here.</summary>
    public required OfficePackage Package { get; init; }
    public required string Part { get; init; }
    /// <summary>What a slide number shows; null on layouts and masters.</summary>
    public int? SlideNumber { get; init; }
    /// <summary>The moment dates show.</summary>
    public DateTime Now { get; init; }
    /// <summary>Another scale than the saved one, for trying out what fits; null = that of <see cref="BodyLook.FontScale"/>.</summary>
    public (double FontScale, double SpacingReduction)? Fit { get; init; }
    /// <summary>Degrees the shape itself is turned by, with its groups: text that stays upright turns back by them.</summary>
    public double ShapeRotation { get; init; }
    /// <summary>A title: PowerPoint makes it smaller by one step only (<see cref="ITextLayouter.FindFit"/>).</summary>
    public bool IsTitle { get; init; }
    /// <summary>Empty places of equations show as dotted boxes: only while the slide is edited. They take the same room without them.</summary>
    public bool ShowsEmptyMath { get; init; }
    /// <summary>For text that is bent afterwards: the box its letters end up in. Gradients, patterns and pictures of letters are made for it, in its measures.</summary>
    public Rect? PaintBox { get; init; }
}

public interface ITextLayouter
{
    /// <summary>Any thread; the result can be drawn on any thread.</summary>
    ITextFlow Layout(TextRequest request);

    /// <summary>The scale with which the text fits its room, in PowerPoint's steps; (1, 0) when it fits as it is.</summary>
    (double FontScale, double SpacingReduction) FindFit(TextRequest request);
}

/// <summary>A line of laid out text. <see cref="Box"/> in the flow's measures.</summary>
public interface ITextLine
{
    int Paragraph { get; }
    /// <summary>First character and one past the last.</summary>
    int Start { get; }
    int End { get; }
    Rect Box { get; }
    /// <summary>From the top of <see cref="Box"/>.</summary>
    double Baseline { get; }
}

/// <summary>
/// Laid out text of a shape, cell or notes page. (0, 0) is the upper left corner of the room; turned text (vertical, upright) is already
/// turned in what it draws and answers. The caret, selection and hit tests all speak of <see cref="TextPoint"/>.
/// </summary>
public interface ITextFlow : IPiece
{
    /// <summary>
    /// The smallest height the room needs for all lines, insets included: what a table row gets. PowerPoint saves shapes that grow with
    /// their text a little higher (<see cref="Typesetting.LineRules.GrowFactor"/>). In vertical text the length of the longest line.
    /// </summary>
    double NeededHeight { get; }

    /// <summary>The same for the width, for text that does not wrap. Shapes with vertical text grow in this direction.</summary>
    double NeededWidth { get; }

    /// <summary>Text sticks out of the room.</summary>
    bool Overflows { get; }

    IReadOnlyList<ITextLine> Lines { get; }

    /// <summary>The caret: a thin upright (in vertical text lying) box.</summary>
    Rect CaretAt(TextPoint at);

    TextPoint HitTest(Point p);

    /// <summary>Boxes of a selection, one per line and direction.</summary>
    IReadOnlyList<Rect> BoxesOf(TextPoint from, TextPoint to);

    /// <summary>One line up or down, keeping the distance from the left; null at the end of the text.</summary>
    /// <param name="x">Where the caret stood when the moves began: the left of its box, in vertical text the top.</param>
    TextPoint? MoveLine(TextPoint from, int lines, double x);

    /// <summary>Only some paragraphs with their bullets: text that is animated paragraph by paragraph.</summary>
    void Draw(DrawingContext dc, int firstParagraph, int lastParagraph);

    Rect BoxOf(int firstParagraph, int lastParagraph);
}

// ───────────── drawing (Rendering/) ─────────────

public enum SceneUse { Edit, Thumbnail, Show, Print }

public sealed record SceneOptions(SceneUse Use)
{
    /// <summary>Device pixels per point, for the sharpness of pictures.</summary>
    public double PixelsPerPoint { get; init; } = 2;
    /// <summary>Null = the slide's own from its place.</summary>
    public int? SlideNumber { get; init; }
    public DateTime Now { get; init; } = DateTime.Now;
    /// <summary>Empty placeholders show their prompt (only on the canvas).</summary>
    public bool Prompts { get; init; }
    /// <summary>Printing with a white background.</summary>
    public bool NoBackground { get; init; }
    /// <summary>Pictures are decoded at once, on the thread that draws.</summary>
    public bool DecodeInPlace { get; init; }
}

/// <summary>Turns pages into scenes. One per open presentation; keeps what did not change between versions of a page.</summary>
public interface ISlideRenderer
{
    /// <summary>Any thread. Never throws for odd content: what cannot be drawn becomes an outlined box of the right size.</summary>
    ISlideScene Create(Presentation presentation, SlidePage page, SceneOptions options);

    /// <summary>Forgets decoded pictures and cached layouts (the tab was hidden).</summary>
    void Release();

    /// <summary>Forgets what was made for one purpose: the show is over, nobody needs slides as sharp as the big screen any more.</summary>
    void Release(SceneUse use)
    {
    }
}

/// <summary>A page ready to be drawn; its size is the slide's in points. <see cref="IPiece.Draw"/> paints everything from back to front.</summary>
public interface ISlideScene : IPiece
{
    SlidePage Page { get; }

    /// <summary>The background with the shapes of master and layout behind the page's own.</summary>
    IPiece Backdrop { get; }

    /// <summary>The page's own shapes from back to front; members of groups are in <see cref="IShapePiece.Children"/>.</summary>
    IReadOnlyList<IShapePiece> Shapes { get; }

    /// <summary>A shape anywhere, also in groups.</summary>
    IShapePiece? Find(int shape);

    /// <summary>Pictures are still being decoded; <see cref="Ready"/> comes on the UI thread when they are there and the scene should be drawn again.</summary>
    bool IsLoading { get; }

    event Action? Ready;
}

/// <summary>
/// A shape of a scene. Its own measures: (0, 0) … (<see cref="IPiece.Width"/>, <see cref="IPiece.Height"/>) is the box before turning and mirroring;
/// <see cref="ToPage"/> leads to the page. <see cref="IPiece.Draw"/> paints in its own measures, everything included.
/// </summary>
public interface IShapePiece : IPiece
{
    Shape Shape { get; }

    /// <summary>Turn, mirroring and place, with those of the groups around.</summary>
    Matrix ToPage { get; }

    /// <summary>What it covers on the page: with line, arrow heads, shadow and text that sticks out.</summary>
    Rect Bounds { get; }

    /// <summary>For hit tests, in its own measures: the filled area, or a line's stroke.</summary>
    Geometry Outline { get; }

    /// <summary>Clicks inside count although nothing is filled (it has text or a picture).</summary>
    bool IsSolid { get; }

    /// <summary>Null without text and for tables.</summary>
    ITextFlow? Text { get; }

    /// <summary>From the text's measures to the shape's.</summary>
    Matrix TextToShape { get; }

    /// <summary>The place of a table's cell in the table's measures, and its text; null for other shapes. Rows are as high as their text needs.</summary>
    ITablePiece? Table { get; }

    IReadOnlyList<IShapePiece> Children { get; }

    /// <summary>Fill, line, picture, chart… without the text, for text that is animated for itself.</summary>
    void DrawWithoutText(DrawingContext dc);
}

/// <summary>What a table's piece knows besides: real heights of the rows and the text of each cell.</summary>
public interface ITablePiece
{
    /// <summary>Points; at least those of the file.</summary>
    IReadOnlyList<double> RowHeights { get; }
    IReadOnlyList<double> ColumnWidths { get; }
    /// <summary>The whole box of a merged cell for any of its places.</summary>
    Rect CellBox(int row, int column);
    ITextFlow CellText(int row, int column);
    (int Row, int Column)? HitTest(Point p);
}
