using System.Windows;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

internal enum FillEnd { Finished, Full, PageBreak, ColumnBreak }

/// <summary>Why and where filling stopped. <paramref name="Forced"/>: nothing has to be taken back; <paramref name="CanBreak"/>: a break right here is allowed.</summary>
internal readonly record struct Ended(FlowPos Next, bool Forced, FillEnd End, bool CanBreak = true);

/// <summary>Something standing in a filled area; <see cref="Top"/> from the area's top.</summary>
internal abstract class Placed
{
    public required int Block { get; init; }
    public double Top { get; set; }
    public double Height { get; set; }
}

internal readonly record struct PlacedLine(Line Line, double Top);

internal sealed class PlacedParagraph : Placed
{
    public required ShapedText Text { get; init; }
    public required double Width { get; init; }
    public List<PlacedLine> Lines { get; } = [];
    /// <summary>Borders of the paragraph as they are drawn here (null = none on that side).</summary>
    public WBorder? BorderTop, BorderBottom, BorderBetween;
    /// <summary>Room down to the next paragraph when both stand in one box: side borders and shading go on through it.</summary>
    public double JoinedBelow;
    public bool JoinsAbove;
    /// <summary>Takes no room: there for the caret, but not for clicks.</summary>
    public bool Collapsed;
    public bool HasStart => Lines.Count == 0 || Lines[0].Line.First;
    public bool HasEnd => Lines.Count == 0 || Lines[^1].Line.Last;
}

internal sealed class PlacedTable : Placed
{
    public required TablePlan Plan { get; init; }
    public required double Left { get; init; }
    public List<PlacedRow> Rows { get; } = [];
    public bool Floating { get; init; }
}

internal sealed class PlacedRow
{
    public required int Row { get; init; }
    /// <summary>From the table's top.</summary>
    public double Top;
    public double Height;
    /// <summary>Thickness of the borders above (part of the height) and, for the last row here, below.</summary>
    public double BorderTop, BorderBottom;
    public bool Repeated, HasStart = true, HasEnd = true;
    public List<PlacedCell> Cells { get; } = [];
}

internal sealed class PlacedCell
{
    /// <summary>The cell the text belongs to: for merged ones the top one, also on further pages.</summary>
    public required PlanCell Cell { get; init; }
    public required FillResult Content { get; set; }
    /// <summary>Where the content begins: not at the start when the cell goes on from the page before.</summary>
    public FlowPos Start { get; init; } = FlowPos.Start;
    /// <summary>From the row's top to the content (border, margin, vertical alignment).</summary>
    public double ContentTop;
    /// <summary>Text turned by 90 or 270 degrees; the content is laid out unturned.</summary>
    public int Turn;
}

/// <summary>A drawing next to the text, relative to the filled area.</summary>
internal sealed class PlacedFloat
{
    public required DrawingObject Object { get; init; }
    public required DrawingPlace Place { get; init; }
    public required IPiece Piece { get; init; }
    public required int Block { get; init; }
    public required int Offset { get; init; }
    public Rect Bounds;
    public Point Origin;
}

/// <summary>Text or a table standing outside of the flow (w:framePr, w:tblpPr), relative to the filled area.</summary>
internal sealed class PlacedFrame
{
    public required FillResult Content { get; init; }
    public required int Block { get; init; }
    public Rect Bounds;
}

/// <summary>A filled area: what stands where in it and where the flow goes on.</summary>
internal sealed class FillResult
{
    public List<Placed> Items { get; } = [];
    public List<PlacedFloat> Floats { get; } = [];
    public List<PlacedFrame> Frames { get; } = [];
    /// <summary>Footnotes referred to in it, in order.</summary>
    public List<int> Notes { get; } = [];
    public required double Width { get; init; }
    public double Height;
    /// <summary>The space after the last paragraph, when it ends here; not part of <see cref="Height"/>.</summary>
    public double SpaceBelow;
    /// <summary>The part of <see cref="Height"/> that notes may stand on.</summary>
    public double Overhang;
    /// <summary>Null when everything was placed.</summary>
    public FlowPos? Next;
    public FillEnd End;
    /// <summary>Everything that text keeps out of, given and found while filling.</summary>
    public List<Obstacle> Obstacles { get; } = [];
    /// <summary>The last paragraph, when the area was filled completely: the spacing of what follows depends on it.</summary>
    public ParaFormat? Last;
    /// <summary>Broken where no break is allowed because everything on the page hangs together: no good for balancing columns.</summary>
    public bool Torn;
    public bool IsEmpty => Items.Count == 0 && Frames.Count == 0;
}

/// <summary>An area text keeps out of, relative to the filled area. <paramref name="Source"/> tells two of them apart (the drawing, table or frame).</summary>
internal sealed record Obstacle(Rect Area, string Wrap, string Side, Point[]? Outline, Rect Box, object Source)
{
    /// <summary>The block it hangs on, when it was found in this filling; −1 = known before.</summary>
    public int Block { get; init; } = -1;
    public int Offset { get; init; }
}

/// <summary>Paper and margins of a page in points, for placing drawings relative to them.</summary>
internal sealed record PageFrame(double Width, double Height, double Left, double Top, double Right, double Bottom, bool Even)
{
    public double MarginWidth => Width - Left - Right;
    public double MarginHeight => Height - Top - Bottom;
}

/// <summary>What may be asked while an area of the body is filled: how much room the notes of a reference need below the text.</summary>
internal interface INoteRoom
{
    /// <summary>Height of the notes area when these notes are added to what it holds; <paramref name="least"/>: only the beginning of the last one.</summary>
    double HeightWith(IReadOnlyList<int> notes, bool least);
}

/// <summary>How an area is to be filled.</summary>
internal sealed class FillArea
{
    public required double Width { get; init; }
    public double Height { get; init; } = double.PositiveInfinity;
    /// <summary>The flow stops before this block (the end of a section).</summary>
    public int EndBlock { get; init; } = int.MaxValue;
    /// <summary>Something else stands above in the same column, so nothing has to be forced into it.</summary>
    public bool Below { get; init; }
    /// <summary>A further column of the page: a line whose notes do not fit goes to the next page rather than into it.</summary>
    public bool Further { get; init; }
    /// <summary>The space before the first paragraph counts (start of the document, cells, headers).</summary>
    public bool KeepTopSpace { get; init; }
    public Grid Grid { get; init; }
    public INoteRoom? Notes { get; init; }
    /// <summary>Place of the area on the page, for drawings placed relative to the page.</summary>
    public Point Origin { get; init; }
    public PageFrame? Page { get; init; }
    /// <summary>Drawings already known on this page, relative to the area.</summary>
    public IReadOnlyList<Obstacle> Obstacles { get; init; } = [];
    /// <summary>Drawings, frames and tables that do not belong on this page although their place in the text would fit.</summary>
    public IReadOnlySet<object>? Away { get; init; }
    /// <summary>Page and column breaks end the area (only in the body).</summary>
    public bool Breaks { get; init; }
    /// <summary>The inside of a text frame: its paragraphs are not taken out of the flow again.</summary>
    public bool InFrame { get; init; }
    public bool InCell { get; init; }
    /// <summary>The table style of the cell being filled.</summary>
    public TableContext? Table { get; init; }
    /// <summary>Which story a block belongs to, when the blocks come from several (all endnotes in one flow).</summary>
    public Func<int, Story>? StoryOf { get; init; }
    /// <summary>The paragraph above the area's first one, across a section break: only the space before the first one that goes beyond the space after this one is added.</summary>
    public ParaFormat? Above { get; init; }
}
