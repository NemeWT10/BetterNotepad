using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// One page: everything visible on it with its place in points from the page's top left corner. Immutable and shared between
/// versions of the layout, so a page an edit did not touch stays the same instance (or at least keeps its <see cref="Picture"/>).
/// </summary>
public sealed class PageLayout
{
    /// <summary>0-based place in the document.</summary>
    public required int Index { get; init; }

    /// <summary>The number shown by a PAGE field, and as text in the section's number format.</summary>
    public required int Number { get; init; }
    public required string NumberText { get; init; }

    /// <summary>Paper size in points.</summary>
    public required double Width { get; init; }
    public required double Height { get; init; }

    /// <summary>The section the page starts with (its paper, margins, headers).</summary>
    public required SectionProps Section { get; init; }
    public required int SectionIndex { get; init; }

    /// <summary>Between the margins, after a tall header or footer pushed it.</summary>
    public required Rect Body { get; init; }

    /// <summary>Text columns, left to right in reading order (several groups when a continuous section changes them).</summary>
    public IReadOnlyList<Rect> Columns { get; init; } = [];

    /// <summary>Where a header / footer is or would be: for a double click into the margin.</summary>
    public required Rect HeaderArea { get; init; }
    public required Rect FooterArea { get; init; }

    /// <summary>The header / footer this page shows; null = the section has none for this kind of page.</summary>
    public StoryId? Header { get; init; }
    public StoryId? Footer { get; init; }

    /// <summary>"default", "first" or "even": which header a new one on this page would be.</summary>
    public string HeaderKind { get; init; } = "default";

    /// <summary>
    /// All lines of text, body first in reading order (cells row by row), then notes, header, footer, text frames. Lines of
    /// repeated table header rows are here too, marked <see cref="ParagraphBox.Repeated"/>: seen but never holding the caret.
    /// </summary>
    public required IReadOnlyList<LineBox> Lines { get; init; }

    /// <summary>The parts of paragraphs on this page (a paragraph over two pages has one on each).</summary>
    public required IReadOnlyList<ParagraphBox> Paragraphs { get; init; }

    /// <summary>The parts of tables on this page, outer ones before the ones nested in them.</summary>
    public required IReadOnlyList<TableBox> Tables { get; init; }

    /// <summary>Drawings that are not in a line, in drawing order (the last one is on top).</summary>
    public required IReadOnlyList<FloatBox> Floats { get; init; }

    /// <summary>Straight lines, fills and borders that belong to the page: page borders, column lines, note separators.</summary>
    internal IReadOnlyList<Decoration> Decorations { get; init; } = [];

    /// <summary>The first and one past the last body block on this page (a block may go on from / to a neighbor page).</summary>
    public int FirstBlock { get; init; }
    public int EndBlock { get; init; }

    /// <summary>
    /// Stands for what the page looks like: two versions of a page with the same instance here look the same, so a recorded
    /// drawing can be kept.
    /// </summary>
    public required object Picture { get; init; }

    /// <summary>Line numbers in the margin.</summary>
    internal IReadOnlyList<MarginText> Numbers { get; init; } = [];

    /// <summary>The page color of the document (w:background), null = white. Shown on screen; Word does not print it.</summary>
    public BetterNotepad.Office.Drawing.Rgba? Paper { get; init; }

    /// <summary>For colors of borders and fills that name a theme color.</summary>
    internal BetterNotepad.Office.Drawing.Theme Theme { get; init; } = BetterNotepad.Office.Drawing.Theme.Default;

    /// <summary>The number of pages shows on it.</summary>
    internal bool UsesTotals { get; init; }

    /// <summary>Where the flow stood at the top of the page and after it: an unchanged start with unchanged blocks gives the same page.</summary>
    internal FlowCursor? Start { get; init; }
    internal FlowCursor? Next { get; init; }

    public Rect Bounds => new(0, 0, Width, Height);

    private ILoadingPiece[]? _loading;

    /// <summary>
    /// Drawings with pictures that are decoded in the background: a view that shows the page listens to their
    /// <see cref="ILoadingPiece.Ready"/> and records the page again. Empty for most pages.
    /// </summary>
    public IReadOnlyList<ILoadingPiece> Loading => _loading ??=
    [
        .. Floats.Select(f => f.Piece).Concat(Lines.SelectMany(l => l.Objects().Select(o => o.Piece))).Concat(Paragraphs.SelectMany(p => p.Shaped.Label?.Pieces.Select(q => q.Drawing) ?? []))
            .Select(p => p is PaddedPiece padded ? padded.Inner : p).OfType<ILoadingPiece>(),
    ];

    private BoxArea[]? _boxes;

    /// <summary>Text boxes and shapes with a place for text, in drawing order. Found out when first asked for: drawing the page does not need them.</summary>
    public IReadOnlyList<BoxArea> Boxes => _boxes ??= [.. BoxArea.On(this)];

    /// <summary><see cref="Paragraphs"/>, <see cref="Lines"/> and <see cref="Tables"/> with those in boxes behind them.</summary>
    public IEnumerable<ParagraphBox> AllParagraphs => Boxes.Count == 0 ? Paragraphs : Paragraphs.Concat(Boxes.SelectMany(static b => b.Text.Paragraphs));
    public IEnumerable<LineBox> AllLines => Boxes.Count == 0 ? Lines : Lines.Concat(Boxes.SelectMany(static b => b.Text.Lines));
    public IEnumerable<TableBox> AllTables => Boxes.Count == 0 ? Tables : Tables.Concat(Boxes.SelectMany(static b => b.Text.Tables));

    private Dictionary<(StoryId, BlockPath), List<ParagraphBox>>? _byPath;

    /// <summary>The parts of one paragraph on this page (several when it runs over columns).</summary>
    internal IReadOnlyList<ParagraphBox> BoxesOf(StoryId story, BlockPath path)
    {
        var map = _byPath;
        if (map is null)
        {
            map = [];
            foreach (var p in AllParagraphs)
            {
                if (!map.TryGetValue((p.Story, p.Path), out var list)) map[(p.Story, p.Path)] = list = [];
                list.Add(p);
            }
            _byPath = map; // several threads may build it: they get equal ones
        }
        return map.TryGetValue((story, path), out var found) ? found : [];
    }
}

/// <summary>The part of a paragraph on one page. Coordinates in points on the page.</summary>
public sealed class ParagraphBox
{
    public required StoryId Story { get; init; }

    public required BlockPath Path { get; init; }

    public required Paragraph Paragraph { get; init; }

    /// <summary>The formatting with styles applied.</summary>
    public required ParaFormat Format { get; init; }

    /// <summary>From the left to the right indent, from the first to the last line here (without the space before and after).</summary>
    public required Rect Bounds { get; init; }

    /// <summary>The column or cell the text runs in.</summary>
    public required double ColumnLeft { get; init; }
    public required double ColumnWidth { get; init; }

    /// <summary>The number or bullet as shown ("2.1."), null without one; <see cref="LabelBounds"/> is empty when it is on another page.</summary>
    public string? Label { get; init; }
    public Rect LabelBounds { get; init; } = Rect.Empty;

    /// <summary>In a repeated header row of a table (shown again, not a second place in the text).</summary>
    public bool Repeated { get; init; }

    /// <summary>
    /// Takes no room on the page: the empty paragraph that carries a section break or ends a cell after a table. The caret can get
    /// there with the arrow keys; clicks pass over it.
    /// </summary>
    public bool Collapsed { get; init; }

    /// <summary>The cell around it, null outside of tables.</summary>
    public CellBox? Cell { get; init; }

    /// <summary>The lines on this page.</summary>
    public IReadOnlyList<LineBox> Lines { get; internal set; } = [];

    /// <summary>The paragraph begins / ends on this page.</summary>
    public bool HasStart { get; init; } = true;
    public bool HasEnd { get; init; } = true;

    internal WBorder? BorderTop { get; init; }
    internal WBorder? BorderBottom { get; init; }
    internal WBorder? BorderBetween { get; init; }
    internal double JoinedBelow { get; init; }
    internal ShapedText Shaped { get; init; } = null!;
    /// <summary>Some lines stand side by side around a drawing.</summary>
    internal bool HasSplitRows { get; set; }
    /// <summary>
    /// Text that does not lie straight (vertical text in cells and boxes, turned boxes): its boxes are given as if it did, and this
    /// leads from there to the page. Null = they are places on the page.
    /// </summary>
    public Matrix? Map { get; init; }

    /// <summary>What can be seen of the text of a box, in the measures of the boxes; null = everything.</summary>
    internal Rect? Cut { get; init; }

    /// <summary>A rectangle of this paragraph as it lies on the page (for turned text the one around it).</summary>
    public Rect OnPage(Rect r) => Map is { } m ? Rect.Transform(r, m) : r;

    /// <summary>A point of the page in the measures of the boxes.</summary>
    public Point FromPage(Point p) => Back(Map, p);

    internal static Point Back(Matrix? map, Point p)
    {
        if (map is not { } m || !m.HasInverse) return p;
        m.Invert();
        return m.Transform(p);
    }

    public DocPosition At(int offset) => new(Story, Path, offset);
}

/// <summary>One line of text. Offsets are characters of the paragraph, coordinates points on the page.</summary>
public sealed class LineBox
{
    internal LineBox(ParagraphBox paragraph, Line line, double left, double top)
    {
        Paragraph = paragraph;
        Line = line;
        ColumnLeft = left;
        Top = top;
    }

    internal Line Line { get; }
    internal double ColumnLeft { get; }

    public ParagraphBox Paragraph { get; }

    /// <summary>First character, and one past the last one: trailing spaces and the break that ended the line belong to it.</summary>
    public int Start => Line.Start;
    public int End => Line.End;

    /// <summary>The caret's last place on this line: before the break character, or <see cref="End"/> (at a soft wrap the same
    /// offset is also the start of the next line: "end of line" there needs the caret's line-end flag).</summary>
    public int CaretEnd => Line.CaretEnd;

    public bool IsFirst => Line.Start == 0 && Line.First;

    /// <summary>The paragraph ends with this line.</summary>
    public bool IsLast => Line.Last;

    /// <summary>False for a line that shows only the middle of a long equation: none of its characters begin or end there.</summary>
    public bool HoldsCaret => Line.Last || Line.End > Line.Start || Line.Lead is null;

    public double Top { get; }
    public double Height => Line.Height;
    public double Bottom => Top + Line.Height;
    public double Baseline => Top + Line.Ascent;

    /// <summary>Where the text starts and ends (without trailing spaces).</summary>
    public double Left => ColumnLeft + Line.Left;
    public double Right => ColumnLeft + Line.Left + Line.Width;

    public Rect Bounds => new(Left, Top, Math.Max(0, Line.Width), Line.Height);

    /// <summary>The horizontal place of the caret before a character of this line (<see cref="Start"/> … <see cref="CaretEnd"/>).</summary>
    public double XOf(int offset) => ColumnLeft + Line.XOf(Paragraph.Shaped, offset);

    /// <summary>The caret offset closest to a horizontal place; the middle of a character decides.</summary>
    public int OffsetAt(double x) => Line.OffsetAt(Paragraph.Shaped, x - ColumnLeft);

    /// <summary>The character under a horizontal place, -1 when there is none (left or right of the text).</summary>
    public int CharacterAt(double x) => Line.CharacterAt(Paragraph.Shaped, x - ColumnLeft);

    /// <summary>The caret before a character: as high as the text there, not as the line.</summary>
    public Rect CaretAt(int offset)
    {
        var (ascent, descent) = Line.CaretExtent(Paragraph.Shaped, offset);
        return new Rect(XOf(offset), Baseline - ascent, 0, ascent + descent);
    }

    /// <summary>The rectangles covering a range of this line's characters (several only in mixed-direction text), as high as the line.</summary>
    public IEnumerable<Rect> Cover(int from, int to)
    {
        foreach (var (a, b) in Line.Cover(Paragraph.Shaped, Math.Max(from, Start), Math.Min(to, End)))
            yield return new Rect(ColumnLeft + a, Top, b - a, Height);
    }

    /// <summary>Pictures, equations and other objects standing in this line.</summary>
    public IEnumerable<ObjectBox> Objects()
    {
        // the rest of an equation that began on the line before (see EquationPart)
        if (Line.Lead is { } rest && Paragraph.Paragraph.ObjectAtOffset(Start - 1) is { } equation) yield return new ObjectBox(Start - 1, equation, rest, new Rect(Left, Baseline - rest.Baseline, rest.Width, rest.Height));
        foreach (var o in Paragraph.Paragraph.Objects)
        {
            if (o.Offset < Start || o.Offset >= End) continue;
            var p = Paragraph.Shaped.Pieces[Paragraph.Shaped.PieceIndexAt(o.Offset)];
            if (p.Kind != PieceKind.Object || Line.DrawingOf(p) is not { } d) continue;
            yield return new ObjectBox(o.Offset, o.Object, d is PaddedPiece padded ? padded.Inner : d, d is PaddedPiece q ? new Rect(XOf(o.Offset) + q.Room.Left, Baseline - p.Raise - d.Baseline + q.Room.Top, q.Inner.Width, q.Inner.Height)
                : new Rect(XOf(o.Offset), Baseline - p.Raise - d.Baseline, d.Width, d.Height));
        }
    }

    public override string ToString() => Paragraph.Paragraph.Text[Start..End];
}

/// <summary>An object in a line of text: its character, what it is and where it stands on the page.</summary>
public readonly record struct ObjectBox(int Offset, InlineObject Object, IPiece Piece, Rect Bounds);

/// <summary>A drawing beside, behind or in front of the text.</summary>
public sealed class FloatBox
{
    /// <summary>The paragraph and character it hangs on.</summary>
    public required DocPosition Anchor { get; init; }

    public required DrawingObject Object { get; init; }

    public required IPiece Piece { get; init; }

    /// <summary>On the page, in points; before the rotation the piece draws itself.</summary>
    public required Rect Bounds { get; init; }

    public bool BehindText { get; init; }

    /// <summary>How text flows around it: "square", "tight", "through", "topAndBottom", "none".</summary>
    public required string Wrap { get; init; }

    /// <summary>What <see cref="Bounds"/> were computed from: the left / top edge offsets are relative to these.</summary>
    public required Point Origin { get; init; }

    /// <summary>Shown from a header or footer (drawn paler while the body is edited, like the text there).</summary>
    public bool InHeaderOrFooter => Anchor.Story.Kind is StoryKind.Header or StoryKind.Footer;
}

/// <summary>The text of a box or shape on a page. One that shows how the text of a linked box goes on has the story of that one.</summary>
public sealed class BoxArea
{
    public required StoryId Story { get; init; }

    /// <summary>The place of the drawing in the text.</summary>
    public required DocPosition Host { get; init; }

    /// <summary>Its lines and tables; coordinates as in the text of the page around it (see <see cref="ParagraphBox.Map"/>).</summary>
    public required PageLayout Text { get; init; }

    /// <summary>The inside of the shape up to its edge, in its own measures, and the way from there to the page.</summary>
    public required Rect Room { get; init; }
    public required Matrix Shape { get; init; }

    /// <summary>A text box takes clicks everywhere inside, any other shape only at its text.</summary>
    public required bool IsTextBox { get; init; }

    internal static IEnumerable<BoxArea> On(PageLayout page) => In(page, page, null, 0);

    private static IEnumerable<BoxArea> In(PageLayout text, PageLayout page, Matrix? outer, int depth)
    {
        if (depth > 3) yield break;
        foreach (var f in text.Floats)
            foreach (var x in Of(f.Piece, f.Bounds, f.Anchor, f.Object, null, false)) yield return x;
        foreach (var p in text.Paragraphs)
        {
            if (!Array.Exists(p.Paragraph.Objects, static o => o.Object is DrawingObject)) continue;
            foreach (var line in p.Lines)
                foreach (var o in line.Objects())
                    if (o.Object is DrawingObject g)
                        foreach (var x in Of(o.Piece, o.Bounds, p.At(o.Offset), g, p.Map, p.Repeated)) yield return x;
        }

        IEnumerable<BoxArea> Of(IPiece piece, Rect at, DocPosition host, DrawingObject g, Matrix? map, bool repeated)
        {
            if (piece is not ITextHolder holder) yield break;
            var to = new Matrix(1, 0, 0, 1, at.X, at.Y) * (map ?? outer ?? Matrix.Identity);
            foreach (var t in holder.Texts)
            {
                if (t.Text is not BoxTextPiece b) continue;
                var seen = b.Seen is { } s ? t.Cut is { } c ? Rect.Intersect(s, c) : s : t.Cut;
                var inside = b.On(t.Place * to, seen, repeated, page);
                var own = b.Story.Key.StartsWith(g.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".", StringComparison.Ordinal);
                yield return new BoxArea
                {
                    Story = b.Story, Host = host, Text = inside, Room = t.Room, Shape = t.Shape * to,
                    IsTextBox = !own || DrawingBody.IsTextBox(g, int.Parse(b.Story.Key.AsSpan(b.Story.Key.IndexOf('.') + 1), System.Globalization.CultureInfo.InvariantCulture)),
                };
                foreach (var x in In(inside, page, inside.Paragraphs.Count > 0 ? inside.Paragraphs[0].Map : null, depth + 1)) yield return x;
            }
        }
    }

    /// <summary>Would a click at a point of the page go into the text? <paramref name="edge"/>: the strip along the edge that means the shape.</summary>
    internal bool Takes(Point p, double edge, bool active)
    {
        var q = ParagraphBox.Back(Shape, p);
        var room = Room;
        if (room.Width > 4 * edge) room.Inflate(-edge, 0);
        if (room.Height > 4 * edge) room.Inflate(0, -edge);
        if (!room.Contains(q)) return false;
        if (IsTextBox || active) return true;
        foreach (var line in Text.Lines)
        {
            if (line.End == line.Start && Text.Lines.Count == 1) return false;
            var r = line.Bounds;
            r.Inflate(3, 1);
            if (r.Contains(line.Paragraph.FromPage(p))) return true;
        }
        return false;
    }
}

/// <summary>The part of a table on one page.</summary>
public sealed class TableBox
{
    public required StoryId Story { get; init; }

    /// <summary>Leads to the table itself.</summary>
    public required BlockPath Path { get; init; }

    public required Table Table { get; init; }

    public required Rect Bounds { get; init; }

    /// <summary>Column edges on the page, one more than there are grid columns: the places to grab for resizing.</summary>
    public required double[] ColumnEdges { get; init; }

    public required IReadOnlyList<RowBox> Rows { get; init; }

    /// <summary>The table is wrapped by text (dragged freely) rather than standing in the flow.</summary>
    public bool Floating { get; init; }

    /// <summary>What was laid out, for drawing borders and fills; <see cref="Origin"/> = its top left corner on the page.</summary>
    internal PlacedTable Placed { get; init; } = null!;
    /// <summary>See <see cref="ParagraphBox.Map"/>.</summary>
    public Matrix? Map { get; init; }
    internal Point Origin { get; init; }
}

/// <summary>A row of a table on a page.</summary>
public sealed class RowBox
{
    /// <summary>Index into <see cref="Table.Rows"/>.</summary>
    public required int Row { get; init; }

    public required double Top { get; init; }
    public required double Bottom { get; init; }

    /// <summary>Shown again at the top of a further page.</summary>
    public bool Repeated { get; init; }

    /// <summary>The row begins / ends on this page (a row may be cut by the page end).</summary>
    public bool HasStart { get; init; } = true;
    public bool HasEnd { get; init; } = true;

    public IReadOnlyList<CellBox> Cells { get; internal set; } = [];
}

/// <summary>A cell of a table on a page; a vertically merged one covers all its rows here and is listed in the first of them.</summary>
public sealed class CellBox
{
    public required TableBox Table { get; init; }

    /// <summary>Indices into <see cref="Table.Rows"/> and <see cref="TableRow.Cells"/>.</summary>
    public required int Row { get; init; }
    public required int Cell { get; init; }

    /// <summary>First grid column and how many it spans.</summary>
    public required int Column { get; init; }
    public required int Span { get; init; }

    /// <summary>From border to border.</summary>
    public required Rect Bounds { get; init; }

    /// <summary>Inside the cell margins: where the text runs.</summary>
    public required Rect Content { get; init; }

    /// <summary>The cell reaches over the rows below (vertically merged).</summary>
    public int Rows { get; init; } = 1;

    /// <summary>The cell as a container: <c>Path.Block(i)</c> is the i-th block in it.</summary>
    public BlockPath Path
    {
        get
        {
            if (_path.Length == 0) _path = Table.Path.CellOf(Row, Cell);
            return _path;
        }
    }

    private BlockPath _path;
}

/// <summary>A number beside the text, ending at <paramref name="Right"/>.</summary>
internal readonly record struct MarginText(string Text, double Right, double Baseline, RunFormat Format);

/// <summary>A filled rectangle or a line on a page that is not text: shading, borders, separators.</summary>
internal readonly record struct Decoration(Rect Area, BetterNotepad.Office.Drawing.Rgba Color, string Style, bool Behind)
{
    /// <summary>Style "fill" = a filled rectangle; anything else is a border style drawn along the longer side of <see cref="Area"/>.</summary>
    public const string Fill = "fill";
}
