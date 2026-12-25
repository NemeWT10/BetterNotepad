using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Which text a click may land in.</summary>
public enum HitScope
{
    /// <summary>Body, notes and text frames: headers and footers are passed over to the closest body text.</summary>
    Body,
    /// <summary>Only the header and footer of the page (while they are being edited).</summary>
    HeaderFooter,
    /// <summary>Whatever is closest.</summary>
    Any,
}

public enum HitKind
{
    /// <summary>On or next to text: <see cref="HitResult.Position"/> is where the caret goes.</summary>
    Text,
    /// <summary>On an object standing in the line (picture, equation): <see cref="HitResult.Object"/>.</summary>
    Object,
    /// <summary>On a drawing beside, before or behind the text: <see cref="HitResult.Float"/>.</summary>
    Float,
    /// <summary>The page has no text to hit.</summary>
    None,
}

/// <summary>What is at a point of a page.</summary>
public sealed record HitResult
{
    public required HitKind Kind { get; init; }

    /// <summary>The closest caret position; for an object or float: where it is anchored.</summary>
    public DocPosition Position { get; init; }

    /// <summary>The caret belongs to the end of <see cref="Line"/>, not to the start of the next one (same offset at a soft wrap).</summary>
    public bool LineEnd { get; init; }

    public LineBox? Line { get; init; }

    public ObjectBox? Object { get; init; }
    public FloatBox? Float { get; init; }

    /// <summary>The innermost cell under the point.</summary>
    public CellBox? Cell { get; init; }

    /// <summary>The point is exactly on a character (not beside or below the text); its offset, else -1.</summary>
    public int Character { get; init; } = -1;

    /// <summary>The point is in the page's top / bottom margin, where a double click starts editing the header / footer.</summary>
    public bool InHeaderArea { get; init; }
    public bool InFooterArea { get; init; }

    /// <summary>In the free strip left of the text, where a click selects the line.</summary>
    public bool LeftOfText { get; init; }
}

/// <summary>What clicks on text boxes mean.</summary>
/// <param name="Edge">Points along the edge of a box that mean the box itself and not its text.</param>
/// <param name="Active">The box that is being written in: a click anywhere inside stays in it.</param>
/// <param name="Ignored">Boxes are hit as drawings only.</param>
public readonly record struct BoxHits(double Edge, StoryId? Active = null, bool Ignored = false);

/// <summary>Where the caret is drawn.</summary>
/// <param name="Page">Index of the page.</param>
/// <param name="Bounds">In the measures of the line (see <see cref="ParagraphBox.Map"/>); no width.</param>
/// <param name="Line">Its line.</param>
/// <param name="LineEnd">It stands at the end of the line although the offset also begins the next one.</param>
public readonly record struct CaretPlace(int Page, Rect Bounds, LineBox Line, bool LineEnd)
{
    /// <summary>The rectangle on the page; for turned text the one around the caret.</summary>
    public Rect OnPage => Line.Paragraph.OnPage(Bounds);
}

/// <summary>A rectangle of selected text on a page, in the measures of the line.</summary>
public readonly record struct SelectionRect(int Page, Rect Bounds, LineBox Line);

/// <summary>A new caret position after a key such as arrow down.</summary>
public readonly record struct CaretMove(DocPosition Position, bool LineEnd, int Page);

/// <summary>
/// One version of a document laid out into pages. Immutable; safe to use from any thread. While the rest is still being laid out
/// (<see cref="Complete"/> = false) it holds the pages done so far. Everything is in points from a page's top left corner.
/// <para>A position at a soft wrap is both the end of one line and the start of the next: methods take and return a "line end"
/// flag for it (false = start of the next line). Headers show on many pages: "near" names the page meant.</para>
/// </summary>
public sealed class DocumentLayout
{
    public static DocumentLayout Empty(WordDocument document) => new() { Document = document, Pages = [], Complete = false };

    public required WordDocument Document { get; init; }

    public required IReadOnlyList<PageLayout> Pages { get; init; }

    /// <summary>All pages are here.</summary>
    public required bool Complete { get; init; }

    // ───────────── from the text to the page ─────────────

    /// <summary>The page a position is on, -1 when it is not laid out (yet).</summary>
    public int PageOf(DocPosition p, bool lineEnd = false, int near = -1) => Find(p, lineEnd, near)?.Page ?? -1;

    /// <summary>The line holding a position.</summary>
    public (int Page, LineBox Line)? Find(DocPosition p, bool lineEnd = false, int near = -1)
    {
        foreach (var i in Candidates(p, near))
        {
            (int, LineBox)? last = null;
            foreach (var box in Pages[i].BoxesOf(p.Story, p.Path))
            {
                if (box.Repeated) continue;
                foreach (var line in box.Lines)
                {
                    if (p.Offset < line.Start || p.Offset > line.End) continue;
                    if (p.Offset < line.End || line.IsLast || lineEnd && p.Offset <= line.CaretEnd) return (i, line);
                    last = (i, line);
                }
            }
            if (last is { } l && (Complete || i + 1 < Pages.Count) && p.Story.Kind != StoryKind.Body) return l;
        }
        return null;
    }

    private IEnumerable<int> Candidates(DocPosition p, int near)
    {
        if (p.Story.Kind == StoryKind.TextBox)
        {
            var any = false;
            foreach (var i in Candidates(Document.Outside(p), near))
            {
                any = true;
                yield return i;
            }
            // a drawing may stand on another page than its anchor, and text of linked boxes goes on elsewhere
            for (var i = 0; i < Pages.Count; i++)
                if (Pages[i].Floats.Count > 0 || !any) yield return i;
            yield break;
        }
        if (p.Story.Kind == StoryKind.Body)
        {
            int lo = 0, hi = Pages.Count;
            while (lo < hi)
            {
                var mid = (lo + hi) / 2;
                if (Pages[mid].EndBlock <= p.Path.Top) lo = mid + 1;
                else hi = mid;
            }
            // pages without own blocks (a table going on, notes only) have an empty range
            for (var i = Math.Max(0, lo - 1); i < Pages.Count && Pages[i].FirstBlock <= p.Path.Top; i++) yield return i;
            yield break;
        }
        if (near >= 0 && near < Pages.Count) yield return near;
        for (var i = 0; i < Pages.Count; i++)
            if (i != near) yield return i;
    }

    /// <summary>The caret's rectangle, null when the position is not laid out (yet) or in hidden text.</summary>
    public CaretPlace? CaretAt(DocPosition p, bool lineEnd = false, int near = -1) =>
        Find(p, lineEnd, near) is { } f ? new CaretPlace(f.Page, f.Line.CaretAt(Math.Min(p.Offset, f.Line.CaretEnd)), f.Line, lineEnd && p.Offset == f.Line.End && !f.Line.IsLast) : null;

    /// <summary>
    /// The rectangles that show a selection between two positions of one story, on the pages asked for. A selected paragraph
    /// mark or break shows as a narrow strip after the text.
    /// </summary>
    public IEnumerable<SelectionRect> Cover(DocPosition from, DocPosition to, int firstPage = 0, int lastPage = int.MaxValue)
    {
        if (from.CompareTo(to) > 0) (from, to) = (to, from);
        for (var i = Math.Max(0, firstPage); i < Pages.Count && i <= lastPage; i++)
        {
            var page = Pages[i];
            if (from.Story.Kind == StoryKind.Body && (page.EndBlock <= from.Path.Top && page.EndBlock > page.FirstBlock || page.FirstBlock > to.Path.Top)) continue;
            foreach (var box in from.Story.Kind == StoryKind.TextBox ? page.AllParagraphs : page.Paragraphs)
            {
                if (box.Story != from.Story || box.Repeated || box.Path.CompareTo(from.Path) < 0 || box.Path.CompareTo(to.Path) > 0) continue;
                int a = box.Path == from.Path ? from.Offset : 0, b = box.Path == to.Path ? to.Offset : int.MaxValue;
                foreach (var line in box.Lines)
                {
                    if (b < line.Start || a > line.End || b == line.Start && a < b && b > 0) continue;
                    foreach (var r in line.Cover(a, b))
                        if (r.Width > 0) yield return new SelectionRect(i, r, line);
                    if (b > line.CaretEnd && a <= line.CaretEnd && (line.IsLast || line.End > line.CaretEnd))
                        yield return new SelectionRect(i, new Rect(line.XOf(line.CaretEnd), line.Top, Math.Max(2, line.Height * 0.25), line.Height), line);
                }
            }
        }
    }

    // ───────────── from the page to the text ─────────────

    /// <summary>What is at a point of a page; always finds the closest text when there is any in the scope.</summary>
    /// <param name="boxes">What clicks on text boxes mean.</param>
    public HitResult HitTest(int page, Point point, HitScope scope = HitScope.Body, BoxHits boxes = default)
    {
        if ((uint)page >= (uint)Pages.Count) return new HitResult { Kind = HitKind.None };
        var p = Pages[page];
        bool inHeader = point.Y < p.Body.Top && point.Y <= Math.Max(p.HeaderArea.Bottom, p.Body.Top), inFooter = point.Y > p.Body.Bottom && point.Y >= Math.Min(p.FooterArea.Top, p.Body.Bottom);
        for (var i = p.Floats.Count - 1; i >= 0; i--)
            if (!p.Floats[i].BehindText && InScope(p.Floats[i].Anchor.Story) && Covers(p.Floats[i], point)) return OnFloat(p.Floats[i]);

        var cell = CellAt(p, point, InScope);

        // which text column was meant: several groups of columns may stand under each other
        var column = -1;
        if (cell is null && p.Columns.Count > 1 && scope != HitScope.HeaderFooter)
            for (var i = 0; i < p.Columns.Count; i++)
                if (p.Columns[i].Contains(point)) column = i;

        var (best, bestY) = Closest(p, point, InScope, cell, column);
        if (best is null)
        {
            for (var i = p.Floats.Count - 1; i >= 0; i--)
                if (InScope(p.Floats[i].Anchor.Story) && Covers(p.Floats[i], point)) return OnFloat(p.Floats[i]);
            return new HitResult { Kind = HitKind.None, InHeaderArea = inHeader, InFooterArea = inFooter };
        }

        var q = best.Paragraph.FromPage(point);
        var character = bestY == 0 ? best.CharacterAt(q.X) : -1;
        if (character < 0 || char.IsWhiteSpace(best.Paragraph.Paragraph.Text[character]))
            for (var i = p.Floats.Count - 1; i >= 0; i--)
                if (p.Floats[i].BehindText && InScope(p.Floats[i].Anchor.Story) && Covers(p.Floats[i], point)) return OnFloat(p.Floats[i]);
        return OnText(best, bestY, point, cell) with { InHeaderArea = inHeader, InFooterArea = inFooter };

        bool InScope(StoryId s) => scope switch
        {
            HitScope.Body => s.Kind is not (StoryKind.Header or StoryKind.Footer),
            HitScope.HeaderFooter => s.Kind is StoryKind.Header or StoryKind.Footer,
            _ => true,
        };

        HitResult OnFloat(FloatBox f) => (InBox(f.Anchor) ?? new HitResult { Kind = HitKind.Float, Float = f, Position = f.Anchor }) with { InHeaderArea = inHeader, InFooterArea = inFooter };

        HitResult OnText(LineBox line, double away, Point at, CellBox? inCell)
        {
            var own = line.Paragraph.FromPage(at);
            var letter = away == 0 ? line.CharacterAt(own.X) : -1;
            if (letter >= 0)
                foreach (var o in line.Objects())
                    if (o.Offset == letter && o.Bounds.Contains(own))
                        return InBox(line.Paragraph.At(o.Offset)) ?? new HitResult { Kind = HitKind.Object, Object = o, Line = line, Cell = line.Paragraph.Cell, Position = line.Paragraph.At(o.Offset), Character = letter };
            var offset = line.OffsetAt(own.X);
            return new HitResult
            {
                Kind = HitKind.Text, Position = line.Paragraph.At(offset), LineEnd = offset == line.End && !line.IsLast && offset > line.Start, Line = line, Cell = inCell ?? line.Paragraph.Cell, Character = letter,
                LeftOfText = away == 0 && own.X < Math.Min(line.Left, line.Paragraph.ColumnLeft),
            };
        }

        // the text of a box that hangs there, when the point is inside of it
        HitResult? InBox(DocPosition host)
        {
            if (boxes.Ignored) return null;
            for (var i = p.Boxes.Count - 1; i >= 0; i--)
                if (p.Boxes[i] is var b && b.Host == host && b.Takes(point, boxes.Edge, b.Story == boxes.Active) && InText(b) is { } hit) return hit;
            return null;
        }

        HitResult? InText(BoxArea b)
        {
            var inside = CellAt(b.Text, point, static _ => true);
            var (line, away) = Closest(b.Text, point, static _ => true, inside, -1);
            return line is null ? null : OnText(line, away, point, inside);
        }
    }

    /// <summary>The place in the text of one box that is closest to a point, also from outside of the box (while selecting).</summary>
    public HitResult? HitBox(int page, Point point, StoryId box)
    {
        if ((uint)page >= (uint)Pages.Count) return null;
        (LineBox Line, double Away, CellBox? Cell)? found = null;
        foreach (var b in Pages[page].Boxes)
        {
            if (b.Story != box) continue;
            var cell = CellAt(b.Text, point, static _ => true);
            var (line, away) = Closest(b.Text, point, static _ => true, cell, -1);
            if (line is not null && (found is not { } f || away < f.Away)) found = (line, away, cell);
        }
        if (found is not { } x) return null;
        var own = x.Line.Paragraph.FromPage(point);
        var letter = x.Away == 0 ? x.Line.CharacterAt(own.X) : -1;
        if (letter >= 0)
            foreach (var o in x.Line.Objects())
                if (o.Offset == letter && o.Bounds.Contains(own)) return new HitResult { Kind = HitKind.Object, Object = o, Line = x.Line, Cell = x.Line.Paragraph.Cell, Position = x.Line.Paragraph.At(o.Offset), Character = letter };
        var offset = x.Line.OffsetAt(own.X);
        return new HitResult { Kind = HitKind.Text, Position = x.Line.Paragraph.At(offset), LineEnd = offset == x.Line.End && !x.Line.IsLast && offset > x.Line.Start, Line = x.Line, Cell = x.Cell ?? x.Line.Paragraph.Cell, Character = letter };
    }

    /// <summary>Is a point on a drawing? A turned one is asked about in its own direction.</summary>
    private static bool Covers(FloatBox f, Point p)
    {
        if (f.Piece is ITextHolder { Angle: not 0 and var angle })
        {
            var m = Matrix.Identity;
            m.RotateAt(-angle, f.Bounds.X + f.Bounds.Width / 2, f.Bounds.Y + f.Bounds.Height / 2);
            p = m.Transform(p);
        }
        return f.Bounds.Contains(p);
    }

    /// <summary>The innermost cell at a point.</summary>
    private static CellBox? CellAt(PageLayout p, Point point, Func<StoryId, bool> inScope)
    {
        CellBox? cell = null;
        foreach (var t in p.Tables)
        {
            var at = ParagraphBox.Back(t.Map, point);
            if (!inScope(t.Story) || !t.Bounds.Contains(at)) continue;
            foreach (var r in t.Rows)
            {
                if (r.Repeated) continue;
                foreach (var c in r.Cells)
                    if (c.Bounds.Contains(at)) cell = c;
            }
        }
        return cell;
    }

    private static bool IsIn(CellBox? inner, CellBox outer) => inner is not null && (ReferenceEquals(inner, outer) || inner.Table.Story == outer.Table.Story && inner.Table.Path.StartsWith(outer.Path));

    /// <summary>The line a click means, and how far above or below it the click is.</summary>
    /// <param name="column">The text column the point is in; -1 = there is only one.</param>
    private static (LineBox? Line, double Away) Closest(PageLayout p, Point point, Func<StoryId, bool> inScope, CellBox? cell, int column)
    {
        LineBox? best = null;
        double bestY = double.PositiveInfinity, bestX = double.PositiveInfinity, bestText = double.PositiveInfinity;
        var bestLevel = false;
        foreach (var line in p.Lines)
        {
            var box = line.Paragraph;
            // text below the edge of a row of exact height is cut off
            if (box.Cell is { } inside && box.Map is null && line.Top + line.Height / 2 > inside.Bounds.Bottom) continue;
            if (box.Repeated || box.Collapsed || !line.HoldsCaret || !inScope(box.Story) || cell is not null && !IsIn(box.Cell, cell)) continue;
            var at = box.FromPage(point);
            double dy = at.Y < line.Top ? line.Top - at.Y : at.Y >= line.Bottom ? at.Y - line.Bottom + 0.001 : 0;
            double left = box.ColumnLeft, right = left + box.ColumnWidth, dx = at.X < left ? left - at.X : at.X > right ? at.X - right : 0;
            // text at this height counts first, also from the margin beside it or the gap between columns; then the closest column and
            // in it the closest line; of several at the same place the one with letters there (halves of a line beside a drawing, frames)
            if (column >= 0 && box.Story.Kind == StoryKind.Body && !(Math.Abs(left - p.Columns[column].Left) < 0.5 && Math.Abs(box.ColumnWidth - p.Columns[column].Width) < 0.5 && line.Top >= p.Columns[column].Top - 0.5 || box.Cell is not null)) dx += 1000;
            double from = Math.Min(line.Left, line.XOf(line.Start)), to = Math.Max(line.Right, line.XOf(line.CaretEnd)), text = at.X < from ? from - at.X : at.X > to ? at.X - to : 0;
            var level = dy == 0 && dx <= 72;
            if (level != bestLevel ? level : dx < bestX - 0.01 || dx <= bestX + 0.01 && (dy < bestY - 0.01 || dy <= bestY + 0.01 && text < bestText)) (best, bestX, bestY, bestText, bestLevel) = (line, dx, dy, text, level);
        }
        return (best, bestY);
    }

    // ───────────── moving the caret ─────────────

    /// <summary>
    /// The position one line down (or up). <paramref name="x"/> is the horizontal place to keep while going over shorter lines:
    /// pass null first, then the value it got. Null = there is no further line.
    /// </summary>
    public CaretMove? Vertical(DocPosition p, bool down, ref double? x, bool lineEnd = false, int near = -1)
    {
        if (Find(p, lineEnd, near) is not { } at) return null;
        var line = at.Line;
        x ??= line.XOf(Math.Min(p.Offset, line.CaretEnd));
        if (NextLine(at.Page, line, down, x.Value) is not { } next) return null;
        var offset = next.Line.OffsetAt(x.Value);
        return new CaretMove(next.Line.Paragraph.At(offset), offset == next.Line.End && !next.Line.IsLast && offset > next.Line.Start, next.Page);
    }

    /// <summary>
    /// The line below or above in reading order; across cells the row below or above, at the same horizontal place. Following the
    /// order of the text (never only the geometry) makes sure that the caret gets through the whole document.
    /// </summary>
    private (int Page, LineBox Line)? NextLine(int page, LineBox line, bool down, double x)
    {
        var story = line.Paragraph.Story;
        var path = line.Paragraph.Path;
        var step = down ? 1 : -1;
        var lines = LinesOf(page, story);
        var i = lines.IndexOf(line) + step;
        while (i >= 0 && i < lines.Count)
        {
            var next = lines[i];
            // the other half of this line, on the other side of a drawing
            if (next.Paragraph.Path == path && Math.Abs(next.Top - line.Top) < 0.01)
            {
                i += step;
                continue;
            }
            for (var depth = path.Depth; depth >= 0; depth--)
            {
                if (depth == 0 || next.Paragraph.Path.StartsWith(path.Take(3 * depth))) return (page, Enter(page, next, depth, x, down));
                // out of the cell: to the next row of its table
                var table = path.Take(3 * depth - 2);
                if (NextRow(page, story, table, path[3 * depth - 2], down, x) is { } cell && LineIn(lines, cell.Path, down) is { } inside) return (page, Enter(page, inside, depth, x, down));
                while (i >= 0 && i < lines.Count && lines[i].Paragraph.Path.StartsWith(table)) i += step;
                if (i < 0 || i >= lines.Count) break;
                next = lines[i];
            }
        }
        if (story.Kind != StoryKind.Body && !IsLinked(story)) return null;
        for (var n = page + step; n >= 0 && n < Pages.Count; n += step)
        {
            lines = LinesOf(n, story);
            if (lines.Count > 0) return (n, Enter(n, down ? lines[0] : lines[^1], 0, x, down));
        }
        return null;
    }

    /// <summary>The lines of a story on a page the caret can be in, in reading order.</summary>
    private List<LineBox> LinesOf(int page, StoryId story)
    {
        var list = new List<LineBox>();
        foreach (var l in story.Kind == StoryKind.TextBox ? Pages[page].AllLines : Pages[page].Lines)
            if (l.Paragraph.Story == story && !l.Paragraph.Repeated && l.HoldsCaret) list.Add(l);
        return list;
    }

    /// <summary>Does the text of a box go on in others, which may be on further pages?</summary>
    private bool IsLinked(StoryId story) => Document.BoxOf(story) is { } b && b.Drawing.Template.Slots[b.Box].Chain is not null;

    private static LineBox? LineIn(List<LineBox> lines, BlockPath cell, bool first) =>
        first ? lines.Find(l => l.Paragraph.Path.StartsWith(cell)) : lines.FindLast(l => l.Paragraph.Path.StartsWith(cell));

    /// <summary>Going into tables: the cell at the horizontal place instead of the first one of the row; then the closer half of a split line.</summary>
    private LineBox Enter(int page, LineBox line, int depth, double x, bool down)
    {
        for (; line.Paragraph.Path.Depth > depth; depth++)
        {
            var path = line.Paragraph.Path;
            if (TableAt(page, line.Paragraph.Story, path.Take(3 * depth + 1))?.Rows.FirstOrDefault(r => !r.Repeated && r.Row == path[3 * depth + 1]) is not { } row) break;
            if (Closest(row.Cells, x) is { } cell && LineIn(LinesOf(page, line.Paragraph.Story), cell.Path, down) is { } there) line = there;
        }
        var best = line;
        foreach (var l in line.Paragraph.Lines)
            if (Math.Abs(l.Top - line.Top) < 0.01 && Away(l, x) < Away(best, x)) best = l;
        return best;

        static double Away(LineBox l, double x) => x < l.Left ? l.Left - x : x > l.Right ? x - l.Right : 0;
    }

    private TableBox? TableAt(int page, StoryId story, BlockPath path) => (story.Kind == StoryKind.TextBox ? Pages[page].AllTables : Pages[page].Tables).FirstOrDefault(t => t.Story == story && t.Path == path);

    /// <summary>The cell below (above) a row at a horizontal place, also one that reaches there from a higher row.</summary>
    private CellBox? NextRow(int page, StoryId story, BlockPath table, int row, bool down, double x)
    {
        if (TableAt(page, story, table) is not { } t) return null;
        var rows = t.Rows.Where(r => !r.Repeated && (down ? r.Row > row : r.Row < row)).ToList();
        if (!down) rows.Reverse();
        foreach (var r in rows)
        {
            // cells merged over several rows are listed in their first one
            var cells = r.Cells.Concat(down ? [] : t.Rows.Where(q => !q.Repeated && q.Row < r.Row).SelectMany(q => q.Cells).Where(c => c.Row + c.Rows > r.Row)).ToList();
            if (Closest(cells, x) is { } cell && !(down && cell.Row + cell.Rows <= row)) return cell;
        }
        return null;
    }

    private static CellBox? Closest(IEnumerable<CellBox> cells, double x) => cells.MinBy(c => x < c.Bounds.Left ? c.Bounds.Left - x : x > c.Bounds.Right ? x - c.Bounds.Right : 0);

    /// <summary>Home / End: the first or last caret position of the line.</summary>
    public CaretMove? LineEdge(DocPosition p, bool end, bool lineEnd = false, int near = -1) =>
        Find(p, lineEnd, near) is { } f ? new CaretMove(p with { Offset = end ? f.Line.CaretEnd : f.Line.Start }, end && f.Line.CaretEnd == f.Line.End && !f.Line.IsLast, f.Page) : null;
}
