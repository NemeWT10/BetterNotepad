using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>A paragraph with its lines at the width of the text.</summary>
internal readonly record struct FlowParagraph(ShapedParagraph Shaped, Line[] Lines);

/// <summary>Where a line stands, in the lines' own measures.</summary>
internal readonly record struct PlacedLine(int Paragraph, Line Line, double Left, double Top)
{
    public double Baseline => Top + Line.Baseline;
}

/// <summary>Laid out text of a shape, cell or notes page: lines in columns, anchored in the room, turned as the text's direction says.</summary>
internal sealed class TextFlow : ITextFlow
{
    private const double Tolerance = 0.01, CaretWidth = 1;

    private readonly FlowParagraph[] _paragraphs;
    private readonly PlacedLine[] _lines;
    /// <summary>The first line of each paragraph in <see cref="_lines"/>, and one more for the end.</summary>
    private readonly int[] _firstLine;
    private readonly double _stack, _widest;
    private ITextLine[]? _shown;

    public TextFlow(TextRequest request, TextFrame frame, FlowParagraph[] paragraphs)
    {
        (Request, Frame, _paragraphs) = (request, frame, paragraphs);
        _firstLine = new int[paragraphs.Length + 1];
        for (var i = 0; i < paragraphs.Length; i++) _firstLine[i + 1] = _firstLine[i] + paragraphs[i].Lines.Length;
        _lines = new PlacedLine[_firstLine[^1]];
        _stack = Place();
        double left = double.PositiveInfinity, right = double.NegativeInfinity;
        foreach (var p in paragraphs)
            foreach (var l in p.Lines)
            {
                left = Math.Min(left, l.First && p.Shaped.Bullet is not null ? Math.Min(l.Left, l.BulletLeft) : l.Left);
                right = Math.Max(right, l.Left + l.Width);
            }
        _widest = Math.Max(0, right - Math.Min(left, right));
        Anchor(left, right);
    }

    public TextRequest Request { get; }
    public TextFrame Frame { get; }
    public IReadOnlyList<FlowParagraph> Paragraphs => _paragraphs;
    public ReadOnlySpan<PlacedLine> Placed => _lines;

    // ───────────── placing ─────────────

    /// <summary>Puts the lines below each other, column by column; gives the height of the highest column.</summary>
    private double Place()
    {
        if (Frame.Columns == 1 || !Frame.HasHeight) return Fill(double.PositiveInfinity, out _);
        if (Fill(Frame.InnerHeight, out var fits) is var height && fits) return height;
        // too much for the shape: all columns get longer until everything is in
        double low = Frame.InnerHeight, high = Fill(double.PositiveInfinity, out _);
        while (high - low > 0.01)
        {
            var middle = (low + high) / 2;
            Fill(middle, out fits);
            if (fits) high = middle;
            else low = middle;
        }
        return Fill(high, out _);
    }

    private double Fill(double room, out bool fits)
    {
        fits = true;
        double y = 0, highest = 0, after = 0;
        int column = 0, n = 0;
        var top = true;
        for (var i = 0; i < _paragraphs.Length; i++)
        {
            var (shaped, lines) = _paragraphs[i];
            var before = SpaceOf(shaped.Look.Before, lines[0].Natural);
            for (var k = 0; k < lines.Length; k++)
            {
                var line = lines[k];
                var gap = k > 0 ? 0 : (i > 0 || Frame.Look.KeepsOuterSpacing ? before : 0) + after;
                if (!top && y + gap + line.Bottom > room + Tolerance)
                {
                    if (column + 1 < Frame.Columns) column++;
                    else fits = false;
                    if (fits)
                    {
                        y = 0;
                        gap = 0;
                    }
                }
                y += gap;
                _lines[n++] = new PlacedLine(i, line, Frame.ColumnLeft(column), y);
                highest = Math.Max(highest, y + (Frame.Look.KeepsOuterSpacing ? line.Height : line.Bottom));
                y += line.Height;
                top = false;
            }
            after = SpaceOf(shaped.Look.After, lines[^1].Natural);
        }
        // the spacing below the last paragraph counts only when the shape says so
        return Frame.Look.KeepsOuterSpacing ? Math.Max(highest, y + after) : highest;
    }

    private static double SpaceOf(TextSpacing s, double line) => s.IsShare ? s.Value * line : s.Value;

    /// <summary>Moves everything to its place in the room.</summary>
    private void Anchor(double left, double right)
    {
        double free = Frame.HasHeight ? Frame.InnerHeight - _stack : 0;
        // "justified" and "distributed" text stands at the bottom in PowerPoint
        var down = Frame.Top + Frame.Look.Anchor switch { "ctr" => free / 2, "b" or "just" or "dist" => free, _ => 0 };
        var across = Frame.Look.AnchorCenter && Frame.HasWidth && right > left ? (Frame.ColumnWidth - left - right) / 2 : 0;
        for (var i = 0; i < _lines.Length; i++)
        {
            ref var l = ref _lines[i];
            var y = l.Top + down;
            if (Frame.IsReversed) y = Frame.Height - y - l.Line.Height;
            l = l with { Left = l.Left + across, Top = y };
        }
    }

    // ───────────── size ─────────────

    public double Width => double.IsFinite(Request.Room.Width) ? Request.Room.Width : NeededWidth;
    public double Height => double.IsFinite(Request.Room.Height) ? Request.Room.Height : NeededHeight;
    public double Baseline => _lines[0].Baseline;

    public double NeededHeight => Frame.IsVertical ? LineLength : _stack + Frame.Top + Frame.Bottom;
    public double NeededWidth => Frame.IsVertical ? _stack + Frame.Top + Frame.Bottom : LineLength;

    private double LineLength => (Frame.Columns == 1 ? _widest : Frame.InnerWidth) + Frame.Left + Frame.Right;

    public bool Overflows => Frame.HasHeight && _stack > Frame.InnerHeight + Tolerance;

    // ───────────── lines ─────────────

    private sealed class ShownLine(int paragraph, Line line, Rect box) : ITextLine
    {
        public int Paragraph => paragraph;
        public int Start => line.Start;
        public int End => line.End;
        public Rect Box => box;
        public double Baseline => line.Baseline;
    }

    public IReadOnlyList<ITextLine> Lines => _shown ??= Array.ConvertAll(_lines, l => (ITextLine)new ShownLine(l.Paragraph, l.Line, ToRoom(BoxOf(l))));

    private static Rect BoxOf(PlacedLine l) => new(l.Left + l.Line.Left, l.Top, Math.Max(0, l.Line.Width), Math.Max(0, l.Line.Height));

    private Rect ToRoom(Rect r) => Frame.ToRoom.IsIdentity ? r : Rect.Transform(r, Frame.ToRoom);

    private int LineOf(TextPoint at)
    {
        var p = Math.Clamp(at.Paragraph, 0, _paragraphs.Length - 1);
        int first = _firstLine[p], last = _firstLine[p + 1] - 1;
        for (var i = first; i < last; i++)
        {
            var l = _lines[i].Line;
            if (at.Offset < l.End || at.Offset == l.End && at.AtLineEnd && !l.Broken) return i;
        }
        return last;
    }

    // ───────────── caret ─────────────

    public Rect CaretAt(TextPoint at)
    {
        var l = _lines[LineOf(at)];
        var t = _paragraphs[l.Paragraph].Shaped;
        var offset = Math.Clamp(at.Offset, l.Line.Start, l.Line.CaretEnd);
        // the caret looks like the character before it (what typing continues), at the start of a line like the one after it
        var p = t.PieceAt(offset > l.Line.Start ? offset - 1 : offset);
        if (p.Kind == PieceKind.Break) p = t.PieceAt(offset);
        double up = p.Ascent, down = p.Descent;
        if (p.Raise != 0) (up, down) = (up * p.Size / p.Full + p.Raise, down * p.Size / p.Full - p.Raise);
        return ToRoom(new Rect(l.Left + l.Line.XOf(t, offset) - CaretWidth / 2, l.Baseline - up, CaretWidth, Math.Max(1, up + down)));
    }

    public TextPoint HitTest(Point p)
    {
        if (!Frame.ToRoom.IsIdentity)
        {
            var back = Frame.ToRoom;
            back.Invert();
            p = back.Transform(p);
        }
        // the column nearest to the point, in it the line
        var column = _lines[0].Left;
        var nearest = double.PositiveInfinity;
        foreach (var l in _lines)
            if ((p.X < l.Left ? l.Left - p.X : Math.Max(0, p.X - l.Left - Frame.ColumnWidth)) is var away && away < nearest) (column, nearest) = (l.Left, away);
        var best = 0;
        nearest = double.PositiveInfinity;
        for (var i = 0; i < _lines.Length; i++)
        {
            var l = _lines[i];
            if (l.Left != column) continue;
            var away = p.Y < l.Top ? l.Top - p.Y : Math.Max(0, p.Y - l.Top - l.Line.Height);
            if (away < nearest) (best, nearest) = (i, away);
            if (away == 0) break;
        }
        return At(_lines[best], p.X);
    }

    private TextPoint At(PlacedLine l, double x)
    {
        var offset = l.Line.OffsetAt(_paragraphs[l.Paragraph].Shaped, x - l.Left);
        return new TextPoint(l.Paragraph, offset, offset == l.Line.End && !l.Line.Last && !l.Line.Broken);
    }

    public TextPoint? MoveLine(TextPoint from, int lines, double x)
    {
        var i = LineOf(from);
        var to = i + lines;
        if (to < 0 || to >= _lines.Length) return null;
        if (Frame.IsVertical)
        {
            // along the lines the room's y counts
            var back = Frame.ToRoom;
            back.Invert();
            x = back.Transform(new Point(Frame.ToRoom.OffsetX, x)).X;
        }
        else if (Frame.Columns > 1) x += _lines[to].Left - _lines[i].Left;
        return At(_lines[to], x);
    }

    public IReadOnlyList<Rect> BoxesOf(TextPoint from, TextPoint to)
    {
        if ((to.Paragraph, to.Offset).CompareTo((from.Paragraph, from.Offset)) < 0) (from, to) = (to, from);
        var boxes = new List<Rect>();
        for (var i = LineOf(new TextPoint(from.Paragraph, from.Offset)); i < _lines.Length; i++)
        {
            var (paragraph, line, left, top) = _lines[i];
            if (paragraph > to.Paragraph || paragraph == to.Paragraph && line.Start > to.Offset) break;
            var t = _paragraphs[paragraph].Shaped;
            int a = paragraph == from.Paragraph ? Math.Max(from.Offset, line.Start) : line.Start, b = paragraph == to.Paragraph ? Math.Min(to.Offset, line.End) : line.End;
            // the end of a selected paragraph or line shows as a narrow strip, so that empty ones are seen
            var strip = line.Last && paragraph < to.Paragraph || line.Broken && b == line.End;
            var end = Math.Min(b, line.CaretEnd);
            if (a < end)
                foreach (var (l, r) in line.Cover(t, a, end)) boxes.Add(ToRoom(new Rect(left + l, top, Math.Max(0, r - l), line.Height)));
            if (!strip) continue;
            double x = left + line.XOf(t, line.CaretEnd), w = t.PieceAt(line.CaretEnd).Full / 4;
            boxes.Add(ToRoom(new Rect(t.Look.RightToLeft ? x - w : x, top, w, line.Height)));
        }
        return boxes;
    }

    // ───────────── drawing ─────────────

    public Rect BoxOf(int firstParagraph, int lastParagraph)
    {
        var all = Rect.Empty;
        for (var i = _firstLine[Math.Clamp(firstParagraph, 0, _paragraphs.Length)]; i < _lines.Length && _lines[i].Paragraph <= lastParagraph; i++)
        {
            var l = _lines[i];
            var box = BoxOf(l);
            if (l.Line.First && _paragraphs[l.Paragraph].Shaped.Bullet is { } b) box.Union(new Rect(l.Left + l.Line.BulletLeft, l.Top, b.Width, l.Line.Height));
            all.Union(box);
        }
        return all.IsEmpty ? all : ToRoom(all);
    }

    public void Draw(DrawingContext dc) => Draw(dc, 0, _paragraphs.Length - 1);

    public void Draw(DrawingContext dc, int firstParagraph, int lastParagraph)
    {
        var clips = Request.Look.VerticalOverflow is "clip" or "ellipsis" && Frame.HasHeight && Frame.HasWidth;
        if (clips) dc.PushClip(new RectangleGeometry(new Rect(0, 0, Width, Height)).Frozen());
        if (!Frame.ToRoom.IsIdentity) dc.PushTransform(new MatrixTransform(Frame.ToRoom).Frozen());
        new FlowPainter(dc, this).Draw(firstParagraph, lastParagraph);
        if (!Frame.ToRoom.IsIdentity) dc.Pop();
        if (clips) dc.Pop();
    }
}
