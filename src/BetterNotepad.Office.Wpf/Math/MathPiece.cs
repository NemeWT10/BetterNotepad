using System.Collections.Immutable;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>
/// Draws equations: the factory the Word layout uses. One instance per document (it holds the document's settings for
/// equations); safe on any thread.
/// </summary>
public sealed class MathFactory(MathSettings? settings = null) : IMathFactory
{
    public MathSettings Settings { get; } = settings ?? MathSettings.Default;

    /// <summary>Empty slots show as dotted boxes, as on Word's screen; off for paper and PDF.</summary>
    public bool ShowPlaceholders { get; init; } = true;

    public IPiece Create(XElem math, double fontSize, Color color, bool display, double maxWidth) => Create(OmmlReader.Read(math), fontSize, color, display, maxWidth);

    public MathPiece Create(MathEquation equation, double fontSize, Color color, bool display, double maxWidth) =>
        new(equation, Settings, fontSize, color, display, maxWidth, ShowPlaceholders, false);

    internal MathPiece CreateForEditing(MathEquation equation, double fontSize, Color color, bool display, double maxWidth) =>
        new(equation, Settings, fontSize, color, display, maxWidth, true, true);

    /// <summary>
    /// An equation in a line of text, cut where the line may end: Word breaks such equations behind +, −, = and the like, also
    /// inside brackets. Put next to each other with their <see cref="MathSegment.SpaceBefore"/>, the segments look like the piece
    /// <see cref="Create(MathEquation, double, Color, bool, double)"/> makes; at the beginning of a line the space is left out.
    /// </summary>
    public IReadOnlyList<MathSegment> CreateSegments(MathEquation equation, double fontSize, Color color)
    {
        var size = equation.FontSize ?? fontSize;
        var font = MathFont.Get(Settings.Font);
        var layouter = new MathLayouter(font, Settings, size, color) { Inline = true };
        var list = new List<MathSegment>();
        foreach (var line in equation.Lines)
        {
            var row = layouter.Row(line, MathStyle.Text);
            if (row.Placeholder is not null)
            {
                list.Add(new MathSegment(row, [new MathLayouter.Piece { Atom = new Atom { Box = row }, Box = row, End = row.Width, Ascent = row.Ascent, Descent = row.Descent }], 0, false, font.MathLeading * size, ShowPlaceholders));
                continue;
            }
            var pieces = layouter.Cut(row);
            for (int from = 0, to; from < pieces.Count; from = to)
            {
                for (to = from + 1; to < pieces.Count && !pieces[to].MayBreak && !pieces[to].MustBreak; to++) { }
                list.Add(new MathSegment(row, pieces[from..to], from == 0 ? 0 : pieces[from].X - pieces[from - 1].End, pieces[from].MustBreak, font.MathLeading * size, ShowPlaceholders));
            }
        }
        return list;
    }

    /// <summary>Forgets the loaded math fonts (the last Office tab was closed).</summary>
    public static void Trim() => MathFont.Trim();
}

/// <summary>A part of an equation in a line of text that stays together (see <see cref="MathFactory.CreateSegments"/>).</summary>
public sealed class MathSegment : IPiece
{
    private readonly Action<DrawingContext>[] _drawing;

    internal MathSegment(RowBox row, List<MathLayouter.Piece> pieces, double before, bool forced, double leading, bool placeholders)
    {
        SpaceBefore = Math.Max(0, before);
        MustBreakBefore = forced;
        var origin = X = pieces[0].X;
        Width = pieces[^1].End - origin;
        double ascent = pieces.Max(p => p.Ascent) + leading, descent = pieces.Max(p => p.Descent);
        Baseline = Math.Max(row.TextAscent, ascent);
        Height = Baseline + Math.Max(row.TextDescent, descent);
        var painter = new MathPainter { ShowsPlaceholders = placeholders };
        foreach (var p in pieces) p.Box.Paint(painter, p.X - origin, Baseline - p.Rise);
        _drawing = painter.Finish();
    }

    public double Width { get; }
    public double Height { get; }
    public double Baseline { get; }

    /// <summary>Where it begins in the undivided piece: a click on the segment is one there, this much further right.</summary>
    public double X { get; }

    /// <summary>The gap to the segment before it, when both are on one line.</summary>
    public double SpaceBefore { get; }

    /// <summary>A line break inside the equation stands before it.</summary>
    public bool MustBreakBefore { get; }

    public void Draw(DrawingContext dc)
    {
        foreach (var d in _drawing) d(dc);
    }
}

/// <summary>
/// A laid out equation. A display equation with a finite width takes the whole line and stands in it as its justification says;
/// everything else is as wide as its content.
/// </summary>
public sealed class MathPiece : IPiece
{
    private readonly Action<DrawingContext>[] _drawing;
    private readonly (RowBox Row, double X, double Y)[] _lines;

    internal MathPiece(MathEquation equation, MathSettings settings, double fontSize, Color color, bool display, double maxWidth, bool placeholders, bool editing)
    {
        Equation = equation;
        // the runs' own size (w:sz) wins over the size of the paragraph
        FontSize = equation.FontSize ?? fontSize;
        var font = MathFont.Get(settings.Font);
        var layouter = new MathLayouter(font, settings, FontSize, color) { Inline = !display };
        var style = display ? MathStyle.Display : MathStyle.Text;
        double left = display ? settings.LeftMargin : 0, line = maxWidth - left - (display ? settings.RightMargin : 0);
        if (!(line > FontSize)) line = double.IsNaN(line) ? double.PositiveInfinity : Math.Max(FontSize, maxWidth);
        layouter.LineWidth = display ? line : double.PositiveInfinity;
        var rows = new RowBox[equation.Lines.Length];
        for (var i = 0; i < rows.Length; i++)
        {
            rows[i] = layouter.Row(equation.Lines[i], style);
            layouter.Break(rows[i], line, display);
        }

        // lines of several equations are aligned at their marked operators, or move together as a group
        double[] offset = new double[rows.Length];
        var marks = rows.Select(r => r.Atoms.Find(a => a.AlignAt)).ToArray();
        if (rows.Length > 1 && marks.Any(m => m is not null))
        {
            var at = marks.Max(m => m?.X ?? 0);
            for (var i = 0; i < rows.Length; i++) offset[i] = marks[i] is { } m ? at - m.X : 0;
        }
        var group = rows.Select((r, i) => r.Width + offset[i]).DefaultIfEmpty(0).Max();
        var full = display && !double.IsInfinity(maxWidth);
        var jc = equation.Justification ?? settings.Justification;
        ContentWidth = group;
        Width = full ? Math.Max(maxWidth, group) : group;
        var free = full ? Math.Max(0, line - group) : 0;
        _lines = new (RowBox, double, double)[rows.Length];
        double y = 0, top = 0, bottom = 0;
        for (var i = 0; i < rows.Length; i++)
        {
            var r = rows[i];
            var x = (full ? left : 0) + jc switch
            {
                MathJustification.Left => offset[i],
                MathJustification.Right => free + offset[i],
                MathJustification.Center when full && marks.All(m => m is null) => (line - r.Width) / 2,
                _ => free / 2 + offset[i],
            };
            // tall equations keep a little room above
            double ascent = Math.Max(r.Ascent + font.MathLeading * FontSize, r.TextAscent), descent = Math.Max(r.Descent, r.TextDescent);
            if (i == 0) top = ascent;
            else y += bottom + ascent;
            _lines[i] = (r, Math.Max(0, x), y);
            bottom = descent;
        }
        ContentLeft = _lines.Min(l => l.X);
        Baseline = top;
        Height = top + y + bottom;

        var painter = new MathPainter { ShowsPlaceholders = placeholders, ShowsHidden = editing };
        foreach (var (row, x, ly) in _lines) row.Paint(painter, x, top + ly);
        _drawing = painter.Finish();
    }

    public MathEquation Equation { get; }

    /// <summary>The size it was laid out in: the runs' own, else the one of the paragraph.</summary>
    public double FontSize { get; }

    public double Width { get; }
    public double Height { get; }
    public double Baseline { get; }

    /// <summary>The part of <see cref="Width"/> the equation itself takes.</summary>
    public double ContentLeft { get; }
    public double ContentWidth { get; }

    internal IReadOnlyList<(RowBox Row, double X, double Y)> Lines => _lines;

    public void Draw(DrawingContext dc)
    {
        foreach (var d in _drawing) d(dc);
    }

    // ───────────── places ─────────────

    /// <summary>The slot a place is in: its box and where its baseline begins (y down from the top of the piece).</summary>
    internal (RowBox Row, double X, double Y)? Find(MathPlace place)
    {
        if (place.Line >= _lines.Length) return null;
        var (row, x, y) = _lines[place.Line];
        y += Baseline;
        foreach (var step in place.Steps)
        {
            if (row.AtomAt(step.Offset) is not { Box: StructureBox s } atom || step.Slot >= s.Slots.Length || s.Slots[step.Slot] is not { Row: { } inner } slot) return null;
            y += row.LineY(atom.Line) - slot.Y;
            x += atom.X + slot.X;
            row = inner;
        }
        return (row, x, y);
    }

    /// <summary>Where the caret stands for a place: a line from (X, Top) of this height.</summary>
    public Rect CaretAt(MathPlace place)
    {
        if (Find(place) is not var (row, x, y)) return new Rect(0, 0, 0, Height);
        var o = Math.Clamp(place.Offset, 0, row.Stops.Length - 1);
        y += row.LineY(row.StopLines[Math.Min(o, row.StopLines.Length - 1)]);
        double top = Math.Clamp(y - row.TextAscent * 0.86, 0, Height), bottom = Math.Clamp(y + row.TextDescent, top, Math.Max(top, Height));
        return new Rect(x + row.Stops[o], top, 0, bottom - top);
    }

    /// <summary>The areas a selection covers (one per line).</summary>
    public IReadOnlyList<Rect> Areas(MathPlace row, int from, int to)
    {
        var list = new List<Rect>();
        if (from >= to || Find(row) is not var (box, x, y)) return list;
        foreach (var group in box.Atoms.Where(a => a.Start >= from && a.Start < to || a.Start < from && a.Start + a.Length > from).GroupBy(a => a.Line))
        {
            double left = group.Min(a => a.X), right = group.Max(a => a.End), ascent = box.TextAscent * 0.86, descent = box.TextDescent;
            foreach (var a in group)
            {
                if (a.IsMark) continue;
                ascent = Math.Max(ascent, a.Box.Ascent);
                descent = Math.Max(descent, a.Box.Descent);
            }
            var ly = y + box.LineY(group.Key);
            list.Add(new Rect(x + left, ly - ascent, Math.Max(0, right - left), ascent + descent));
        }
        return list;
    }

    /// <summary>The place nearest to a point of the piece.</summary>
    public MathPlace HitTest(Point p)
    {
        var line = 0;
        while (line + 1 < _lines.Length && p.Y > Baseline + _lines[line + 1].Y - Math.Max(_lines[line + 1].Row.Ascent, _lines[line + 1].Row.TextAscent)) line++;
        var (row, x, y) = _lines[line];
        return Hit(row, p.X - x, p.Y - Baseline - y, new MathPlace(line, [], 0));
    }

    /// <param name="row">The row.</param>
    /// <param name="x">From its left edge.</param>
    /// <param name="y">From its baseline, down.</param>
    /// <param name="place">The place of the row's beginning.</param>
    private static MathPlace Hit(RowBox row, double x, double y, MathPlace place)
    {
        if (row.Row.IsEmpty) return place;
        var line = 0;
        while (line + 1 < row.Lines.Count && y > row.Lines[line + 1].Y - row.Lines[line + 1].Ascent) line++;
        // brackets that go over several lines take the clicks on all of them
        foreach (var a in row.Atoms)
        {
            if (a.Box is not StructureBox { Slots: [{ Row: { Lines.Count: > 1 } inside } slot] }) continue;
            int k = line - a.Line, last = inside.Lines.Count - 1;
            double ix = x - a.X - slot.X;
            if (k >= 0 && k <= last && (k > 0 || ix >= 0) && (k < last || ix <= inside.Lines[k].Left + inside.Lines[k].Width)) return Hit(inside, ix, y - row.LineY(a.Line), place.Into(a.Start, 0));
        }
        y -= row.LineY(line);
        foreach (var a in row.Atoms)
        {
            if (a.Line != line || a.Box is not StructureBox s || x < a.X || x > a.End) continue;
            double dx = x - a.X, best = double.MaxValue;
            var slot = -1;
            for (var i = 0; i < s.Slots.Length; i++)
            {
                if (s.Slots[i] is not { Row: { } r } at) continue;
                double top = -at.Y - Math.Max(r.Ascent, 1), bottom = -at.Y + Math.Max(r.Descent, 1);
                double ox = Math.Max(0, Math.Max(at.X - dx, dx - at.X - r.Width)), oy = Math.Max(0, Math.Max(top - y, y - bottom));
                if (ox * ox + oy * oy is var d && d < best)
                {
                    best = d;
                    slot = i;
                }
            }
            if (slot < 0) break;
            // the very edge of a structure means the place next to it
            if (a.Box.Width > 6 && (dx < 1 || a.End - x < 1)) break;
            var (inner, sx, sy) = s.Slots[slot];
            return Hit(inner!, dx - sx, y + sy, place.Into(a.Start, slot));
        }
        int nearest = 0;
        var distance = double.MaxValue;
        for (var i = 0; i < row.Stops.Length; i++)
        {
            if (row.StopLines[i] != line || row.AtomAt(i) is { } inside && inside.Start != i) continue;
            if (Math.Abs(row.Stops[i] - x) is var d && d < distance)
            {
                distance = d;
                nearest = i;
            }
        }
        return place with { Offset = nearest };
    }

    /// <summary>The place in a given row whose caret is nearest to an x of the piece.</summary>
    internal MathPlace Nearest(MathPlace row, double x) => Find(row) is var (box, bx, _) ? row with { Offset = NearestStop(box, x - bx) } : row with { Offset = 0 };

    private static int NearestStop(RowBox box, double x)
    {
        var best = 0;
        for (var i = 1; i < box.Stops.Length; i++)
            if (Math.Abs(box.Stops[i] - x) < Math.Abs(box.Stops[best] - x) && (box.AtomAt(i) is not { } a || a.Start == i)) best = i;
        return best;
    }
}
