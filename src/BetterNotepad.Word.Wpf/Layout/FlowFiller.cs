using System.Windows;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// Puts blocks one under the other into an area until it is full, and finds the place Word would break at: whole lines and rows,
/// no single lines left alone, headings with what follows them.
/// </summary>
internal sealed class FlowFiller(LayoutContext x)
{
    /// <summary>For rounding errors only: a line a hundredth of a point too long goes to the next page in Word too.</summary>
    private const double Epsilon = 0.002;

    /// <summary>Text beside a drawing needs at least this much room (a quarter of an inch).</summary>
    private const double LeastWidth = 18;

    private static readonly List<int> NoNotes = [];

    /// <summary>A line or a table row: the smallest thing a page break goes between. The counts are what stood before it. Whole = a further line of a paragraph kept with the next one: when that one pulls it along, it goes as a whole.</summary>
    private readonly record struct Atom(FlowPos Pos, bool CanBreak, double Bottom, int Items, int Lines, int Rows, int Notes, bool Whole = false);

    public FillResult Fill(IReadOnlyList<Block> blocks, FlowPos start, FillArea a)
    {
        var r = new FillResult { Width = a.Width };
        var atoms = new List<Atom>();
        r.Obstacles.AddRange(a.Obstacles);
        var y = 0.0;
        var previous = a.Above;
        PlacedParagraph? above = null;
        var keepWithNext = false;
        var end = Math.Min(blocks.Count, a.EndBlock);
        for (var b = start.Block; b < end; b++)
        {
            x.Cancel.ThrowIfCancellationRequested();
            var from = b == start.Block ? start : new FlowPos(b);
            if (a.StoryOf is { } storyOf) x.Story = storyOf(b);
            switch (blocks[b])
            {
                case Paragraph p:
                {
                    var t = TextShaper.Shape(x, p, a.Table);
                    var f = t.Format;
                    if (a.Away?.Contains(p) == true && from.AtBlockStart && !(atoms.Count == 0 && !a.Below)) return Cut(new Ended(from, false, FillEnd.Full, !keepWithNext));
                    if (f.Props.Frame is { } frame && !a.InFrame && from.AtBlockStart && PlaceFrame(blocks, ref b, end, frame, a, r, y + (previous is null || atoms.Count == 0 ? 0 : ParagraphSpacing.After(previous)))) continue;
                    if (a.Breaks && f.PageBreakBefore && from.AtBlockStart && (atoms.Count > 0 || a.Below)) return Stop(new FlowPos(b), FillEnd.PageBreak);
                    var item = new PlacedParagraph { Block = b, Text = t, Width = a.Width };
                    if (IsHidden(p, t) && b + 1 < end || p.Text.Length == 0 && (p.Implied && b > 0 || p.Section is not null && b > 0 && blocks[b - 1] is Paragraph { Section: null } || IsDeleted(p) && b + 1 < end || a.InCell && b > 0 && b == blocks.Count - 1 && blocks[b - 1] is Table))
                    {
                        // an empty paragraph that only carries a section break takes no room behind other text, a deleted one nowhere, nor one that is hidden, the file does not have or a cell must have after a table
                        item.Top = y;
                        item.Collapsed = true;
                        foreach (var l in LineBreaker.Break(x, t, a.Width, a.Grid)) item.Lines.Add(new PlacedLine(l, y));
                        r.Items.Add(item);
                        continue;
                    }
                    var (after, before) = !from.AtBlockStart ? (0, 0)
                        : atoms.Count > 0 ? ParagraphSpacing.Parts(x, previous, f)
                        : previous is not null ? (0, ParagraphSpacing.Parts(x, previous, f).Before)
                        : (0, a.KeepTopSpace ? ParagraphSpacing.Before(f, true) : 0);
                    var (edgeTop, edgeBottom) = ParagraphSpacing.Borders(x, above, item, blocks, b, from.AtBlockStart);
                    item.Top = y + after + before + edgeTop;
                    if (item.JoinsAbove) above!.JoinedBelow = item.Top - above.Top - above.Height;
                    r.Items.Add(item);
                    if (p.Objects.Length > 0 && !PlaceFloats(p, t, from, y + after, a, r, atoms.Count == 0 && !a.Below) && !(atoms.Count == 0 && !a.Below)) return Cut(new Ended(from, false, FillEnd.Full, !keepWithNext));
                    if (PlaceLines(t, item, from, a, r, atoms, keepWithNext, before + edgeTop) is { } stop) return stop.Forced ? Stop(stop.Next, stop.End) : Cut(stop);
                    y = item.Top + item.Height + edgeBottom;
                    previous = f;
                    above = item;
                    keepWithNext = f.KeepNext;
                    break;
                }
                case Table { Rows.Length: > 0 } t:
                {
                    var plan = TablePlan.Of(x, this, t, a.Width, a.Table);
                    if (plan.Props.Position is { } floating && a.Page is not null)
                    {
                        if (a.Away?.Contains(t) == true && !(atoms.Count == 0 && !a.Below)) return Cut(new Ended(from, false, FillEnd.Full, !keepWithNext));
                        if (!PlaceFloatingTable(t, plan, b, floating, a, r, y + (previous is null || atoms.Count == 0 ? 0 : ParagraphSpacing.After(previous))) && !(atoms.Count == 0 && !a.Below)) return Cut(new Ended(from, false, FillEnd.Full, !keepWithNext));
                        break;
                    }
                    var gap = previous is null || !from.AtBlockStart ? 0 : ParagraphSpacing.After(previous);
                    var item = new PlacedTable { Block = b, Plan = plan, Left = plan.Left, Top = y + gap };
                    r.Items.Add(item);
                    var held = keepWithNext;
                    var ended = new TableFiller(x, this).Place(item, from, a, Room() - item.Top, atoms.Count == 0 && !a.Below, (pos, canBreak, bottom, notes) =>
                    {
                        if (!(atoms.Count == 0 && !a.Below) && !Fits(item.Top + bottom, item.Top + bottom, notes, a, r)) return false;
                        atoms.Add(new Atom(pos, canBreak && !(pos.AtBlockStart && held), item.Top + bottom, r.Items.Count, 0, item.Rows.Count, r.Notes.Count));
                        r.Notes.AddRange(notes);
                        return true;
                    });
                    if (ended is { } stop) return stop.Forced ? Stop(stop.Next, FillEnd.Full) : Cut(stop with { CanBreak = stop.CanBreak && !(stop.Next.AtBlockStart && held) });
                    y = item.Top + item.Height;
                    previous = null;
                    above = null;
                    keepWithNext = false;
                    break;
                }
            }
        }
        r.Height = y;
        r.Last = previous;
        r.End = FillEnd.Finished;
        r.SpaceBelow = previous is null ? 0 : ParagraphSpacing.After(previous);
        r.Overhang = Overhang();
        return r;

        double Room() => double.IsPositiveInfinity(a.Height) ? a.Height : a.Height - (a.Notes?.HeightWith(r.Notes, false) ?? 0);

        FillResult Stop(FlowPos next, FillEnd how)
        {
            r.Height = r.Items.Count == 0 ? y : r.Items[^1].Top + r.Items[^1].Height;
            r.Next = Closed(next);
            r.End = how;
            r.SpaceBelow = Below();
            r.Overhang = Overhang();
            return r;
        }

        FlowPos Closed(FlowPos next) => r.Items.Count > 0 && r.Items[^1] is PlacedTable t && t.Block == next.Block ? new TableFiller(x, this).Close(t, next, a) : next;

        // what of the last line's spacing may hang into the notes
        double Overhang() => !x.Modern && r.Items.Count > 0 && r.Items[^1] is PlacedParagraph { Lines.Count: > 0 } p ? p.Lines[^1].Line.Height - p.Lines[^1].Line.Needed : 0;

        double Below() => r.Items.Count > 0 && r.Items[^1] is PlacedParagraph { HasEnd: true } p ? ParagraphSpacing.After(p.Text.Format) : 0;

        // the next atom does not fit: go back to the last place where a break is allowed
        FillResult Cut(Ended ended)
        {
            int k = atoms.Count, j = k;
            var canBreak = ended.CanBreak;
            while (j > 0 && !canBreak) canBreak = atoms[--j].CanBreak && j > 0 && !(atoms[j].Whole && atoms[j].Pos.Block != ended.Next.Block);
            // everything hangs together over a whole page: broken where it is full
            if (j == 0 && !a.Below && !ended.CanBreak)
            {
                j = k;
                r.Torn = true;
            }
            if (x.Hyphens?.AtPageEnd == PageEndHyphens.LineMoves && !r.Torn && j > 0 && LineOf(atoms[j - 1]) is { Edges: not null })
            {
                // a line with a divided word does not end the page: it goes to the next one, but only one line does
                var m = j - 1;
                while (m > 0 && !atoms[m].CanBreak) m--;
                if (m > 0 || a.Below) j = m;
            }
            if (j < k) Truncate(atoms[j]);
            else if (r.Items.Count > 0 && r.Items[^1] is PlacedParagraph { Lines.Count: 0 } or PlacedTable { Rows.Count: 0 }) r.Items.RemoveAt(r.Items.Count - 1);
            var next = j < k ? atoms[j].Pos : ended.Next;
            if (x.Hyphens?.AtPageEnd == PageEndHyphens.WordMoves) next = Whole(next);
            r.Floats.RemoveAll(f => f.Block > next.Block || f.Block == next.Block && f.Offset >= next.Offset);
            r.Frames.RemoveAll(f => f.Block >= next.Block);
            r.Obstacles.RemoveAll(o => o.Block > next.Block || o.Block == next.Block && o.Offset >= next.Offset);
            r.Next = Closed(next);
            r.End = FillEnd.Full;
            r.Height = j == 0 ? 0 : atoms[j - 1].Bottom;
            r.SpaceBelow = Below();
            r.Overhang = Overhang();
            return r;
        }

        Line? LineOf(Atom at) => r.Items[at.Items - 1] is PlacedParagraph p && at.Lines < p.Lines.Count ? p.Lines[at.Lines].Line : null;

        // a word divided at the very end goes on as a whole
        FlowPos Whole(FlowPos next)
        {
            if (r.Items.Count == 0 || r.Items[^1] is not PlacedParagraph { Lines.Count: > 0 } p || p.Block != next.Block || p.Lines[^1] is not { Line: { Edges: not null } line } last || p.Lines.Count > 1 && p.Lines[^2].Line.SameRow) return next;
            if (new LineBreaker(x, p.Text, p.Width, a.Grid).Undivided(line) is not { } whole) return next;
            p.Lines[^1] = last with { Line = whole };
            p.Height = last.Top + whole.Height - p.Top;
            return new FlowPos(next.Block, whole.End, whole.NextLead);
        }

        void Truncate(Atom at)
        {
            r.Items.RemoveRange(at.Items, r.Items.Count - at.Items);
            if (r.Items[^1] is PlacedParagraph p)
            {
                p.Lines.RemoveRange(at.Lines, p.Lines.Count - at.Lines);
                if (p.Lines.Count == 0) r.Items.RemoveAt(at.Items - 1);
                else p.Height = p.Lines[^1].Top + p.Lines[^1].Line.Height - p.Top;
                if (r.Items.Count > 0 && r.Items[^1] is PlacedParagraph end) end.JoinedBelow = 0;
            }
            else if (r.Items[^1] is PlacedTable t)
            {
                t.Rows.RemoveRange(at.Rows, t.Rows.Count - at.Rows);
                if (t.Rows.TrueForAll(q => q.Repeated)) r.Items.RemoveAt(at.Items - 1);
                else t.Height = t.Rows[^1].Top + t.Rows[^1].Height;
            }
            r.Notes.RemoveRange(at.Notes, r.Notes.Count - at.Notes);
        }
    }

    /// <summary>All of its text is hidden and its mark too.</summary>
    private static bool IsHidden(Paragraph p, ShapedText t) => p.MarkProps.Hidden == true && Array.TrueForAll(t.Pieces, q => q.Kind == PieceKind.Hidden);

    /// <summary>All of its text and its mark were deleted with change tracking on: nothing of it is left once the change is accepted.</summary>
    private static bool IsDeleted(Paragraph p) => p.MarkProps.Extra is { } e && e.Contains("<w:del ", StringComparison.Ordinal);

    /// <param name="full">Lower edge with the spacing under the line and the paragraph: it may hang over the end of the page, but (since Word 2013) not into notes.</param>
    private bool Fits(double bottom, double full, List<int> notes, FillArea a, FillResult r)
    {
        if (double.IsPositiveInfinity(a.Height)) return true;
        var room = a.Notes?.HeightWith(notes.Count == 0 ? r.Notes : [.. r.Notes, .. notes], notes.Count > 0) ?? 0;
        return (room > 0 && x.Modern ? full : bottom) + room <= a.Height + Epsilon;
    }

    // ───────────── paragraphs ─────────────

    private Ended? PlaceLines(ShapedText t, PlacedParagraph item, FlowPos from, FillArea a, FillResult r, List<Atom> atoms, bool heldByAbove, double before)
    {
        var f = t.Format;
        var y = item.Top;
        List<PlacedLine> all;
        if (r.Obstacles.Exists(o => o.Area.Bottom > item.Top - before)) all = AroundObstacles(t, from.Offset, from.Row, item.Top, before, a, r.Obstacles);
        else
        {
            var ready = LineBreaker.Break(x, t, a.Width, a.Grid);
            // the part before was broken at another width (unequal columns, another section): the rest makes lines of its own
            if (from.Offset > 0 && !Array.Exists(ready, l => l.Start == from.Offset && l.LeadFrom == from.Row)) ready = LineBreaker.BreakFrom(x, t, a.Width, a.Grid, from.Offset, from.Row);
            all = new List<PlacedLine>(ready.Length);
            foreach (var l in ready)
            {
                if (l.Start < from.Offset || l.Start == from.Offset && l.LeadFrom < from.Row) continue;
                all.Add(new PlacedLine(l, y));
                y += l.Height;
            }
        }
        int row = -1, rows = all.Count(l => !l.Line.SameRow);
        for (var i = 0; i < all.Count; i++)
        {
            var (line, top) = all[i];
            // parts of a line on both sides of a drawing belong together
            var startsRow = i == 0 || !all[i - 1].Line.SameRow;
            if (startsRow) row++;
            // no first line left behind alone, no last one carried over alone
            // (in table cells only since Word 2013)
            var can = startsRow && (line.First ? !heldByAbove : !f.KeepLines && !(f.WidowControl && (!a.InCell || x.Modern) && (row == 1 && all[0].Line.First || row == rows - 1 && !(i > 0 && LeavesTwo(t, all[i - 1].Line, a)))));
            // before Word 2013 a heading stays behind when a drawing across the whole width pushes the text after it away
            if (line.First && startsRow && heldByAbove && !x.Modern && top > item.Top + 0.01) can = true;
            var pos = line.First && startsRow ? new FlowPos(item.Block) : new FlowPos(item.Block, line.Start, line.LeadFrom);
            var notes = NotesIn(t, line);
            // above notes the space after the paragraph has to fit too, at the end of a page without notes it may be cut
            var full = top + line.Height + (line.Last ? ParagraphSpacing.After(f) : 0);
            if (!(atoms.Count == 0 && !a.Below && !(a.Further && notes.Count > 0)) && (!Fits(top + line.Needed, full, notes, a, r) || a.Away is { Count: > 0 } away && t.Paragraph.Objects.Any(o => o.Offset >= line.Start && o.Offset < line.End && away.Contains(o.Object)))) return new Ended(pos, false, FillEnd.Full, can);
            atoms.Add(new Atom(pos, can, top + line.Height, r.Items.Count, item.Lines.Count, 0, r.Notes.Count, f.KeepNext && !line.First));
            item.Lines.Add(all[i]);
            item.Height = top + line.Height - item.Top;
            r.Notes.AddRange(notes);
            var after = line.Last ? new FlowPos(item.Block + 1) : new FlowPos(item.Block, line.End, line.NextLead);
            // a note that does not fit completely fills the page: it goes on on the next one
            if (notes.Count > 0 && a.Notes is not null && (x.Modern ? full : top + line.Needed) + a.Notes.HeightWith(r.Notes, false) > a.Height + Epsilon) return new Ended(after, true, FillEnd.Full);
            if (a.Breaks && line.Break is Paragraph.PageBreak or Paragraph.ColumnBreak) return new Ended(after, true, line.Break == Paragraph.PageBreak ? FillEnd.PageBreak : FillEnd.ColumnBreak);
        }
        return null;
    }

    /// <summary>Whether the text after a line fills two more once the word divided at its end goes to the next page as a whole.</summary>
    private bool LeavesTwo(ShapedText t, Line line, FillArea a) => x.Hyphens?.AtPageEnd == PageEndHyphens.WordMoves && line.Edges is not null
        && new LineBreaker(x, t, a.Width, a.Grid).Undivided(line) is { } whole && LineBreaker.BreakFrom(x, t, a.Width, a.Grid, whole.End, whole.NextLead).Length > 1;

    private static List<int> NotesIn(ShapedText t, Line line)
    {
        List<int>? list = null;
        foreach (var o in t.Paragraph.Objects)
            if (o.Offset >= line.Start && o.Offset < line.End && o.Object is NoteReference { Endnote: false } n) (list ??= []).Add(n.Id);
        return list ?? NoNotes;
    }

    // ───────────── text around drawings ─────────────

    private List<PlacedLine> AroundObstacles(ShapedText t, int offset, int lead, double top, double before, FillArea a, List<Obstacle> obstacles)
    {
        var breaker = new LineBreaker(x, t, a.Width, a.Grid);
        var result = new List<PlacedLine>();
        double y = top, guess = t.Mark.Ascent + t.Mark.Descent;
        var at = offset;
        for (var rounds = 0; rounds < 20000; rounds++)
        {
            var first = at == 0 && result.Count == 0;
            double indent = breaker.StartOf(first) - breaker.StartOf(false), left = breaker.StartOf(false), right = breaker.EndEdge;
            // the space before a paragraph belongs to it: a drawing across the whole width that reaches into it pushes the paragraph down too
            var free = first && before > 0 && Free(y - before, y + guess, Math.Min(left, left + indent), right, obstacles, out var over) is { Count: 0 } && over > y - before ? [] : Free(y, y + guess, Math.Min(left, left + indent), right, obstacles, out over);
            // the first line's indent counts from the drawing's edge
            if (free.Count > 0) free[0] = (free[0].Left > Math.Min(left, left + indent) + 0.01 ? Math.Max(free[0].Left, left) + indent : left + indent, free[0].Right);
            if (free.Count == 0)
            {
                // a paragraph that cannot begin where it should begins below the drawing, with its space before it
                y = Math.Max(over + (first ? before : 0), y + 0.5);
                continue;
            }
            var row = new List<Line>();
            // with text on both sides of a drawing no word is divided
            var hyphens = free.Count > 1 ? int.MaxValue : result.Count > 0 ? result[^1].Line.HyphensInRow : 0;
            var from = at;
            var part = lead;
            for (var k = 0; k < free.Count; k++)
            {
                var line = breaker.Next(from, first && row.Count == 0, free[k].Left, free[k].Right, part, hyphens);
                // a stretch too narrow for the next word stays empty
                if (line.Cut && free[k].Right - free[k].Left < right - left - 0.01) continue;
                row.Add(line);
                from = line.End;
                part = line.NextLead;
                if (line.Last || line.Break != '\0') break;
            }
            if (row.Count == 0)
            {
                y = Math.Max(over, y + 0.5);
                continue;
            }
            double height = row.Max(l => l.Height), needed = row.Max(l => l.Needed), ascent = row.Max(l => l.Ascent);
            // a higher line than guessed may touch the next drawing: once more with the real height
            if (needed > guess + 0.01 && Free(y, y + needed, Math.Min(left, left + indent), right, obstacles, out _) is var again && (again.Count != free.Count || again.Where((f, i) => Math.Abs(f.Right - free[i].Right) > 0.01 || i > 0 && Math.Abs(f.Left - free[i].Left) > 0.01).Any() || again.Count > 0 && again[0].Left > free[0].Left - indent + 0.01 && again[0].Left > left + 0.01))
            {
                guess = needed;
                continue;
            }
            for (var k = 0; k < row.Count; k++)
            {
                if (row.Count > 1) (row[k].Height, row[k].Ascent, row[k].Needed, row[k].SameRow) = (height, ascent, needed, k + 1 < row.Count);
                result.Add(new PlacedLine(row[k], y));
            }
            y += height;
            at = from;
            lead = part;
            guess = needed;
            if (row[^1].Last) break;
        }
        return result;
    }

    /// <summary>Free stretches between two heights; <paramref name="below"/> = where the first of the drawings in the way ends.</summary>
    private static List<(double Left, double Right)> Free(double top, double bottom, double left, double right, List<Obstacle> obstacles, out double below)
    {
        var free = new List<(double Left, double Right)> { (left, right) };
        below = double.PositiveInfinity;
        var touched = false;
        foreach (var o in obstacles)
        {
            if (o.Area.Bottom <= top + 0.01 || o.Area.Top >= bottom - 0.01) continue;
            if (o.Wrap == "topAndBottom")
            {
                // only in the columns it reaches into
                if (o.Area.Right <= left + 0.01 || o.Area.Left >= right - 0.01) continue;
                below = o.Area.Bottom;
                return [];
            }
            var (l, r) = Reach(o, top, bottom);
            if (l >= r || r <= left || l >= right) continue;
            below = Math.Min(below, o.Area.Bottom);
            touched = true;
            var next = new List<(double, double)>();
            foreach (var (fl, fr) in free)
            {
                if (r <= fl || l >= fr)
                {
                    next.Add((fl, fr));
                    continue;
                }
                double before = l - fl, after = fr - r;
                var side = o.Side == "largest" ? before >= after ? "left" : "right" : o.Side;
                if (side != "right" && before > 0) next.Add((fl, l));
                if (side != "left" && after > 0) next.Add((r, fr));
            }
            free = next;
        }
        if (touched) free.RemoveAll(f => f.Right - f.Left < Math.Min(LeastWidth, right - left) - 0.01);
        return free;
    }

    /// <summary>How wide an obstacle is between two heights: its box, or its outline there.</summary>
    private static (double Left, double Right) Reach(Obstacle o, double top, double bottom)
    {
        if (o.Outline is not { Length: > 2 } outline || o.Wrap is not ("tight" or "through")) return (o.Area.Left, o.Area.Right);
        double l = double.PositiveInfinity, r = double.NegativeInfinity;
        var box = o.Box;
        for (var i = 0; i < outline.Length; i++)
        {
            Point p = At(outline[i]), q = At(outline[(i + 1) % outline.Length]);
            if (p.Y > q.Y) (p, q) = (q, p);
            if (q.Y < top || p.Y > bottom) continue;
            Take(p.Y >= top ? p.X : Cross(p, q, top));
            Take(q.Y <= bottom ? q.X : Cross(p, q, bottom));
        }
        return (l - (box.Left - o.Area.Left), r + (o.Area.Right - box.Right));

        Point At(Point f) => new(box.Left + f.X * box.Width, box.Top + f.Y * box.Height);

        static double Cross(Point p, Point q, double y) => p.X + (q.X - p.X) * (y - p.Y) / Math.Max(1e-9, q.Y - p.Y);

        void Take(double at) => (l, r) = (Math.Min(l, at), Math.Max(r, at));
    }

    // ───────────── drawings, frames, floating tables ─────────────

    /// <summary>False when a drawing text flows around would hang over the end of the text area: Word 2013 moves the whole paragraph to the next page then.</summary>
    /// <param name="top">Where drawings placed from the paragraph start: above the space before it.</param>
    /// <param name="begins">The area begins with this paragraph: what hangs on its first line has to stay.</param>
    private bool PlaceFloats(Paragraph p, ShapedText t, FlowPos from, double top, FillArea a, FillResult r, bool begins)
    {
        var fits = true;
        foreach (var o in p.Objects)
        {
            if (o.Offset < from.Offset || o.Object is not DrawingObject d || DrawingPlace.Of(d) is not { Inline: false } place) continue;
            if (t.Pieces[t.PieceIndexAt(o.Offset)].Kind == PieceKind.Hidden) continue;
            if (a.Away?.Contains(d) == true && !(begins && o.Offset < Array.Find(LineBreaker.Break(x, t, a.Width, a.Grid), l => l.End > from.Offset || l.Last)!.End)) continue;
            var piece = DrawingPlace.Create(x, d, place, place.SizeOn(a.Page));
            var from2 = place.VFrom == "line" ? LineTop(t, o.Offset, a, r.Items[^1].Top) : top;
            var (box, origin) = FloatPlacer.Place(place, piece, a, from2, !x.Modern && place.Wrap != "none");
            // found in an earlier round: it stays there, although it may have pushed its own paragraph on
            if (r.Obstacles.Find(k => k.Block < 0 && ReferenceEquals(k.Source, d)) is { } known) box = known.Box;
            r.Floats.Add(new PlacedFloat { Object = d, Place = place, Piece = piece, Block = from.Block, Offset = o.Offset, Bounds = box, Origin = origin });
            if (place.Wrap == "none") continue;
            // text also keeps out of what a rotation, shadow or outline adds
            Thickness m = place.Distance, e = place.Outline is null ? place.Effect : default;
            // one turned by about a quarter keeps its place, but text flows around it as it lies there
            var area = piece is ITextHolder { Angle: var turn } && Math.Abs(turn % 180) is >= 45 and < 135 ? new Rect(box.X + (box.Width - box.Height) / 2, box.Y + (box.Height - box.Width) / 2, box.Height, box.Width) : box;
            // the outline is given in parts of what is seen
            var outline = area == box || box.Width <= 0 || box.Height <= 0 ? place.Outline : place.Outline?.Select(p => new Point((area.X + p.X * area.Width - box.X) / box.Width, (area.Y + p.Y * area.Height - box.Y) / box.Height)).ToArray();
            Block(r, new Obstacle(new Rect(area.Left - m.Left - e.Left, area.Top - m.Top - e.Top, area.Width + m.Left + m.Right + e.Left + e.Right, area.Height + m.Top + m.Bottom + e.Top + e.Bottom), place.Wrap, place.Side, outline, box, d) { Block = from.Block, Offset = o.Offset });
            if (x.Modern && a.Page is not null && place.VAlign is null && place.VFrom is "paragraph" or "line" && box.Bottom > a.Height + 0.01) fits = false;
        }
        return fits;
    }

    /// <summary>The line a character stands in, as far as it can be told before the drawing itself pushes the text around.</summary>
    private double LineTop(ShapedText t, int offset, FillArea a, double top)
    {
        foreach (var l in LineBreaker.Break(x, t, a.Width, a.Grid))
        {
            if (offset < l.End || l.Last) break;
            top += l.Height;
        }
        return top;
    }

    private static void Block(FillResult r, Obstacle o)
    {
        var known = r.Obstacles.FindIndex(k => ReferenceEquals(k.Source, o.Source));
        if (known >= 0) r.Obstacles[known] = o;
        else r.Obstacles.Add(o);
    }

    /// <summary>A text frame or drop cap: the following paragraphs with the same frame go into it together.</summary>
    private bool PlaceFrame(IReadOnlyList<Block> blocks, ref int b, int end, FrameProps frame, FillArea a, FillResult r, double y)
    {
        if (a.Page is null && frame.DropCap is null) return false;
        var last = b + 1;
        var anchor = blocks[b];
        while (last < end && blocks[last] is Paragraph q && x.Styles.Resolve(q.Props, a.Table).Props.Frame == frame) last++;
        var width = frame.Width is { } w ? w / 20.0 : a.Width;
        var content = Fill(blocks, new FlowPos(b), new FillArea { Width = width, EndBlock = last, Grid = a.Grid, Table = a.Table, InFrame = true });
        if (frame.Width is null)
        {
            // as wide as its text, which is then laid out once more in exactly that width
            width = Math.Min(width, NaturalWidth(content) + 0.01);
            content = Fill(blocks, new FlowPos(b), new FillArea { Width = width, EndBlock = last, Grid = a.Grid, Table = a.Table, InFrame = true });
        }
        double height = content.Height, hSpace = frame.HSpace / 20.0, vSpace = frame.VSpace / 20.0;
        if (frame.Height is { } h) height = frame.HeightRule == "exact" ? h / 20.0 : Math.Max(height, h / 20.0);
        var box = FloatPlacer.PlaceFrame(frame, width, height, a, y);
        if (r.Obstacles.Find(k => k.Block < 0 && ReferenceEquals(k.Source, anchor)) is { } known) box.Location = known.Box.Location;
        r.Frames.Add(new PlacedFrame { Content = content, Block = b, Bounds = box });
        var side = x.Styles.Resolve(((Paragraph)blocks[b]).Props, a.Table).Props.Borders;
        double left = hSpace + ParagraphSpacing.Outside(side?.Left), right = hSpace + ParagraphSpacing.Outside(side?.Right);
        Block(r, new Obstacle(new Rect(box.Left - left, box.Top - vSpace, box.Width + left + right, box.Height + 2 * vSpace), frame.Wrap is "notBeside" or "none" ? "topAndBottom" : "square", "bothSides", null, box, blocks[b]) { Block = b });
        b = last - 1;
        return true;
    }

    /// <summary>The widest line: how wide a box is that fits its text.</summary>
    /// <param name="alone">The room was only for measuring: what a line stands off the start because of its alignment does not count.</param>
    public static double NaturalWidth(FillResult r, bool alone = false)
    {
        var w = 0.0;
        foreach (var i in r.Items)
        {
            if (i is PlacedParagraph p)
                foreach (var l in p.Lines) w = Math.Max(w, StartOf(p.Text.Format, l.Line) + l.Line.Width + p.Text.Format.IndentEnd);
            else if (i is PlacedTable t) w = Math.Max(w, t.Left + t.Plan.Width);
        }
        return Math.Max(1, w);

        double StartOf(ParaFormat f, Line l) => alone && (f.RightToLeft || f.Align is ParaAlign.Center or ParaAlign.Right) ? f.IndentStart + (l.First ? f.IndentFirst : 0) : l.Left;
    }

    /// <summary>False when it would hang over the end of the text area: it goes to the next page then, with the text behind it.</summary>
    private bool PlaceFloatingTable(Table t, TablePlan plan, int b, TablePosition pos, FillArea a, FillResult r, double y)
    {
        var item = new PlacedTable { Block = b, Plan = plan, Left = 0, Floating = true };
        var content = new FillResult { Width = plan.Width };
        content.Items.Add(item);
        new TableFiller(x, this).Place(item, new FlowPos(b), new FillArea { Width = a.Width, Grid = a.Grid, Table = a.Table }, double.PositiveInfinity, true, static (_, _, _, _) => true);
        content.Height = item.Height;
        // the place is that of the outer lines, in old documents that of the text in the first and last cell
        var box = FloatPlacer.PlaceTable(pos, plan.Before + plan.Width + plan.Behind, item.Height, a, y);
        box = new Rect(box.X + plan.Before, box.Y, plan.Width, box.Height);
        if (r.Obstacles.Find(k => k.Block < 0 && ReferenceEquals(k.Source, t)) is { } known) box.Location = known.Box.Location;
        r.Frames.Add(new PlacedFrame { Content = content, Block = b, Bounds = box });
        Block(r, new Obstacle(new Rect(box.Left - plan.EdgeLeft - pos.LeftFromText / 20.0, box.Top - pos.TopFromText / 20.0, box.Width + plan.EdgeLeft + plan.EdgeRight + (pos.LeftFromText + pos.RightFromText) / 20.0,
            box.Height + (pos.TopFromText + pos.BottomFromText) / 20.0), "square", "bothSides", null, box, t) { Block = b });
        return pos.VAnchor is "page" or "margin" || pos.YAlign is not null || box.Bottom <= a.Height + 0.01;
    }
}
