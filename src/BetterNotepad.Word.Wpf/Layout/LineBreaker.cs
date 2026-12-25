using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Lines of the document grid of a section: 0 = no grid.</summary>
internal readonly record struct Grid(double Pitch)
{
    public static readonly Grid None = default;
}

/// <summary>
/// Breaks a shaped paragraph into lines the way Word does: a line fits when its design widths do, trailing spaces hang over the
/// edge, and (Word 2013 rules) justified lines take one more word when their spaces only have to give up to a quarter for it.
/// </summary>
internal sealed class LineBreaker(LayoutContext x, ShapedText t, double columnWidth, Grid grid)
{
    private const double Epsilon = 0.0005;

    private readonly ParaFormat _f = t.Format;
    private readonly string _text = t.Text;

    /// <summary>All lines at the column's full width, kept with the shaped text.</summary>
    public static Line[] Break(LayoutContext x, ShapedText t, double columnWidth, Grid grid)
    {
        if (t.Broken is { } b && b.Width == columnWidth && b.Pitch == grid.Pitch) return b.Lines;
        var array = BreakFrom(x, t, columnWidth, grid, 0);
        t.Broken = (columnWidth, grid.Pitch, array);
        return array;
    }

    /// <summary>The lines from a character on, wherever lines began before it.</summary>
    /// <param name="lead">The segment an equation right before that character goes on with.</param>
    public static Line[] BreakFrom(LayoutContext x, ShapedText t, double columnWidth, Grid grid, int at, int lead = 0)
    {
        var breaker = new LineBreaker(x, t, columnWidth, grid);
        var lines = new List<Line>();
        do
        {
            var first = at == 0 && lines.Count == 0;
            var line = breaker.Next(at, first, breaker.StartOf(first), breaker.EndEdge, lead, lines.Count == 0 ? 0 : lines[^1].HyphensInRow);
            lines.Add(line);
            at = line.End;
            lead = line.NextLead;
        }
        while (!lines[^1].Last);
        return [.. lines];
    }

    /// <summary>Where text begins, from the column's start edge.</summary>
    public double StartOf(bool first) => _f.IndentStart + (first ? _f.IndentFirst : 0);

    public double EndEdge => columnWidth - _f.IndentEnd;

    /// <summary>State of the line up to a place where it may end.</summary>
    private struct Mark
    {
        public int End, TextEnd, Spaces;
        public double Position, SpaceWidth;
        public bool Hyphen;
        /// <summary>From the end of the last letter to its hyphen.</summary>
        public double Closer;
    }

    private struct PendingTab
    {
        public int Index;
        public string Kind;
        public double Start, Stop, After;
        public bool DecimalSeen;
    }

    /// <summary>A hyphenated line once more with its last word whole; null = nothing but that word stands in it.</summary>
    public Line? Undivided(Line line)
    {
        var whole = Next(line.Start, line.First, line.Edges!.Item1, line.Edges.Item2, line.LeadFrom, int.MaxValue);
        return whole.Cut || whole.End > line.End ? null : whole;
    }

    /// <summary>The line starting at a character, between two edges (measured from the column's start edge).</summary>
    /// <param name="hyphens">How many lines right above it end with a hyphen; the highest number = no word of this one is divided.</param>
    public Line Next(int start, bool first, double left, double right, int lead = 0, int hyphens = 0)
    {
        var line = new Line { Start = start, First = first, StretchFrom = start, LeadFrom = lead, HyphensInRow = hyphens };
        if (right - left < 1) right = left + 1;
        double pos = left, limit = right;
        List<TabPlace>? tabs = null;
        if (first && t.Label is { } label) pos = PlaceLabel(line, label, left);
        var textLeft = pos;

        PendingTab? pending = null;
        Mark now = new() { End = start, TextEnd = start, Position = pos }, best = default;
        var hasBest = false;
        if (lead > 0)
        {
            // the rest of an equation comes first
            var segments = t.Pieces[t.PieceIndexAt(start - 1)].Segments!;
            var to = Fitting(segments, lead, limit - pos, true);
            line.Lead = new EquationPart([.. segments.Skip(lead).Take(to - lead)]);
            now.Position = pos + line.Lead.Width;
            if (to < segments.Count)
            {
                line.NextLead = to;
                return Finish(line, now, left, limit, textLeft, tabs, false, false);
            }
            if (start == _text.Length) return Finish(line, now, left, limit, textLeft, tabs, false, true);
            best = now;
            hasBest = true;
        }
        var hanging = 0.0; // width of the spaces since the last visible character
        int hangingSpaces = 0, i = start, n = _text.Length, pieceIndex = t.Pieces.Length == 0 ? 0 : t.PieceIndexAt(Math.Min(start, Math.Max(0, n - 1)));
        var hard = false;
        for (; i < n; i++)
        {
            while (pieceIndex < t.Pieces.Length - 1 && t.Pieces[pieceIndex].End <= i) pieceIndex++;
            var piece = t.Pieces[pieceIndex];
            if (piece.Kind == PieceKind.Hidden) continue;
            var c = _text[i];
            if (piece.Kind == PieceKind.Break)
            {
                hard = true;
                break;
            }
            var absolute = c == Paragraph.Object ? t.Paragraph.ObjectAtOffset(i) as AbsoluteTab : null;
            if (piece.Kind == PieceKind.Tab || absolute is not null)
            {
                pos = now.Position + hanging;
                var (stop, kind, leader, isDefault) = absolute is null ? NextStop(pos, limit) : AbsoluteStop(absolute, pos, left, limit);
                if (stop > limit + Epsilon)
                {
                    // Word 2013: a stop beyond the text's edge pulls in to the margin, beyond the margin the tab goes to the next line
                    if (kind != "left" && x.Modern && absolute is null) stop = Math.Min(stop, Math.Max(columnWidth, limit));
                    if (stop > (isDefault ? limit : Math.Max(columnWidth, limit)) + Epsilon && (x.Modern || isDefault) && i > start)
                    {
                        if (!hasBest || best.End < i) best = now with { End = i };
                        return Finish(line, best, left, limit, textLeft, tabs, false, false);
                    }
                    if (!isDefault) limit = Math.Max(limit, x.Modern ? Math.Max(columnWidth, limit) : stop);
                }
                (tabs ??= []).Add(new TabPlace(i, (float)Math.Max(0, stop - pos), leader));
                pending = kind == "left" ? null : new PendingTab { Index = tabs.Count - 1, Kind = kind, Start = pos, Stop = stop };
                now = new Mark { End = i + 1, TextEnd = i + 1, Position = kind == "left" ? stop : pos };
                if (kind != "left") tabs[^1] = tabs[^1] with { Width = (float)TabWidth(pending!.Value, limit) };
                if (kind != "left") now.Position = pos + tabs[^1].Width;
                line.StretchFrom = i + 1;
                hanging = 0;
                hangingSpaces = 0;
                best = now;
                hasBest = true;
                continue;
            }
            if (piece.Fit is { } fit)
            {
                // an equation of this kind has a line for itself
                if (now.TextEnd > start || hangingSpaces > 0) return Finish(line, now with { End = i }, left, limit, textLeft, tabs, false, false);
                line.Fitted = fit(Math.Max(1, limit - pos));
                line.FittedAt = i;
                (tabs ??= []).Add(new TabPlace(i, (float)line.Fitted.Width, null));
                now = new Mark { End = i + 1, TextEnd = i + 1, Position = Math.Min(limit, pos + line.Fitted.Width) };
                if (i + 1 < n && _text[i + 1] is '\n' or '\f' or '\v') continue;
                return Finish(line, now, left, limit, textLeft, tabs, false, i + 1 == n);
            }
            double a = t.Advances[i];
            if (piece.Segments is { } parts && pending is null && (now.Position + hanging + a > limit + Epsilon || parts.Any(q => q.MustBreakBefore)))
            {
                // an equation that does not fit is parted behind one of its operators
                var fits = Fitting(parts, 0, limit - now.Position - hanging, now.TextEnd == start && hanging == 0 && lead == 0);
                if (fits < parts.Count && !parts[fits].MustBreakBefore && SqueezedPart(now, best, hasBest, hanging, hangingSpaces, parts, fits, limit)) fits++;
                if (fits > 0 && (fits < parts.Count || now.Position + hanging + a > limit + Epsilon))
                {
                    line.Fitted = new EquationPart([.. parts.Take(fits)]);
                    line.FittedAt = i;
                    line.NextLead = fits < parts.Count ? fits : 0;
                    (tabs ??= []).Add(new TabPlace(i, (float)line.Fitted.Width, null));
                    now = now with { End = i + 1, TextEnd = i + 1, Position = now.Position + hanging + line.Fitted.Width, Spaces = now.Spaces + hangingSpaces, SpaceWidth = now.SpaceWidth + hanging };
                    var stretch = line.StretchFrom;
                    // squeezed in completely: what follows stands on the next line, or nothing does
                    if (fits == parts.Count)
                        while (now.End < n && _text[now.End] == ' ') now.End++;
                    var done = Finish(line, now, left, limit, textLeft, tabs, false, fits == parts.Count && now.End == n);
                    line.StretchFrom = stretch;
                    return done;
                }
            }
            if (c == ' ')
            {
                hanging += a;
                hangingSpaces++;
                best = now with { End = i + 1 };
                hasBest = true;
                continue;
            }
            // a character wider than nothing has to fit
            var before = i > start && BreakBefore(i);
            if (before && (!hasBest || best.End < i))
            {
                best = now with { End = i };
                hasBest = true;
            }
            double end;
            if (pending is { } p)
            {
                p.After = now.Position + hanging - (p.Start + tabs![p.Index].Width);
                if (p.Kind == "decimal" && !p.DecimalSeen && (c == '.' || c == ',') && c == x.Settings.DecimalSymbol[0] && p.After > 0) p.DecimalSeen = true;
                p.After += a;
                var w = p is { Kind: "decimal", DecimalSeen: true } ? tabs[p.Index].Width : TabWidth(p, limit);
                tabs[p.Index] = tabs[p.Index] with { Width = (float)w };
                pending = p;
                end = p.Start + w + p.After;
            }
            else end = now.Position + hanging + a;
            if (end > limit + Epsilon && a > 0)
            {
                // the word does not fit: squeeze the spaces, break before it, or cut it when nothing else is left
                if (hasBest && best.End > start && Squeezed(now, best, hanging, hangingSpaces, i, limit) is { } more) return Finish(line, more, left, limit, textLeft, tabs, false, more.End >= n);
                if (t.Hyphens is not null && pending is null && Divided(now, hasBest ? best : null, hanging, hangingSpaces, start, i, left, limit, hyphens) is { } part)
                {
                    line.Edges = Tuple.Create(left, right);
                    return Finish(line, part, left, limit, textLeft, tabs, false, false);
                }
                if (!hasBest || best.End <= start) line.Cut = true;
                if (line.Cut) best = i > start ? now with { End = i, TextEnd = i } : new Mark { End = Next(i), TextEnd = Next(i), Position = end };
                return Finish(line, best, left, limit, textLeft, tabs, false, false);
            }
            now.Position = end;
            now.Spaces += hangingSpaces;
            now.SpaceWidth += hanging;
            hanging = 0;
            hangingSpaces = 0;
            now.TextEnd = now.End = i + 1;
            if (c == Paragraph.SoftHyphen)
            {
                var hyphen = HyphenWidth(piece);
                if (now.Position + hyphen <= limit + Epsilon)
                {
                    best = now with { Hyphen = true, Position = now.Position + hyphen };
                    hasBest = true;
                }
            }
            else if (BreakAfter(c, i + 1 < n ? _text[i + 1] : '\0'))
            {
                best = now;
                hasBest = true;
            }
        }
        now.End = hard ? i + 1 : n;
        // a page break as the last character keeps the paragraph mark on its page (documents of old versions may ask for the next one);
        // behind a column break the mark stands in the next column
        var last = !hard || i + 1 == n && _text[i] == Paragraph.PageBreak && !x.Settings.CompatFlags.Contains("splitPgBreakAndParaMark");
        return Finish(line, now, left, limit, textLeft, tabs, hard, last);
    }

    /// <summary>How many segments of an equation fit, counted from its beginning (<paramref name="from"/> when none do).</summary>
    private static int Fitting(IReadOnlyList<MathSegment> segments, int from, double room, bool atLeastOne)
    {
        double width = 0;
        for (var i = from; i < segments.Count; i++)
        {
            if (i > from && segments[i].MustBreakBefore) return i;
            width += (i > from ? segments[i].SpaceBefore : 0) + segments[i].Width;
            if (width > room + Epsilon && !(i == from && atLeastOne)) return i;
        }
        return segments.Count;
    }

    private int Next(int i) => i + 1 < _text.Length && t.Glyphs[i + 1] == ShapedText.Joined ? i + 2 : i + 1;

    /// <summary>
    /// Whether the word that does not fit is taken in anyway: the spaces give at most a quarter of their width, and only when
    /// stretching them without the word would change them at least twice as much.
    /// </summary>
    private Mark? Squeezed(Mark now, Mark best, double hanging, int hangingSpaces, int i, double limit)
    {
        if (!x.Modern || _f.Align is not (ParaAlign.Justify or ParaAlign.Distribute)) return null;
        var spaces = now.Spaces + hangingSpaces;
        var spaceWidth = now.SpaceWidth + hanging;
        if (spaces == 0) return null;
        double end = now.Position + hanging, most = spaceWidth / 4;
        var n = _text.Length;
        for (; i < n; i++)
        {
            var c = _text[i];
            if (c is ' ' or '\t' or '\n' or '\f' or '\v' || i > now.End && BreakBefore(i)) break;
            end += t.Advances[i];
            if (end - limit > most + Epsilon) return null;
            if (BreakAfter(c, i + 1 < n ? _text[i + 1] : '\0'))
            {
                i++;
                break;
            }
        }
        double shrink = (end - limit) / spaces, stretch = best.Spaces == 0 ? double.PositiveInfinity : (limit - best.Position) / best.Spaces;
        if (stretch < 2 * shrink) return null;
        var textEnd = i;
        while (i < n && _text[i] == ' ') i++;
        if (i < n && _text[i] is '\n' or '\f' or '\v') i++;
        return new Mark { End = i, TextEnd = textEnd, Position = end, Spaces = spaces, SpaceWidth = spaceWidth };
    }

    /// <summary>
    /// The line with a part of the word that does not fit, and a hyphen; null = the word goes to the next line, or is cut. Word 2013 divides
    /// a word in ragged text when the line would stay more than a 25th or so shorter without it, in justified text when the spaces would get
    /// half as wide again; there the spaces also give way to a bigger part as they do to a whole word. (All found by measuring what Word does.)
    /// </summary>
    /// <param name="i">The first character that does not fit; the text before it ends where <paramref name="now"/> says.</param>
    private Mark? Divided(Mark now, Mark? best, double hanging, int hangingSpaces, int start, int i, double left, double limit, int hyphens)
    {
        var rules = t.Hyphens!;
        if (hyphens == int.MaxValue || rules.Limit > 0 && hyphens >= rules.Limit) return null;
        var justified = x.Modern && _f.Align is ParaAlign.Justify or ParaAlign.Distribute;
        if (x.Modern && !justified && best is { } last && limit - last.Position < (limit - left) / 25.6) return null;
        if (!x.Modern && best is { } b)
        {
            // the space behind the last word does not count as room left over
            var room = limit - b.Position;
            for (var k = b.TextEnd; k < b.End; k++) room -= t.Advances[k];
            if (room <= rules.Zone + Epsilon) return null;
        }
        var spaces = now.Spaces + hangingSpaces;
        var spaceWidth = now.SpaceWidth + hanging;
        // how much wider every space gets without this word, in widths of a space
        double without = best is { } w && w.Spaces > 0 && spaceWidth > 0 ? (limit - w.Position) / w.Spaces * spaces / spaceWidth : double.PositiveInfinity, stretch = without;
        if (justified && without < 0.49) return null;
        int from = best?.End ?? start, n = _text.Length;
        var at = now.Position + hanging;
        for (var k = from; k < i; k++) at -= t.Advances[k];
        now = now with { Spaces = spaces, SpaceWidth = spaceWidth, Hyphen = true };
        Mark? found = null;
        HyphenRules.Word word = default;
        for (var p = from; p < n; at += t.Advances[p++])
        {
            // p begins the next line; at = where it stands in this one
            if (_text[p] is ' ' or '\t' or '\n' or '\f' or '\v' or Paragraph.Object || at > limit + spaceWidth / 4) break;
            if (p == from || !HyphenRules.InWord(t, p) || !HyphenRules.InWord(t, p - 1)) continue;
            if (p >= word.End) word = rules.At(t, p, start);
            // before Word 2013 the next letter would have to fit too
            if (!word.BreaksBefore(p) || t.Glyphs[p] == ShapedText.Joined || !x.Modern && p >= i) continue;
            // the last letter is kerned with the hyphen instead of the letter behind it
            var piece = t.Pieces[t.PieceIndexAt(p - 1)];
            var f = piece.Format;
            var closer = f.Kerning && t.Glyphs[p - 1] is not (0 or ShapedText.Joined) and var g
                ? (piece.Face.Kern(g, piece.Face.GlyphOf('-'), false) - (p < piece.End ? piece.Face.Kern(g, t.Glyphs[p], false) : 0)) * piece.Size * f.Scale : 0;
            var end = at + closer + HyphenWidth(piece) + f.Spacing;
            var part = now with { End = p, TextEnd = p, Position = end, Closer = closer };
            if (end <= limit + Epsilon)
            {
                found = part;
                stretch = spaces == 0 ? double.PositiveInfinity : (limit - end) / spaceWidth;
                continue;
            }
            // the first part that does not fit may do so with narrower spaces
            if (!justified || spaces == 0) break;
            var shrink = (end - limit) / spaceWidth;
            if (shrink <= 0.25 + Epsilon && (found is not null ? stretch >= 2 * shrink : without >= 0.49 + 0.9 * Math.Max(0, shrink - 0.17))) found = part;
            break;
        }
        return found;
    }

    /// <summary>The same for one more segment of an equation.</summary>
    private bool SqueezedPart(Mark now, Mark best, bool hasBest, double hanging, int hangingSpaces, IReadOnlyList<MathSegment> parts, int fits, double limit)
    {
        var spaces = now.Spaces + hangingSpaces;
        if (!x.Modern || _f.Align is not (ParaAlign.Justify or ParaAlign.Distribute) || spaces == 0 || fits == 0 && !hasBest) return false;
        double without = now.Position + hanging, with;
        for (var i = 0; i < fits; i++) without += (i > 0 ? parts[i].SpaceBefore : 0) + parts[i].Width;
        with = without + (fits > 0 ? parts[fits].SpaceBefore : 0) + parts[fits].Width;
        double shrink = (with - limit) / spaces, most = (now.SpaceWidth + hanging) / spaces / 4;
        var stretch = fits > 0 ? (limit - without) / spaces : best.Spaces == 0 ? double.PositiveInfinity : (limit - best.Position) / best.Spaces;
        return shrink <= most + Epsilon && stretch >= 2 * shrink;
    }

    private double HyphenWidth(Piece p) => p.Face.Advance(p.Face.GlyphOf('-')) * p.Size * p.Format.Scale;

    // ───────────── finishing ─────────────

    private Line Finish(Line line, Mark m, double left, double limit, double textLeft, List<TabPlace>? tabs, bool hard, bool last)
    {
        // spaces before the end hang over the edge together with the break
        line.End = m.End;
        line.TextEnd = Math.Min(m.TextEnd, m.End);
        line.Last = last;
        line.Hyphen = m.Hyphen;
        line.HyphenShift = m.Closer;
        line.HyphensInRow = m.Hyphen && line.HyphensInRow < int.MaxValue ? line.HyphensInRow + 1 : 0;
        var brk = line.End > line.Start && _text[line.End - 1] is '\n' or '\f' or '\v' ? _text[line.End - 1] : '\0';
        line.Break = brk;
        line.CaretEnd = brk != '\0' ? line.End - 1 : line.End;
        if (tabs is not null) line.Tabs = [.. tabs.Where(p => p.Offset < line.End)];
        double extra = limit - m.Position, shift = 0;
        switch (_f.Align)
        {
            case ParaAlign.Center: shift = Math.Max(0, extra / 2); break;
            case ParaAlign.Right: shift = Math.Max(0, extra); break;
            case ParaAlign.Justify or ParaAlign.Distribute when extra < 0:
            case ParaAlign.Justify when !last && brk is not ('\f' or '\v') && !(brk == '\n' && x.Settings.CompatFlags.Contains("doNotExpandShiftReturn")):
                if (m.Spaces > 0) line.SpaceAdd = extra / m.Spaces;
                break;
            case ParaAlign.Distribute:
                var letters = -1;
                for (var i = line.StretchFrom; i < line.TextEnd; i++)
                    if (t.Glyphs[i] != ShapedText.Joined) letters++;
                // a little room goes between all letters, much of it only between the words; a single word stands in the middle
                if (letters > 0 && extra / letters <= t.Mark.Size / 2) line.CharAdd = extra / letters;
                else if (m.Spaces > 0) line.SpaceAdd = extra / m.Spaces;
                else shift = extra / 2;
                break;
        }
        line.Left = textLeft + shift;
        line.LabelLeft += shift;
        line.Width = m.Position - textLeft + (line.SpaceAdd != 0 || line.CharAdd != 0 ? extra : 0);
        if (line.Tabs.Length > 0 && line.Tabs[^1].Offset >= line.StretchFrom && line.Tabs[^1].Offset != line.FittedAt) line.StretchFrom = line.Tabs[^1].Offset + 1;
        if (_f.RightToLeft)
        {
            line.Left = columnWidth - line.Left - line.Width;
            if (t.Label is { } l && line.First) line.LabelLeft = columnWidth - line.LabelLeft - l.Width;
        }
        if (t.Bidi) line.Runs = Visual(line);
        SetHeight(line);
        return line;
    }

    private VisualRun[] Visual(Line line)
    {
        var order = Bidi.Order(t.Levels!, line.Start, line.End, (byte)(_f.RightToLeft ? 1 : 0), _text);
        var runs = new VisualRun[order.Count];
        // trailing spaces hang over on the end side, outside of the width
        var at = line.Left;
        if (_f.RightToLeft)
            for (var i = line.TextEnd; i < line.End; i++) at -= line.AdvanceOf(t, i);
        for (var k = 0; k < runs.Length; k++)
        {
            var (s, e, level) = order[k];
            var w = 0.0;
            for (var i = s; i < e; i++) w += line.AdvanceOf(t, i);
            runs[k] = new VisualRun(s, e, at, w, (level & 1) != 0);
            at += w;
        }
        return runs;
    }

    private void SetHeight(Line line)
    {
        double asc = 0, desc = 0, textAsc = 0, textDesc = 0;
        bool any = false, anyText = false, objects = false;
        if (t.Pieces.Length > 0 && line.End > line.Start)
        {
            // spaces, tabs and breaks count only when there is nothing else
            var from = t.PieceIndexAt(line.Start);
            for (var k = from; k < t.Pieces.Length && t.Pieces[k].Start < line.TextEnd; k++)
            {
                var p = t.Pieces[k];
                if (p.Kind is PieceKind.Hidden or PieceKind.Tab or PieceKind.Break || p.Kind == PieceKind.Text && p.Shown is null && !Visible(Math.Max(p.Start, line.Start), Math.Min(p.End, line.TextEnd))) continue;
                var drawing = line.DrawingOf(p);
                if (p.Kind == PieceKind.Object && drawing is null && p.Shown is null) continue;
                var own = line.FittedAt == p.Start;
                double up = own ? drawing!.Baseline : p.Ascent, down = own ? drawing!.Height - drawing.Baseline : p.Descent;
                asc = any ? Math.Max(asc, up) : up;
                desc = any ? Math.Max(desc, down) : down;
                any = true;
                if (drawing is not null)
                {
                    objects = true;
                    continue;
                }
                textAsc = anyText ? Math.Max(textAsc, p.Ascent) : p.Ascent;
                textDesc = anyText ? Math.Max(textDesc, p.Descent) : p.Descent;
                anyText = true;
            }
            for (var k = from; !any && k < t.Pieces.Length && t.Pieces[k].Start < line.End; k++)
            {
                if (t.Pieces[k].Kind == PieceKind.Hidden) continue;
                asc = Math.Max(asc, t.Pieces[k].Ascent);
                desc = Math.Max(desc, t.Pieces[k].Descent);
            }
            any |= asc > 0;
        }
        if (line.Lead is { } rest)
        {
            asc = any ? Math.Max(asc, rest.Baseline) : rest.Baseline;
            desc = any ? Math.Max(desc, rest.Height - rest.Baseline) : rest.Height - rest.Baseline;
            any = objects = true;
        }
        if (line.First && t.Label is { } label)
            foreach (var p in label.Pieces)
            {
                // a number raises its line but never deepens it
                if (p.Drawing is not null) continue;
                if (!any) (asc, desc, textAsc, textDesc) = (t.Mark.Ascent, t.Mark.Descent, t.Mark.Ascent, t.Mark.Descent);
                asc = Math.Max(asc, p.Ascent);
                textAsc = anyText || !any ? Math.Max(textAsc, p.Ascent) : p.Ascent;
                any = anyText = true;
            }
        if (!any) (asc, desc) = (t.Mark.Ascent, t.Mark.Descent);
        desc = Math.Max(desc, -asc);
        var text = asc + desc;
        if (objects)
        {
            // alone in its line a picture stands on the lower edge, the line being at least as high as an empty one
            text = anyText ? textAsc + textDesc : t.Mark.Ascent + t.Mark.Descent;
            if (!anyText) asc = Math.Max(asc, text - desc);
        }
        ApplySpacing(line, asc, desc, text, objects);
    }

    /// <summary>Line spacing: multiples above one hang below the line, "at least" goes above it, "exactly" leaves four fifths above the baseline.</summary>
    /// <param name="text">Height of the text alone: pictures do not grow with the line spacing.</param>
    private void ApplySpacing(Line line, double asc, double desc, double text, bool objects)
    {
        var h = asc + desc;
        switch (_f.LineRule)
        {
            case LineRule.Exact when _f.Line > 0:
                line.Height = line.Needed = _f.Line;
                line.Ascent = _f.Line * 0.8;
                return;
            case LineRule.AtLeast:
                if (grid.Pitch > 0 && _f.Props.SnapToGrid != false) (asc, h) = Snap(asc, h);
                line.Height = line.Needed = Math.Max(h, _f.Line);
                line.Ascent = asc + (line.Height - h);
                if (grid.Pitch > 0) line.Needed = Math.Min(line.Height, line.Ascent + desc);
                return;
        }
        if (grid.Pitch > 0 && _f.Props.SnapToGrid != false)
        {
            (asc, h) = Snap(asc, h);
            line.Height = h * _f.Line;
            line.Ascent = asc + h * (_f.Line - 1) / 2;
            // at the end of a page only the text has to fit, not the gap to the next line of the grid
            line.Needed = Math.Min(line.Height, line.Ascent + desc);
            return;
        }
        line.Height = Math.Max(0, h + text * (_f.Line - 1));
        line.Ascent = _f.Line >= 1 ? asc : objects ? line.Height - desc * _f.Line : asc * _f.Line;
        line.Needed = Math.Min(h, line.Height);
    }

    private (double Ascent, double Height) Snap(double asc, double h)
    {
        var rows = Math.Max(1, Math.Ceiling(h / grid.Pitch - 0.0001));
        var snapped = rows * grid.Pitch;
        return (asc + (snapped - h) / 2, snapped);
    }

    private bool Visible(int from, int to)
    {
        for (var i = from; i < to; i++)
            if (_text[i] is not (' ' or '\u3000')) return true;
        return false;
    }

    // ───────────── tabs ─────────────

    private static double TabWidth(PendingTab p, double limit)
    {
        var gap = p.Stop - p.Start;
        return p.Kind switch
        {
            "center" => Math.Max(0, Math.Min(gap - p.After / 2, limit - p.Start - p.After)),
            _ => Math.Max(0, gap - p.After),
        };
    }

    private (double Stop, string Kind, string? Leader, bool Default) NextStop(double pos, double limit)
    {
        // the hanging indent works like a stop of its own
        var hanging = _f.IndentStart > pos + Epsilon ? _f.IndentStart : double.PositiveInfinity;
        foreach (var s in _f.Tabs)
        {
            var p = s.Position / 20.0;
            if (p <= pos + Epsilon || s.Kind == "bar") continue;
            if (hanging < p) break;
            return (p, s.Kind is "num" ? "left" : s.Kind, s.Leader, false);
        }
        if (hanging < double.PositiveInfinity) return (hanging, "left", null, false);
        var d = x.DefaultTab;
        return ((Math.Floor((pos + Epsilon) / d) + 1) * d, "left", null, true);
    }

    private (double Stop, string Kind, string? Leader, bool Default) AbsoluteStop(AbsoluteTab tab, double pos, double left, double limit)
    {
        double from = tab.RelativeTo == "indent" ? _f.IndentStart : 0, to = tab.RelativeTo == "indent" ? columnWidth - _f.IndentEnd : columnWidth;
        var leader = tab.Leader;
        return tab.Align switch
        {
            "center" => (Math.Max(pos, (from + to) / 2), "center", leader, false),
            "right" => (Math.Max(pos, to), "right", leader, false),
            _ => (Math.Max(pos, from), "left", leader, false),
        };
    }

    /// <summary>Puts the number in front of the first line and says where the text begins.</summary>
    private double PlaceLabel(Line line, ShapedLabel label, double left)
    {
        line.LabelLeft = label.Level.Align switch { ParaAlign.Right => left - label.Width, ParaAlign.Center => left - label.Width / 2, _ => left };
        var end = line.LabelLeft + label.Width;
        switch (label.Level.Suffix)
        {
            case "nothing": return end;
            case "space":
                var p = label.Pieces.Length > 0 ? label.Pieces[^1] : t.Mark;
                return end + p.Face.Advance(p.Face.GlyphOf(' ')) * p.Size;
            default: return NextStop(end, double.PositiveInfinity).Stop;
        }
    }

    // ───────────── where a line may end ─────────────

    private static bool BreakAfter(char c, char next)
    {
        if (c is '-' or '\u2010' or '\u2012' or '\u2013' or '\u2014' or '\u2002' or '\u2003' or '\u200B' or '\u3000')
            return next is not ('\0' or ' ' or '\u00A0' or '-' or '\u2011' or '\t');
        return IsIdeograph(c) && next is not '\0' and not ' ' && !ForbiddenAtStart(next) && !ForbiddenAtEnd(c);
    }

    /// <summary>Whether text may be cut after a character when a column has to get as narrow as possible.</summary>
    public static bool MayEndAfter(char c) => c is '-' or '\u2010' or '\u2012' or '\u2013' or '\u2014' or '\u2002' or '\u2003' or '\u200B' or '\u3000' || IsIdeograph(c);

    private bool BreakBefore(int i)
    {
        var c = _text[i];
        if (c < '\u2E80' && c != Paragraph.Object) return false;
        var previous = _text[i - 1];
        if (c == Paragraph.Object) return t.Pieces[t.PieceIndexAt(i)] is { Drawing: not null } or { Fit: not null } && previous is not '\u00A0';
        return IsIdeograph(c) && previous is not ('\u00A0' or '\u2011') && !ForbiddenAtStart(c) && !ForbiddenAtEnd(previous);
    }

    /// <summary>Chinese characters and kana (Korean text breaks at its spaces).</summary>
    private static bool IsIdeograph(char c) => c is >= '\u2E80' and <= '\u33FF' or >= '\u3400' and <= '\u9FFF' or >= '\uF900' and <= '\uFAFF' or >= '\uFF00' and <= '\uFFEF' or >= '\uD840' and <= '\uD87F';

    private static bool ForbiddenAtStart(char c) => "!%),.:;?]}¢°·ˇˉ―‖’”…‰′″›℃∶、。〃〉》」』】〕〗〞︶︺︾﹀﹄﹚﹜﹞！＂％＇），．：；？］｀｜｝～ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶーゝゞ々".Contains(c);

    private static bool ForbiddenAtEnd(char c) => "$([{£¥·‘“〈《「『【〔〖〝﹙﹛﹝＄（．［｛￡￥".Contains(c);
}
