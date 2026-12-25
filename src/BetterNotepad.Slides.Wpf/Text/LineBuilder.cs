using System.Globalization;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>
/// Breaks a shaped paragraph into lines the way PowerPoint does: a line takes what fits with the fonts' design widths, spaces at its end
/// hang over the edge, a word longer than a line is cut where the line is full.
/// </summary>
/// <param name="t">The paragraph.</param>
/// <param name="width">Of the column.</param>
/// <param name="wraps">Lines end at the column's edge, else only at breaks.</param>
internal sealed class LineBuilder(ShapedParagraph t, double width, bool wraps)
{
    private const double Epsilon = 0.001;

    /// <summary>PowerPoint counts in eighths of a point.</summary>
    private readonly double _width = Math.Floor(width * 8 + 0.0001) / 8;

    private readonly ParaLook _look = t.Look;
    private readonly string _text = t.Text;

    public static Line[] Break(ShapedParagraph t, double width, bool wraps)
    {
        var builder = new LineBuilder(t, width, wraps);
        var lines = new List<Line>();
        int at = 0, lead = 0;
        do
        {
            lines.Add(builder.Next(at, lead));
            (at, lead) = (lines[^1].End, lines[^1].NextLead);
        }
        while (!lines[^1].Last);
        return [.. lines];
    }

    /// <summary>State of the line up to a place where it may end.</summary>
    private struct Mark
    {
        public int End, TextEnd, Spaces;
        public double Position;
        public bool Hyphen;
    }

    private struct PendingTab
    {
        public int Index;
        public string Kind;
        public double Start, Stop, After;
        public bool DecimalSeen;
    }

    /// <param name="start">The first character.</param>
    /// <param name="lead">The segment the equation right before it goes on with.</param>
    private Line Next(int start, int lead)
    {
        var first = start == 0;
        var line = new Line { Start = start, First = first, StretchFrom = start };
        double margin = Math.Max(0, _look.MarginLeft), left = margin, limit = wraps ? _width - Math.Max(0, _look.MarginRight) : double.PositiveInfinity, pos;
        if (first)
        {
            // the bullet hangs in front of the text; one wider than its room pushes the text away
            left = _look.Indent < 0 ? Math.Max(0, _look.MarginLeft + _look.Indent) : margin;
            line.BulletLeft = left;
            pos = _look.Bullet is not NoBullet ? Math.Max(left + Math.Abs(_look.Indent), left + (t.Bullet?.Width ?? 0)) : _look.Indent < 0 ? left : left + _look.Indent;
        }
        else pos = left;
        var textLeft = pos;

        List<TabPlace>? tabs = null;
        PendingTab? pending = null;
        Mark now = new() { End = start, TextEnd = start, Position = pos }, best = default;
        bool hasBest = false, hard = false;
        if (lead > 0)
        {
            // the rest of an equation comes first
            var segments = t.PieceAt(start - 1).Segments!;
            var to = Fitting(segments, lead, limit - pos, true);
            line.Lead = new EquationPart([.. segments.Skip(lead).Take(to - lead)]);
            now.Position += line.Lead.Width;
            if (to < segments.Count) line.NextLead = to;
            if (to < segments.Count || start == _text.Length) return Finish(line, now, limit, textLeft, tabs, to == segments.Count);
            (best, hasBest) = (now, true);
        }
        double hanging = 0;
        int hangingSpaces = 0, i = start, n = _text.Length, k = t.Pieces.Length == 0 ? 0 : t.PieceIndexAt(Math.Min(start, Math.Max(0, n - 1)));
        for (; i < n; i++)
        {
            while (k < t.Pieces.Length - 1 && t.Pieces[k].End <= i) k++;
            var piece = t.Pieces[k];
            var c = _text[i];
            if (piece.Kind == PieceKind.Break)
            {
                hard = true;
                break;
            }
            if (piece.Kind == PieceKind.Tab)
            {
                pos = now.Position + hanging;
                var (stop, kind) = NextStop(pos);
                // text cannot be aligned to a stop outside: it goes to the edge
                if (kind != "l" && pos < limit) stop = Math.Min(stop, limit);
                if (stop > limit + Epsilon)
                {
                    if (i > start)
                    {
                        if (!hasBest || best.End < i) best = now with { End = i };
                        return Finish(line, best, limit, textLeft, tabs, false);
                    }
                    stop = Math.Max(pos, limit);
                }
                (tabs ??= []).Add(new TabPlace(i, (float)(stop - pos)));
                pending = kind == "l" ? null : new PendingTab { Index = tabs.Count - 1, Kind = kind, Start = pos, Stop = stop };
                now = new Mark { End = i + 1, TextEnd = i + 1, Position = stop };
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
                if (now.TextEnd > start || hangingSpaces > 0) return Finish(line, now with { End = i }, limit, textLeft, tabs, false);
                line.Fitted = fit(double.IsFinite(limit) ? Math.Max(1, limit - pos) : double.PositiveInfinity);
                line.FittedAt = i;
                (tabs ??= []).Add(new TabPlace(i, (float)line.Fitted.Width));
                now = new Mark { End = i + 1, TextEnd = i + 1, Position = pos + line.Fitted.Width };
                if (i + 1 < n && _text[i + 1] == TextParagraph.LineBreak) continue;
                return Finish(line, now, limit, textLeft, tabs, i + 1 == n);
            }
            double a = t.Advances[i];
            // letters are kerned with the one before them, never with one on another line
            if (t.Kerning is { } kerning && i > start) a += kerning[i - 1];
            var isAsian = BreakRules.IsAsian(piece.Look.Language);
            var asian = isAsian && _look.BreakEastAsian;
            if (BreakRules.IsSpace(c))
            {
                hanging += a;
                hangingSpaces++;
                if (i + 1 == n || BreakRules.AfterSpace(_text[i + 1], asian))
                {
                    best = now with { End = i + 1 };
                    hasBest = true;
                }
                continue;
            }
            if (i > start && t.Glyphs[i] != ShapedParagraph.Joined && _text[i - 1] is not TextParagraph.Tab && !BreakRules.IsSpace(_text[i - 1]) && (_look.BreakLatinWords || BreakRules.Between(_text[i - 1], c, asian)) && (!hasBest || best.End < i))
            {
                // a soft hyphen shows when the line ends behind it
                var hyphen = _text[i - 1] == '\u00AD' ? HyphenWidth(t.PieceAt(i - 1)) : 0;
                if (now.Position + hyphen <= limit + Epsilon)
                {
                    best = now with { End = i, Hyphen = hyphen > 0, Position = now.Position + hyphen };
                    hasBest = true;
                }
            }
            double end;
            if (pending is { } p)
            {
                // text moves back from its stop until the stop is where it should be
                p.After = now.Position + hanging - (p.Start + tabs![p.Index].Width);
                if (p.Kind == "dec" && !p.DecimalSeen && p.After > 0 && IsDecimalSign(piece, c)) p.DecimalSeen = true;
                p.After += a;
                var w = p is { Kind: "dec", DecimalSeen: true } ? tabs[p.Index].Width : Math.Max(0, p.Kind == "ctr" ? p.Stop - p.Start - p.After / 2 : p.Stop - p.Start - p.After);
                tabs[p.Index] = tabs[p.Index] with { Width = (float)w };
                pending = p;
                end = p.Start + w + p.After;
            }
            else end = now.Position + hanging + a;
            if (end > limit + Epsilon && a > 0)
            {
                if (piece.Segments is { } parts && pending is null && Fitting(parts, 0, limit - now.Position - hanging, now.TextEnd == start && hanging == 0 && lead == 0) is > 0 and var fits && fits < parts.Count)
                {
                    // an equation that does not fit is parted behind one of its operators
                    line.Fitted = new EquationPart([.. parts.Take(fits)]);
                    line.FittedAt = i;
                    line.NextLead = fits;
                    (tabs ??= []).Add(new TabPlace(i, (float)line.Fitted.Width));
                    return Finish(line, now with { End = i + 1, TextEnd = i + 1, Position = now.Position + hanging + line.Fitted.Width, Spaces = now.Spaces + hangingSpaces }, limit, textLeft, tabs, false);
                }
                if (isAsian && _look.HangingPunctuation && BreakRules.Hangs(c) && now.TextEnd == i && i > start)
                {
                    now = now with { End = i + 1, TextEnd = i + 1, Position = end };
                    return Finish(line, WithSpaces(now), limit, textLeft, tabs, WithSpaces(now).End >= n);
                }
                if (!hasBest || best.End <= start) best = i > start && now.TextEnd > start ? now with { End = Whole(start, i), TextEnd = Whole(start, i) } : WithSpaces(new Mark { End = Behind(i), TextEnd = Behind(i), Position = end });
                return Finish(line, best, limit, textLeft, tabs, best.End >= n);
            }
            now.Position = end;
            now.Spaces += hangingSpaces;
            hanging = 0;
            hangingSpaces = 0;
            now.TextEnd = now.End = i + 1;
        }
        now.End = hard ? i + 1 : n;
        return Finish(line, now, limit, textLeft, tabs, !hard);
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

    /// <summary>The end of the last whole character before an index: letters are not torn from their accents.</summary>
    private int Whole(int start, int i)
    {
        var at = start;
        while (BreakRules.NextCharacter(_text, at) is var next && next <= i) at = next;
        return at > start ? at : i;
    }

    /// <summary>The line takes the spaces behind its last character too.</summary>
    private Mark WithSpaces(Mark m)
    {
        while (m.End < _text.Length && BreakRules.IsSpace(_text[m.End])) m.End++;
        return m;
    }

    private int Behind(int i) => Math.Min(_text.Length, BreakRules.NextCharacter(_text, i));

    private static double HyphenWidth(Piece p) => LineRules.Advance(p.Face, p.Face.GlyphOf('-'), p.Size);

    private static bool IsDecimalSign(Piece p, char c)
    {
        if (c is not ('.' or ',')) return false;
        try
        {
            return CultureInfo.GetCultureInfo(p.Look.Language ?? "").NumberFormat.NumberDecimalSeparator[0] == c;
        }
        catch (CultureNotFoundException)
        {
            return c == '.';
        }
    }

    private (double Stop, string Kind) NextStop(double pos)
    {
        // the margin is a stop of its own for a first line that hangs
        var margin = _look.MarginLeft > pos + Epsilon ? _look.MarginLeft : double.PositiveInfinity;
        foreach (var s in _look.Tabs)
        {
            if (s.Position <= pos + Epsilon) continue;
            if (margin < s.Position) break;
            return (s.Position, s.Align);
        }
        var d = _look.DefaultTab;
        return (double.IsFinite(margin) ? margin : (Math.Floor((pos + Epsilon) / d) + 1) * d, "l");
    }

    // ───────────── finishing ─────────────

    private Line Finish(Line line, Mark m, double limit, double textLeft, List<TabPlace>? tabs, bool last)
    {
        line.End = m.End;
        line.TextEnd = Math.Min(m.TextEnd, m.End);
        line.Last = last;
        line.Hyphen = m.Hyphen;
        line.Broken = !last && line.End > line.Start && _text[line.End - 1] == TextParagraph.LineBreak;
        line.CaretEnd = line.Broken ? line.End - 1 : line.End;
        if (tabs is not null) line.Tabs = [.. tabs.Where(p => p.Offset < line.End)];
        double extra = (wraps ? limit : _width - Math.Max(0, _look.MarginRight)) - m.Position, shift = 0;
        if (wraps && extra < 0) extra = 0;
        // what "left" and "right" mean does not depend on the direction of the text
        switch (_look.Align)
        {
            case TextAlign.Center: shift = extra / 2; break;
            case TextAlign.Right when !_look.RightToLeft:
            case TextAlign.Left when _look.RightToLeft: shift = extra; break;
            case TextAlign.Justify or TextAlign.JustifyLow or TextAlign.ThaiDistributed when !wraps || last: break;
            case TextAlign.Justify or TextAlign.JustifyLow or TextAlign.ThaiDistributed:
                if (m.Spaces > 0) line.SpaceAdd = extra / m.Spaces;
                else if (IsAsianLine(line) && Gaps(line) is > 0 and var between) line.CharAdd = extra / between;
                break;
            case TextAlign.Distributed when wraps:
                shift = Distribute(line, m.Spaces, extra);
                break;
        }
        line.Left = textLeft + shift;
        line.BulletLeft += shift;
        line.Width = m.Position - textLeft + (line.SpaceAdd != 0 || line.CharAdd != 0 ? extra : 0);
        if (_look.RightToLeft)
        {
            line.Left = _width - line.Left - line.Width;
            if (t.Bullet is { } b && line.First) line.BulletLeft = _width - line.BulletLeft - b.Width;
        }
        if (t.Levels is not null) line.Runs = Visual(line);
        SetHeight(line);
        return line;
    }

    /// <summary>Spreads a line over the whole width: spaces first grow to half the font size, then everything moves apart. One character stands in the middle.</summary>
    private double Distribute(Line line, int spaces, double extra)
    {
        var gaps = Gaps(line);
        if (gaps <= 0) return extra / 2;
        double size = t.PieceAt(line.Start).Full, natural = 0;
        for (var i = line.StretchFrom; i < line.TextEnd; i++)
            if (_text[i] == ' ') natural = Math.Max(natural, t.Advances[i]);
        var more = spaces > 0 ? Math.Min(extra / spaces, Math.Max(0, size / 2 - natural)) : 0;
        line.SpaceAdd = more;
        line.CharAdd = (extra - more * spaces) / gaps;
        return 0;
    }

    /// <summary>Places between the characters of a line.</summary>
    private int Gaps(Line line)
    {
        var gaps = -1;
        for (var i = line.StretchFrom; i < line.TextEnd; i++)
            if (t.Glyphs[i] != ShapedParagraph.Joined) gaps++;
        return gaps;
    }

    private bool IsAsianLine(Line line)
    {
        for (var i = line.StretchFrom; i < line.TextEnd; i++)
            if (_text[i] != ' ') return BreakRules.IsAsian(t.PieceAt(i).Look.Language);
        return false;
    }

    private VisualRun[] Visual(Line line)
    {
        var order = Bidi.Order(t.Levels!, line.Start, line.End, (byte)(_look.RightToLeft ? 1 : 0), _text, t.Breaks);
        var runs = new VisualRun[order.Count];
        // trailing spaces hang over on the end side, outside of the width
        var at = line.Left;
        if (_look.RightToLeft)
            for (var i = line.TextEnd; i < line.End; i++) at -= line.AdvanceOf(t, i);
        for (var k = 0; k < runs.Length; k++)
        {
            var (s, e, level) = order[k];
            var w = line.Sum(t, s, e);
            runs[k] = new VisualRun(s, e, at, w, (level & 1) != 0);
            at += w;
        }
        return runs;
    }

    // ───────────── height ─────────────

    private void SetHeight(Line line)
    {
        // set wider or tighter, text counts with fixed shares above and below its baseline (plain), drawings with their own
        double asc = 0, desc = 0, plain = 0, natural = 0, last = 0;
        if (line.Lead is { } lead) Count(lead.Baseline, lead.Height - lead.Baseline, lead.Height, lead.Baseline);
        for (var k = t.Pieces.Length == 0 ? 0 : t.PieceIndexAt(line.Start); k < t.Pieces.Length && t.Pieces[k].Start < line.CaretEnd; k++)
        {
            var p = t.Pieces[k];
            if (p.Kind == PieceKind.Break) continue;
            if (line.DrawingOf(p) is { } d) Count(d.Baseline, d.Height - d.Baseline, d.Height, d.Baseline);
            else Count(p.Ascent * p.Share, p.Descent * p.Share, p.Natural * p.Share, p.Natural * p.Share * LineRules.AboveBaseline);
            last = p.Natural;
        }
        // the character that ends the line counts with its font and raised or not as it is itself, but as large as the text before it, unless it is alone
        var end = line.Broken ? t.PieceAt(line.End - 1) : line.Last ? t.Mark : null;
        if (end is not null)
        {
            double h = (natural == 0 ? end.Natural : last) * end.Share, share = LineRules.AscentOf(end.Face);
            Count(share * h, (1 - share) * h, h, h * LineRules.AboveBaseline);
        }
        // fonts of different proportions in one line share the height of the largest
        var above = asc + desc > 0 ? natural * asc / (asc + desc) : natural * LineRules.AboveBaseline;
        line.Natural = natural;
        line.Descent = natural - above;
        // an equation on its own line has its own height
        var height = line.Fitted is MathPiece ? natural : t.LineSpacing.IsShare ? natural * t.LineSpacing.Value : t.LineSpacing.Value;
        line.Height = height;
        var spread = plain + LineRules.AboveBaseline * (height - natural);
        line.Baseline = Math.Abs(height - natural) < 1e-9 ? above : height < natural ? Math.Max(above - (natural - height), spread) : spread;

        void Count(double up, double down, double whole, double set)
        {
            asc = Math.Max(asc, up);
            desc = Math.Max(desc, down);
            natural = Math.Max(natural, whole);
            plain = Math.Max(plain, set);
        }
    }
}
