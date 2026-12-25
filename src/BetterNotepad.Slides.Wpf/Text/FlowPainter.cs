using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Draws laid out text in the lines' own measures: highlights, effects, letters, underlines and strikes, bullets.</summary>
internal sealed class FlowPainter(DrawingContext dc, TextFlow flow)
{
    private readonly Dictionary<Rgba, Brush> _brushes = [];
    private readonly List<ushort> _glyphs = [];
    private readonly List<double> _advances = [];
    /// <summary>What the glyphs stand for, kept only for pages that go to paper or a PDF.</summary>
    private readonly List<string>? _said = PrintScope.IsOn ? [] : null;

    public void Draw(int firstParagraph, int lastParagraph)
    {
        foreach (var l in flow.Placed)
        {
            if (l.Paragraph < firstParagraph) continue;
            if (l.Paragraph > lastParagraph) break;
            Draw(l, flow.Paragraphs[l.Paragraph].Shaped);
        }
    }

    private Brush Solid(Rgba c) => _brushes.TryGetValue(c, out var b) ? b : _brushes[c] = Paint.Solid(c);

    // ───────────── a line ─────────────

    private void Draw(PlacedLine l, ShapedParagraph t)
    {
        var line = l.Line;
        if (line.First && t.Bullet is { } bullet) Bullet(l, bullet);
        if (line.Lead is { } rest) Draw(rest, l.Left + line.Left, l.Baseline - rest.Baseline);
        if (t.Pieces.Length == 0 || line.End <= line.Start) return;
        // spaces a line was wrapped at are not seen, not even underlined
        var end = line.Last || line.Broken ? line.CaretEnd : line.TextEnd;
        var first = t.PieceIndexAt(line.Start);
        for (var k = first; k < t.Pieces.Length && t.Pieces[k].Start < end; k++)
            if (t.Pieces[k].Look.Highlight is { } color) Highlight(l, t, t.Pieces[k], end, color);
        for (var k = first; k < t.Pieces.Length && t.Pieces[k].Start < end; k++)
        {
            var p = t.Pieces[k];
            int from = Math.Max(p.Start, line.Start), to = Math.Min(p.End, end);
            if (from >= to || p.Kind == PieceKind.Break) continue;
            if (p.Kind != PieceKind.Tab) Letters(l, t, p, from, to);
            if (p.Look.Underline != "none" || p.Look.Strike != "noStrike") Lines(l, t, p, from, to);
        }
        if (!line.Hyphen || line.TextEnd <= line.Start) return;
        var last = t.PieceAt(line.TextEnd - 1);
        Clear();
        Add(last.Face.GlyphOf('-'), last.Face.Advance(last.Face.GlyphOf('-')) * last.Size, "-");
        Run(last, l.Left + line.XOf(t, line.TextEnd), l.Baseline, last.Look);
    }

    /// <summary>The marker is as high as the line without its spacing, behind small letters too.</summary>
    private void Highlight(PlacedLine l, ShapedParagraph t, Piece p, int end, Rgba color)
    {
        int from = Math.Max(p.Start, l.Line.Start), to = Math.Min(p.End, end);
        foreach (var (left, right) in l.Line.Cover(t, from, to))
            dc.DrawRectangle(Solid(color), null, new Rect(l.Left + left, l.Baseline - (l.Line.Natural - l.Line.Descent), Math.Max(0, right - left), l.Line.Natural));
    }

    private void Letters(PlacedLine l, ShapedParagraph t, Piece p, int from, int to)
    {
        var x = l.Left + l.Line.XOf(t, from);
        if (l.Line.DrawingOf(p) is { } drawing)
        {
            Draw(drawing, x, l.Baseline - p.Raise - drawing.Baseline);
            return;
        }
        Clear();
        if (p.Shown is { } shown)
            for (var i = 0; i < shown.Glyphs.Length; i++) Add(shown.Glyphs[i], shown.Advances[i], shown.Text[i].ToString());
        else if (p.Kind == PieceKind.Object) return;
        else
            for (var i = from; i < to; i++)
            {
                var a = l.Line.AdvanceOf(t, i);
                if (t.Glyphs[i] == ShapedParagraph.Joined && _advances.Count > 0) _advances[^1] += a;
                else if (t.Glyphs[i] is 0 or ShapedParagraph.Joined && IsUnseen(t.Text[i])) continue;
                else Add(t.Glyphs[i] == ShapedParagraph.Joined ? (ushort)0 : t.Glyphs[i], a, _said is null ? "" : Said(t.Text, i, p.Look));
            }
        if (flow.Frame.IsStacked || flow.Frame.KeepsIdeographsUpright && p.Ideographs) Upright(l, p, x);
        else if (p.Pictures) Pictures(p, p.RightToLeft ? x - _advances.Sum() : x, l.Baseline);
        else Run(p, x, l.Baseline, p.Look, l.Line, from);
    }

    private void Pictures(Piece p, double x, double baseline)
    {
        for (var i = 0; i < _glyphs.Count; x += _advances[i++])
        {
            if (p.Face.ColorGlyph(_glyphs[i]) is { } picture)
            {
                dc.PushTransform(new MatrixTransform(p.Size, 0, 0, p.Size, x, baseline - p.Raise).Frozen());
                dc.DrawDrawing(picture);
                dc.Pop();
                continue;
            }
            dc.DrawGlyphRun(Solid(p.Look.Color), new GlyphRun(p.Face.Drawn, 0, false, p.Size, 1.25f, [_glyphs[i]], new Point(x, baseline - p.Raise), [_advances[i]], null, null, null, null, null, null));
        }
        // painted as shapes, yet found and copied as text
        if (PrintScope.IsOn && RunOf(p, new Point(x - _advances.Sum(), baseline - p.Raise), false) is { } run) dc.DrawGlyphRun(PrintScope.Unseen, run);
    }

    private static bool IsUnseen(char c) => c is '\u00AD' or '\u200B' or '\u200C' or '\u200D' or '\u200E' or '\u200F' or '\u2060' or '\uFEFF' or >= '\uFE00' and <= '\uFE0F';

    private void Bullet(PlacedLine l, ShapedBullet bullet)
    {
        var x = l.Left + l.Line.BulletLeft;
        foreach (var p in bullet.Pieces)
        {
            if (p.Drawing is { } picture)
            {
                Draw(picture, x, l.Baseline - picture.Height + 0.03 * p.Size);
                x += picture.Width;
                continue;
            }
            Clear();
            var width = 0.0;
            for (var i = p.Start; i < p.End; i++)
            {
                width += bullet.Advances[i];
                if (bullet.Glyphs[i] != ShapedParagraph.Joined) Add(bullet.Glyphs[i], bullet.Advances[i], bullet.Text[i].ToString());
            }
            Run(p, p.RightToLeft ? x + width : x, l.Baseline, p.Look);
            x += width;
        }
    }

    private void Draw(IPiece piece, double x, double y)
    {
        dc.PushTransform(new TranslateTransform(x, y).Frozen());
        piece.Draw(dc);
        dc.Pop();
    }

    // ───────────── glyphs ─────────────

    private void Clear()
    {
        _glyphs.Clear();
        _advances.Clear();
        _said?.Clear();
    }

    private void Add(ushort glyph, double advance, string said)
    {
        _glyphs.Add(glyph);
        _advances.Add(advance);
        _said?.Add(said);
    }

    /// <summary>The character drawn at an index, as somebody who copies it wants it.</summary>
    private static string Said(string text, int i, RunLook look)
    {
        var s = char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? text.Substring(i, 2) : text[i] switch { '\u00A0' or '\u202F' => " ", '\u2011' => "-", var c => c.ToString() };
        return look.Caps is "all" or "small" ? s.ToUpperInvariant() : s;
    }

    private GlyphRun? RunOf(Piece p, Point origin, bool rightToLeft)
    {
        if (_glyphs.Count == 0 || p.Size < 0.1) return null;
        var (characters, clusters) = PrintScope.Characters(_said, _glyphs.Count);
        return new GlyphRun(p.Face.Drawn, rightToLeft ? 1 : 0, false, p.Size, 1.25f, [.. _glyphs], origin, [.. _advances], null, characters, null, clusters, null, null);
    }

    /// <param name="line">Keeps letters with effects.</param>
    /// <param name="from">The first character.</param>
    private void Run(Piece p, double x, double baseline, RunLook look, Line? line = null, int from = 0)
    {
        if (RunOf(p, new Point(x, baseline - p.Raise), p.RightToLeft) is not { } run) return;
        if (look.Fill is SolidFill s && LetterEffects.AreNone(look, flow.Request)) dc.DrawGlyphRun(Solid(s.Color), run);
        else
        {
            var painted = line is null || flow.Request.PaintBox is not null ? Painted(p, look) : line.Painted(from, () => Painted(p, look));
            dc.PushTransform(new TranslateTransform(x, baseline - p.Raise).Frozen());
            dc.DrawDrawing(painted);
            dc.Pop();
            if (PrintScope.IsOn) dc.DrawGlyphRun(PrintScope.Unseen, run); // painted as shapes, yet found and copied as text
        }
    }

    private DrawingGroup Painted(Piece p, RunLook look)
    {
        var group = new DrawingGroup();
        if (RunOf(p, default, p.RightToLeft) is not { } run) return group.Frozen();
        var width = _advances.Sum();
        using (var inner = group.Open())
            new LetterEffects(inner, flow.Request).Draw(run.BuildGeometry(), look, new Rect(p.RightToLeft ? -width : 0, -p.Ascent, Math.Max(width, 0.1), Math.Max(p.Ascent + p.Descent, 0.1)), 0);
        return group.Frozen();
    }

    /// <summary>Letters that stand upright although their line runs down.</summary>
    private void Upright(PlacedLine l, Piece p, double x)
    {
        var glyphs = _glyphs.ToArray();
        var advances = _advances.ToArray();
        var said = _said?.ToArray();
        // the middle of the line: of its height for stacked letters, of the em square for ideographs
        var middle = flow.Frame.IsStacked ? l.Top + l.Line.Height / 2 : l.Baseline - 0.38 * p.Size;
        for (var i = 0; i < glyphs.Length; i++)
        {
            Clear();
            var w = p.Face.Advance(glyphs[i]) * p.Size;
            Add(glyphs[i], w, said?[i] ?? "");
            double cx = x + advances[i] / 2, down = flow.Frame.IsStacked ? (p.Face.Ascent + (p.Face.Ascent + p.Face.Descent) * (1.0 / 6 - 7.0 / 12)) * p.Size : 0.38 * p.Size;
            dc.PushTransform(new RotateTransform(-90, cx, middle).Frozen());
            Run(p, cx - w / 2, middle + down + p.Raise, p.Look);
            dc.Pop();
            x += advances[i];
        }
    }

    // ───────────── underlines and strikes ─────────────

    private void Lines(PlacedLine l, ShapedParagraph t, Piece p, int from, int to)
    {
        foreach (var (left, right) in l.Line.Cover(t, from, to))
        {
            Underline(p, l.Left + left, l.Left + right, l.Baseline - p.Raise);
            Strike(p, l.Left + left, l.Left + right, l.Baseline - p.Raise);
        }
    }

    private void Strike(Piece p, double left, double right, double baseline)
    {
        if (p.Look.Strike == "noStrike" || right <= left) return;
        double y = baseline - p.Face.StrikePosition * p.Size, h = Math.Max(0.35, p.Face.StrikeSize * p.Size);
        var ink = Solid(p.Look.Color);
        if (p.Look.Strike == "dblStrike")
        {
            dc.DrawRectangle(ink, null, new Rect(left, y - 1.5 * h, right - left, h));
            dc.DrawRectangle(ink, null, new Rect(left, y + 0.5 * h, right - left, h));
        }
        else dc.DrawRectangle(ink, null, new Rect(left, y - h / 2, right - left, h));
    }

    private void Underline(Piece p, double left, double right, double baseline)
    {
        if (p.Look.Underline == "none" || right <= left) return;
        var own = p.Look.UnderlineLine is { Visible: true } line ? line.Fill : p.Look.UnderlineFill;
        var ink = own switch { SolidFill s => Solid(s.Color), null => Solid(p.Look.Color), _ => Paint.Brush(own, new Rect(left, baseline, right - left, Math.Max(1, p.Descent))) ?? Solid(p.Look.Color) };
        var thin = Math.Max(0.35, p.Look.UnderlineLine is { Visible: true, Width: > 0 } given ? given.Width : p.Face.UnderlineSize * p.Size);
        var at = baseline + Math.Max(p.Face.UnderlinePosition * p.Size, thin);
        switch (p.Look.Underline)
        {
            case "heavy": Bar(at, 2 * thin); break;
            case "dbl":
                Bar(at - 0.5 * thin, 0.8 * thin);
                Bar(at + 1.2 * thin, 0.8 * thin);
                break;
            case "dotted": Dash(thin, 1, 1); break;
            case "dottedHeavy": Dash(2 * thin, 1, 1); break;
            case "dash": Dash(thin, 4, 2); break;
            case "dashHeavy": Dash(2 * thin, 4, 2); break;
            case "dashLong": Dash(thin, 8, 3); break;
            case "dashLongHeavy": Dash(2 * thin, 8, 3); break;
            case "dotDash": Dash(thin, 4, 2, 1, 2); break;
            case "dotDashHeavy": Dash(2 * thin, 4, 2, 1, 2); break;
            case "dotDotDash": Dash(thin, 4, 2, 1, 2, 1, 2); break;
            case "dotDotDashHeavy": Dash(2 * thin, 4, 2, 1, 2, 1, 2); break;
            case "wavy": Wave(at + thin / 2, p.Size * 0.06, thin * 0.5); break;
            case "wavyHeavy": Wave(at + thin / 2, p.Size * 0.06, thin); break;
            case "wavyDbl":
                Wave(at, p.Size * 0.06, thin * 0.7);
                Wave(at + 2 * thin, p.Size * 0.06, thin * 0.7);
                break;
            // "words" too: PowerPoint underlines the spaces with them
            default: Bar(at, thin); break;
        }

        void Bar(double y, double h) => dc.DrawRectangle(ink, null, new Rect(left, y - h / 2, right - left, h));

        void Dash(double h, params double[] dash) => dc.DrawLine(new Pen(ink, h) { DashStyle = new DashStyle(dash, 0), DashCap = PenLineCap.Flat }.Frozen(), new Point(left, at), new Point(right, at));

        void Wave(double y, double swing, double thickness)
        {
            swing = Math.Max(0.4, swing);
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(new Point(left, y), false, false);
                var up = true;
                for (var x = left; x < right; up = !up)
                {
                    x = Math.Min(right, x + 2 * swing);
                    c.LineTo(new Point(x, y + (up ? -swing : swing)), true, true);
                }
            }
            dc.DrawGeometry(null, new Pen(ink, thickness) { LineJoin = PenLineJoin.Round }.Frozen(), g.Frozen());
        }
    }
}
