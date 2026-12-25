using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.Rendering;

/// <summary>Draws lines of text: fills behind letters, glyph runs, underlines and strikes, tab leaders, objects in the line.</summary>
internal sealed class TextPainter(DrawingContext dc, PageRenderOptions options)
{
    private readonly Dictionary<Color, Brush> _brushes = [];
    private readonly List<ushort> _glyphs = [];
    private readonly List<double> _advances = [];
    /// <summary>What the glyphs stand for, kept only for pages that go to paper or a PDF.</summary>
    private readonly List<string>? _said = PrintScope.IsOn ? [] : null;

    /// <summary>Theme colors in borders and shading of properties that were not resolved beforehand.</summary>
    public Theme Theme { get; init; } = Theme.Default;

    /// <summary>Over a drawing with a ground of its own nothing is changed for the dark page.</summary>
    public bool KeepsColors { get; set; }

    /// <summary>A drawing or an equation, its corner at (0, 0).</summary>
    public void Draw(IPiece piece)
    {
        if (options.Recolor is not { } change || KeepsColors) piece.Draw(dc);
        else if (piece is MathPiece or MathSegment or EquationPart) DarkPaper.DrawInk(piece, dc, change);
        else DarkPaper.Draw(piece, dc, options.Paper, change);
    }

    public Brush BrushOf(Rgba c) => BrushOf(Color.FromArgb(c.A, c.R, c.G, c.B));

    private Brush BrushOf(Color c)
    {
        if (options.Recolor is { } change && !KeepsColors) c = change(c);
        if (_brushes.TryGetValue(c, out var b)) return b;
        b = new SolidColorBrush(c);
        b.Freeze();
        return _brushes[c] = b;
    }

    // ───────────── a line ─────────────

    public void Draw(LineBox box)
    {
        var line = box.Line;
        var t = box.Paragraph.Shaped;
        var ground = TablePlan.FillOf(box.Paragraph.Format.Props.Shading, Theme) ?? CellFill(box.Paragraph.Cell);
        if (line.First && t.Label is { } label) DrawLabel(label, box, ground);
        if (line.Lead is { } rest)
        {
            dc.PushTransform(new TranslateTransform(box.Left, box.Baseline - rest.Baseline));
            Draw(rest);
            dc.Pop();
        }
        if (t.Pieces.Length == 0) return;
        var first = t.PieceIndexAt(line.Start);
        for (var k = first; k < t.Pieces.Length && t.Pieces[k].Start < line.End; k++) Behind(box, t.Pieces[k]);
        for (var k = first; k < t.Pieces.Length && t.Pieces[k].Start < line.TextEnd; k++)
        {
            var p = t.Pieces[k];
            int from = Math.Max(p.Start, line.Start), to = Math.Min(p.End, line.TextEnd);
            if (from >= to || p.Kind is PieceKind.Hidden or PieceKind.Break) continue;
            var color = ColorOf(p.Format, ground);
            if (p.Kind == PieceKind.Tab) Leaders(box, p, from, to, color);
            else Glyphs(box, p, from, to, color);
            Lines(box, p, from, to, color);
        }
        if (line.Hyphen && line.TextEnd > line.Start)
        {
            var p = t.Pieces[t.PieceIndexAt(line.TextEnd - 1)];
            var g = p.Face.GlyphOf('-');
            Given([g], [(float)(p.Face.Advance(g) * p.Size)], "\u00AD"); // copied from a PDF the word is whole again
            Run(p, box.XOf(line.TextEnd) + line.HyphenShift, box.Baseline, BrushOf(ColorOf(p.Format, ground)));
        }
    }

    public void Draw(MarginText n)
    {
        var shown = TextShaper.Substituted(n.Format, n.Text, out var piece);
        Given(shown.Glyphs, shown.Advances, shown.Text);
        Run(piece, n.Right - shown.Width, n.Baseline, BrushOf(ColorOf(n.Format, null)));
    }

    /// <summary>The color behind characters that is known: their own, the paragraph's or the cell's.</summary>
    internal static Rgba? GroundOf(ParagraphBox box, RunFormat? f, Theme theme) => HighlightOf(f?.Highlight) ?? TablePlan.FillOf(f?.Props.Shading, theme) ?? TablePlan.FillOf(box.Format.Props.Shading, theme) ?? CellFill(box.Cell);

    private static Rgba? CellFill(CellBox? cell) => cell?.Table.Placed.Plan.Cells[cell.Row][cell.Cell].Fill;

    private void Glyphs(LineBox box, Piece p, int from, int to, Color color)
    {
        var line = box.Line;
        var t = box.Paragraph.Shaped;
        var x = box.XOf(from);
        if (line.DrawingOf(p) is { } d)
        {
            dc.PushTransform(new TranslateTransform(x, box.Baseline - p.Raise - d.Baseline));
            Draw(d);
            dc.Pop();
            return;
        }
        if (p.Shown is { } shown) Given(shown.Glyphs, shown.Advances, shown.Text);
        else if (p.Kind == PieceKind.Object) return; // anchored elsewhere, or nothing to show
        else
        {
            Clear();
            for (var i = from; i < to; i++)
            {
                var a = line.AdvanceOf(t, i);
                if (t.Glyphs[i] == ShapedText.Joined && _advances.Count > 0) _advances[^1] += a;
                else if (t.Text[i] is Paragraph.SoftHyphen or '\u200B' or '\u200C' or '\u200D' or '\u200E' or '\u200F' or '\u2060' or '\uFEFF') continue;
                else
                {
                    _glyphs.Add(t.Glyphs[i] == ShapedText.Joined ? (ushort)0 : t.Glyphs[i]);
                    _advances.Add(a);
                    _said?.Add(Said(t.Text, i, p.Format));
                }
            }
        }
        Run(p, x, box.Baseline, BrushOf(color));
    }

    private void DrawLabel(ShapedLabel label, LineBox box, Rgba? ground)
    {
        var x = box.ColumnLeft + box.Line.LabelLeft;
        foreach (var p in label.Pieces)
        {
            if (p.Drawing is { } picture)
            {
                dc.PushTransform(new TranslateTransform(x, box.Baseline - picture.Height));
                Draw(picture);
                dc.Pop();
                continue;
            }
            Clear();
            var width = 0.0;
            for (var i = p.Start; i < p.End; i++)
            {
                if (label.Glyphs[i] != ShapedText.Joined)
                {
                    _glyphs.Add(label.Glyphs[i]);
                    _advances.Add(label.Advances[i]);
                    _said?.Add(Said(label.Text, i, p.Format));
                }
                width += label.Advances[i];
            }
            var color = ColorOf(p.Format, ground);
            Run(p, x, box.Baseline, BrushOf(color));
            Lines(p, x, x + width, box.Baseline, color, false);
            x += width;
        }
    }

    private void Clear()
    {
        _glyphs.Clear();
        _advances.Clear();
        _said?.Clear();
    }

    private void Given(ushort[] glyphs, float[] advances, string text)
    {
        Clear();
        _glyphs.AddRange(glyphs);
        foreach (var a in advances) _advances.Add(a);
        if (_said is null || text.Length != glyphs.Length) return;
        foreach (var c in text) _said.Add(c.ToString());
    }

    /// <summary>The character drawn at an index, as somebody who copies it wants it.</summary>
    private static string Said(string text, int i, RunFormat f)
    {
        var s = char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? text.Substring(i, 2) : text[i] switch { '\u00A0' or '\u202F' => " ", Paragraph.NoBreakHyphen => "-", var c => c.ToString() };
        return f.Caps || f.SmallCaps ? s.ToUpperInvariant() : s;
    }

    private void Run(Piece p, double x, double baseline, Brush brush)
    {
        if (_glyphs.Count == 0) return;
        FontFace face = p.Face;
        var scale = p.Format.Scale;
        var origin = new Point(x, baseline - p.Raise);
        if (scale != 1)
        {
            // wide or narrow letters: set at their own width, then stretched
            for (var i = 0; i < _advances.Count; i++) _advances[i] /= scale;
            dc.PushTransform(new MatrixTransform(scale, 0, 0, 1, origin.X, origin.Y));
            origin = default;
        }
        var (characters, clusters) = PrintScope.Characters(_said, _glyphs.Count);
        var run = new GlyphRun(face.Drawn, p.RightToLeft ? 1 : 0, false, p.Size, 1.25f, [.. _glyphs], origin, [.. _advances], null, characters, null, clusters, null, null);
        if (TextEffects.Of(p.Format, Theme) is { } effects)
        {
            effects.Draw(dc, run, brush, p.Size);
            if (PrintScope.IsOn) dc.DrawGlyphRun(PrintScope.Unseen, run); // painted as shapes, yet found and copied as text
        }
        else dc.DrawGlyphRun(brush, run);
        if (scale != 1) dc.Pop();
    }

    // ───────────── colors ─────────────

    /// <summary>Automatic text is black, or white on a dark ground.</summary>
    private Color ColorOf(RunFormat f, Rgba? ground)
    {
        if (f.Color is { } c) return Color.FromArgb(c.A, c.R, c.G, c.B);
        // a highlight does not count: Word leaves black on dark blue
        var under = TablePlan.FillOf(f.Props.Shading, Theme) ?? ground;
        return under is { Luma: < 0.24 } ? Colors.White : options.Text;
    }

    internal static Rgba? HighlightOf(string? name) => name switch
    {
        "yellow" => new Rgba(0xFFFFFF00), "green" => new Rgba(0xFF00FF00), "cyan" => new Rgba(0xFF00FFFF), "magenta" => new Rgba(0xFFFF00FF), "blue" => new Rgba(0xFF0000FF), "red" => new Rgba(0xFFFF0000),
        "darkBlue" => new Rgba(0xFF000080), "darkCyan" => new Rgba(0xFF008080), "darkGreen" => new Rgba(0xFF008000), "darkMagenta" => new Rgba(0xFF800080), "darkRed" => new Rgba(0xFF800000),
        "darkYellow" => new Rgba(0xFF808000), "darkGray" => new Rgba(0xFF808080), "lightGray" => new Rgba(0xFFC0C0C0), "black" => new Rgba(0xFF000000), "white" => new Rgba(0xFFFFFFFF), _ => null,
    };

    /// <summary>Highlight, shading and border of characters.</summary>
    private void Behind(LineBox box, Piece p)
    {
        var f = p.Format;
        if (f.Highlight is null && f.Props.Shading is null && f.Props.Border is not { Visible: true } || p.Kind == PieceKind.Hidden) return;
        int from = Math.Max(p.Start, box.Start), to = Math.Min(p.End, box.Line.TextEnd);
        if (from >= to) return;
        var fill = HighlightOf(f.Highlight) ?? TablePlan.FillOf(f.Props.Shading, Theme);
        double top = box.Baseline - p.Ascent, bottom = box.Baseline + p.Descent;
        foreach (var r in box.Cover(from, to))
        {
            var area = new Rect(r.X, top, r.Width, Math.Max(0, bottom - top));
            if (fill is { } c) dc.DrawRectangle(BrushOf(c), null, area);
            if (f.Props.Border is not { Visible: true } b) continue;
            // the last character carries the room on the right, the one before the box the room on the left
            double w = BorderMath.Thickness(b), room = w + b.Space;
            var pieces = box.Paragraph.Shaped.Pieces;
            var k = Array.IndexOf(pieces, p);
            bool opens = k == 0 || pieces[k - 1].Format.Props.Border != b, closes = k + 1 == pieces.Length || pieces[k + 1].Format.Props.Border != b;
            var left = opens && p.Start > 0 ? r.Left - room : r.Left;
            var ink = BrushOf(b.Color.Resolve(Theme) ?? Rgba.Black);
            dc.DrawRectangle(ink, null, new Rect(left, top, r.Right - left, w));
            dc.DrawRectangle(ink, null, new Rect(left, bottom - w, r.Right - left, w));
            if (opens) dc.DrawRectangle(ink, null, new Rect(left, top, w, bottom - top));
            if (closes) dc.DrawRectangle(ink, null, new Rect(r.Right - w, top, w, bottom - top));
        }
    }

    // ───────────── underlines, strikes, leaders ─────────────

    private void Lines(LineBox box, Piece p, int from, int to, Color color)
    {
        var f = p.Format;
        if (f.Underline is null && !f.Strike && !f.DoubleStrike) return;
        if (f.Underline == "words" && p.Kind == PieceKind.Text && p.Shown is null)
        {
            // only under the words, not under the spaces
            var text = box.Paragraph.Shaped.Text;
            for (var i = from; i < to;)
            {
                while (i < to && text[i] is ' ' or '\u00A0') i++;
                var e = i;
                while (e < to && text[e] is not (' ' or '\u00A0')) e++;
                if (e > i) Lines(p, box.XOf(i), box.XOf(i) + Width(box, i, e), box.Baseline, color, false);
                i = e;
            }
            if (f.Strike || f.DoubleStrike) Lines(p, box.XOf(from), box.XOf(from) + Width(box, from, to), box.Baseline, color, true);
            return;
        }
        foreach (var r in box.Cover(from, to)) Lines(p, r.Left, r.Right, box.Baseline, color, false);
    }

    private static double Width(LineBox box, int from, int to)
    {
        var w = 0.0;
        for (var i = from; i < to; i++) w += box.Line.AdvanceOf(box.Paragraph.Shaped, i);
        return w;
    }

    private void Lines(Piece p, double left, double right, double baseline, Color color, bool strikesOnly)
    {
        var f = p.Format;
        double size = p.Size, thin = Math.Max(0.35, p.Face.UnderlineSize * size);
        baseline -= p.Raise;
        if (f.Strike || f.DoubleStrike)
        {
            double y = baseline - p.Face.StrikePosition * size, h = Math.Max(0.35, p.Face.StrikeSize * size);
            var brush = BrushOf(color);
            if (f.DoubleStrike)
            {
                dc.DrawRectangle(brush, null, new Rect(left, y - 1.5 * h, right - left, h));
                dc.DrawRectangle(brush, null, new Rect(left, y + 0.5 * h, right - left, h));
            }
            else dc.DrawRectangle(brush, null, new Rect(left, y - h / 2, right - left, h));
        }
        if (strikesOnly || f.Underline is not { } kind || right <= left) return;
        var ink = f.UnderlineColor is { } own ? BrushOf(own) : BrushOf(color);
        var at = baseline + Math.Max(p.Face.UnderlinePosition * size, thin);
        switch (kind)
        {
            case "thick": Bar(at, 2 * thin); break;
            case "double":
                Bar(at, thin);
                Bar(at + 2 * thin, thin);
                break;
            case "dotted": Dash(thin, 1, 1); break;
            case "dottedHeavy": Dash(2 * thin, 1, 1); break;
            case "dash": Dash(thin, 4, 2); break;
            case "dashedHeavy": Dash(2 * thin, 4, 2); break;
            case "dashLong": Dash(thin, 8, 3); break;
            case "dashLongHeavy": Dash(2 * thin, 8, 3); break;
            case "dotDash": Dash(thin, 4, 2, 1, 2); break;
            case "dashDotHeavy": Dash(2 * thin, 4, 2, 1, 2); break;
            case "dotDotDash": Dash(thin, 4, 2, 1, 2, 1, 2); break;
            case "dashDotDotHeavy": Dash(2 * thin, 4, 2, 1, 2, 1, 2); break;
            case "wave": Wave(dc, ink, left, right, at + thin / 2, size * 0.07, thin * 0.8); break;
            case "wavyHeavy": Wave(dc, ink, left, right, at + thin / 2, size * 0.07, thin * 1.6); break;
            case "wavyDouble":
                Wave(dc, ink, left, right, at, size * 0.06, thin * 0.7);
                Wave(dc, ink, left, right, at + 2 * thin, size * 0.06, thin * 0.7);
                break;
            default: Bar(at, thin); break;
        }

        void Bar(double y, double h) => dc.DrawRectangle(ink, null, new Rect(left, y - h / 2, right - left, h));

        void Dash(double h, params double[] dash) => dc.DrawLine(BorderPainter.PenOf(ink, h, dash), new Point(left, at), new Point(right, at));
    }

    /// <summary>A wavy line; <paramref name="swing"/> = how far it goes up and down.</summary>
    internal static void Wave(DrawingContext dc, Brush brush, double left, double right, double y, double swing, double thickness)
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
        g.Freeze();
        dc.PushClip(Clip(new Rect(left, y - 3 * swing, Math.Max(0, right - left), 6 * swing)));
        dc.DrawGeometry(null, BorderPainter.PenOf(brush, thickness, null), g);
        dc.Pop();
    }

    private static RectangleGeometry Clip(Rect r)
    {
        var g = new RectangleGeometry(r);
        g.Freeze();
        return g;
    }

    /// <summary>Fills a tab with dots, dashes or a line: characters of the text's font standing in one grid on the whole page, as Word sets them.</summary>
    private void Leaders(LineBox box, Piece p, int from, int to, Color color)
    {
        foreach (var tab in box.Line.Tabs)
        {
            if (tab.Offset < from || tab.Offset >= to || tab.Leader is not { } leader) continue;
            double left = box.XOf(tab.Offset), right = left + tab.Width;
            var c = leader switch { "hyphen" => '-', "underscore" or "heavy" => '_', "middleDot" => '·', _ => '.' };
            var g = p.Face.GlyphOf(c);
            var step = p.Face.Advance(g) * p.Size;
            if (step <= 0 || g == 0) continue;
            var first = Math.Ceiling(left / step) * step;
            var n = (int)Math.Floor((right - first) / step + 0.001);
            if (n <= 0) continue;
            Clear();
            for (var i = 0; i < n; i++)
            {
                _glyphs.Add(g);
                _advances.Add(step);
                _said?.Add(c.ToString());
            }
            Run(p, first, box.Baseline, BrushOf(color));
        }
    }
}
