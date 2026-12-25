using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Printing;
using WpfText = System.Windows.Media.FormattedText;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>How a piece of text looks; <see cref="Em"/> in device pixels.</summary>
internal readonly record struct TextStyle(FontFace Face, double Em, Brush Brush, UnderlineKind Underline = UnderlineKind.None, bool Strike = false, ScriptPosition Script = ScriptPosition.Baseline)
{
    /// <summary>Superscript and subscript are drawn smaller.</summary>
    public double DrawnEm => Script == ScriptPosition.Baseline ? Em : Em * 0.66;

    /// <summary>How far above (positive) the baseline the text stands.</summary>
    public double Rise => Script switch { ScriptPosition.Superscript => Em * 0.33, ScriptPosition.Subscript => -Em * 0.14, _ => 0 };

}

/// <summary>Text with one look, the way layout takes it.</summary>
internal readonly record struct StyledText(string Text, TextStyle Style);

/// <summary>
/// The text of a cell laid out in lines: glyphs with exact widths, fallback fonts, wrapping at spaces and hyphens, several looks in one
/// text. Drawn as glyph runs, so a screen full of cells costs little. Device pixels.
/// </summary>
internal sealed class CellText
{
    /// <summary>Glyphs of one font next to each other (or a piece the simple path cannot shape: Arabic, Hindi…).</summary>
    private sealed class Piece
    {
        public TextStyle Style;
        public FontFace Face = null!;
        public ushort[] Glyphs = [];
        public double[] Advances = [];
        public double X, Width;
        public WpfText? Complex;
        /// <summary>What the glyphs stand for, only on the way to paper or a PDF.</summary>
        public string[]? Said;
        /// <summary>Spaces in it, for justified lines.</summary>
        public int Spaces;
        public ushort SpaceGlyph;
    }

    private sealed class Line
    {
        public readonly List<Piece> Pieces = [];
        public double Width, Top, Baseline;
        /// <summary>Whole pixels at 100 %.</summary>
        public int Ascent, Descent, Air;
        /// <summary>The line ends with the paragraph: not stretched when justified.</summary>
        public bool Ends;
    }

    private readonly List<Line> _lines = [];
    private readonly double _scale;
    /// <summary>Lines are as high as the printer's font makes them, in its dots, not whole pixels grown with the zoom.</summary>
    private readonly bool _printing = PrintScope.IsOn;

    /// <param name="scale">Device pixels per pixel of Excel: heights are whole pixels at 100 % and grow with the zoom.</param>
    private CellText(double scale) => _scale = scale;

    /// <summary>The widest line.</summary>
    public double Width { get; private set; }

    public double Height { get; private set; }

    public int LineCount => _lines.Count;

    /// <summary>What the last line needs below its baseline.</summary>
    public double Descent => _lines.Count == 0 ? 0 : _lines[^1].Descent * (_printing ? 1 : Scale);

    /// <summary>Distance from the top to the first baseline.</summary>
    public double Baseline => _lines.Count == 0 ? 0 : _lines[0].Baseline;

    // ───────────── layout ─────────────

    /// <summary>One line of one look: the usual cell.</summary>
    public static CellText Single(string text, in TextStyle style, double scale, FormatGap[]? gaps = null)
    {
        var t = new CellText(scale);
        var line = new Line { Ends = true };
        t.Grow(line, style);
        Shape(text, style, line);
        if (gaps is not null && line.Pieces is [{ Complex: null } only] && only.Glyphs.Length == text.Length)
            foreach (var g in gaps)
            {
                // a space as wide as another character ("_)")
                if ((uint)g.Index >= (uint)text.Length) continue;
                var wide = Measure([g.Width], style);
                only.Width += wide - only.Advances[g.Index];
                line.Width += wide - only.Advances[g.Index];
                only.Advances[g.Index] = wide;
            }
        t.Add(line, style);
        return t;
    }

    /// <param name="wrapWidth">Longer lines are broken; infinity = only at line breaks in the text.</param>
    /// <param name="breaks">Line breaks in the text count (cells that wrap); otherwise they are left out, as Excel does.</param>
    public static CellText Layout(ReadOnlySpan<StyledText> runs, double wrapWidth, bool breaks, double scale)
    {
        var t = new CellText(scale);
        if (runs.Length == 0) return t;
        var line = new Line();
        var last = runs[0].Style;
        foreach (var run in runs)
        {
            last = run.Style;
            t.Grow(line, last);
            var s = run.Text;
            var at = 0;
            while (at < s.Length)
            {
                var nl = s.AsSpan(at).IndexOfAny('\n', '\r');
                var end = nl < 0 ? s.Length : at + nl;
                if (double.IsPositiveInfinity(wrapWidth) || !breaks) Shape(at == 0 && end == s.Length ? s : s[at..end], run.Style, line);
                else line = t.Wrap(s, at, end, run.Style, line, wrapWidth);
                if (nl < 0) break;
                at = end + (s[end] == '\r' && end + 1 < s.Length && s[end + 1] == '\n' ? 2 : 1);
                if (!breaks) continue;
                line.Ends = true;
                t.Add(line, run.Style);
                t.Grow(line = new Line(), run.Style);
            }
        }
        line.Ends = true;
        t.Add(line, last);
        return t;
    }

    /// <summary>Fills lines word by word; gives back the line still open.</summary>
    private Line Wrap(string s, int from, int to, in TextStyle style, Line line, double width)
    {
        var at = from;
        while (at < to)
        {
            // a word with the spaces behind it; spaces at the end of a line may stick out
            var end = at;
            while (end < to && s[end] != ' ' && !(end > at && s[end - 1] is '-' or '–' && s[end] != ' ' && !char.IsDigit(s[end]))) end++;
            var word = end;
            while (end < to && s[end] == ' ') end++;
            var w = Measure(s.AsSpan(at, word - at), style);
            if (line.Width > 0 && line.Width + w > width + 0.01)
            {
                Add(line, style);
                Grow(line = new Line(), style);
            }
            if (line.Width == 0 && w > width)
            {
                // longer than a whole line: broken anywhere
                var n = Fit(s.AsSpan(at, word - at), style, width);
                Shape(s.Substring(at, n), style, line);
                Add(line, style);
                Grow(line = new Line(), style);
                at += n;
                continue;
            }
            Shape(s[at..end], style, line);
            at = end;
        }
        return line;
    }

    private static int Fit(ReadOnlySpan<char> s, in TextStyle style, double width)
    {
        double w = 0;
        var i = 0;
        while (i < s.Length)
        {
            var n = char.IsHighSurrogate(s[i]) && i + 1 < s.Length ? 2 : 1;
            w += Measure(s.Slice(i, n), style);
            if (w > width && i > 0) break;
            i += n;
        }
        return i;
    }

    private void Add(Line line, in TextStyle style)
    {
        if (line.Pieces.Count == 0) Grow(line, style);
        line.Top = Height;
        // whole pixels keep the baselines sharp
        line.Baseline = _printing ? line.Ascent : Math.Round((1 + line.Ascent) * Scale);
        _lines.Add(line);
        Width = Math.Max(Width, line.Width);
        Height += _printing ? line.Ascent + line.Descent + line.Air : Math.Round((line.Ascent + line.Descent + line.Air) * Scale);
    }

    private double Scale => _scale > 0 ? _scale : 1;

    /// <summary>Makes a line high enough for a font.</summary>
    private void Grow(Line line, in TextStyle style)
    {
        var (ascent, descent, air) = _printing ? CellMetrics.PrintedLineParts(style.Face, style.Em, Scale) : CellMetrics.LineParts(style.Face, style.Em / Scale);
        line.Ascent = Math.Max(line.Ascent, ascent);
        line.Descent = Math.Max(line.Descent, descent);
        line.Air = Math.Max(line.Air, air);
    }

    /// <summary>Width of a text in one line.</summary>
    public static double Measure(ReadOnlySpan<char> s, in TextStyle style)
    {
        if (NeedsShaping(s))
        {
            var line = new Line();
            Shape(s.ToString(), style, line);
            return line.Width;
        }
        double w = 0;
        var face = style.Face;
        for (var i = 0; i < s.Length; i++)
        {
            int c = s[i];
            if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length) c = char.ConvertToUtf32(s[i], s[++i]);
            var g = face.GlyphOf(c);
            if (g != 0 || c < 0x20) w += face.Advance(g);
            else
            {
                var f = FontLibrary.For(face, c);
                w += f.Advance(f.GlyphOf(c));
            }
        }
        return w * style.DrawnEm;
    }

    /// <summary>Scripts whose letters change with their neighbours or run right to left: left to WPF's text engine.</summary>
    internal static bool NeedsShaping(ReadOnlySpan<char> s)
    {
        foreach (var c in s)
            if (c >= 0x0590 && (c < 0x1100 && c is not (>= (char)0x10A0 and <= (char)0x10FF)
                || c is >= (char)0x1780 and < (char)0x1800 or >= (char)0xFB1D and < (char)0xFE00 or >= (char)0xFE70 and < (char)0xFF00)) return true;
        return false;
    }

    private static void Shape(string s, in TextStyle style, Line line)
    {
        if (s.Length == 0) return;
        if (NeedsShaping(s))
        {
            var family = new FontFamily(style.Face.IsSubstitute ? "Segoe UI" : style.Face.Family);
            var bold = style.Face.SimulateBold || style.Face.Glyphs.Weight.ToOpenTypeWeight() >= 600;
            var italic = style.Face.SimulateItalic || style.Face.Glyphs.Style != FontStyles.Normal;
            var rtl = s.Any(c => c is >= '\u0590' and < '\u0900' or >= '\uFB1D' and < '\uFE00' or >= '\uFE70' and < '\uFF00');
            var t = new WpfText(s, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface(family, italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold
                : FontWeights.Normal, FontStretches.Normal),
                style.DrawnEm, style.Brush, 1) { FlowDirection = rtl ? FlowDirection.RightToLeft : FlowDirection.LeftToRight, MaxLineCount = 1 };
            line.Pieces.Add(new Piece { Style = style, Face = style.Face, Complex = t, X = line.Width, Width = t.WidthIncludingTrailingWhitespace });
            line.Width += t.WidthIncludingTrailingWhitespace;
            return;
        }

        var em = style.DrawnEm;
        var own = style.Face;
        var glyphs = new ushort[s.Length];
        var advances = new double[s.Length];
        var said = PrintScope.IsOn ? new string[s.Length] : null;
        int n = 0, start = 0, spaces = 0;
        double x = line.Width, width = 0;
        var face = own;
        for (var i = 0; i < s.Length; i++)
        {
            int c = s[i];
            if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length) c = char.ConvertToUtf32(s[i], s[++i]);
            if (c is 0xFE0F or 0x200D or 0x200B or 0xFEFF or '\n' or '\r') continue;
            if (c == '\t') c = ' ';
            var f = own;
            var g = own.GlyphOf(c);
            if (g == 0 && c >= 0x20)
            {
                f = FontLibrary.For(own, c);
                g = f.GlyphOf(c);
            }
            if (!ReferenceEquals(f, face))
            {
                Flush(style, line);
                face = f;
            }
            if (c == ' ') spaces++;
            if (said is not null) said[n] = c is 0xA0 or 0x202F ? " " : char.ConvertFromUtf32(c is >= 0xD800 and <= 0xDFFF ? 0xFFFD : c);
            glyphs[n] = g;
            advances[n] = f.Advance(g) * em;
            width += advances[n++];
        }
        Flush(style, line);
        line.Width = x;

        void Flush(in TextStyle st, Line l)
        {
            if (n > start)
            {
                var whole = start == 0 && n == glyphs.Length;
                l.Pieces.Add(new Piece
                {
                    Style = st, Face = face, Glyphs = whole ? glyphs : glyphs[start..n], Advances = whole ? advances : advances[start..n], X = x, Width = width, Spaces = spaces, SpaceGlyph = face.GlyphOf(' '), Said = said?[start..n],
                });
                x += width;
            }
            start = n;
            width = 0;
            spaces = 0;
        }
    }

    // ───────────── drawing ─────────────

    /// <summary>Where the lines stand inside the box: 0 left … 1 right.</summary>
    /// <param name="x">Left edge of the box.</param>
    /// <param name="width">Width of the box (lines may be wider).</param>
    /// <param name="align">0 = left, 0.5 = centered, 1 = right.</param>
    /// <param name="justify">Stretch the lines to the box (all but the last one unless <paramref name="justifyLast"/>).</param>
    /// <param name="spread">Extra room between lines (vertical justify).</param>
    public void Draw(DrawingContext dc, double x, double y, double width, double align, bool justify = false, bool justifyLast = false, double spread = 0)
    {
        var n = 0;
        foreach (var line in _lines)
        {
            var baseline = y + line.Top + line.Baseline + (_lines.Count > 1 ? spread * n++ : 0);
            double stretch = 0;
            var left = x + (width - line.Width) * align;
            if (justify && (!line.Ends || justifyLast))
            {
                var (spaces, trailing) = CountSpaces(line);
                if (spaces > 0 && line.Width - trailing < width)
                {
                    stretch = (width - (line.Width - trailing)) / spaces;
                    left = x;
                }
            }
            var shift = 0.0;
            foreach (var p in line.Pieces)
            {
                Draw(dc, p, left + p.X + shift, baseline, stretch);
                shift += p.Spaces * stretch;
            }
        }
    }

    /// <summary>Spaces between words, and the width of those behind the last word.</summary>
    private static (int Count, double Trailing) CountSpaces(Line line)
    {
        var n = line.Pieces.Sum(p => p.Spaces);
        double trailing = 0;
        for (var i = line.Pieces.Count - 1; i >= 0; i--)
        {
            var p = line.Pieces[i];
            var g = p.Glyphs.Length - 1;
            for (; g >= 0 && p.Glyphs[g] == p.SpaceGlyph; g--)
            {
                n--;
                trailing += p.Advances[g];
            }
            if (g >= 0 || p.Complex is not null) break;
        }
        return (n, trailing);
    }

    private static void Draw(DrawingContext dc, Piece p, double x, double baseline, double stretch)
    {
        var st = p.Style;
        var width = p.Width + p.Spaces * stretch;
        if (p.Complex is { } c)
        {
            dc.DrawText(c, new Point(c.FlowDirection == FlowDirection.RightToLeft ? x + p.Width : x, baseline - st.Rise - c.Baseline));
        }
        else
        {
            var advances = p.Advances;
            if (stretch > 0 && p.Spaces > 0)
            {
                advances = (double[])advances.Clone();
                for (var i = 0; i < advances.Length; i++)
                    if (p.Glyphs[i] == p.SpaceGlyph) advances[i] += stretch;
            }
            var typeface = p.Face.Glyphs;
            if (p.Face.Simulations != StyleSimulations.None && typeface.StyleSimulations != p.Face.Simulations) typeface = Simulated(p.Face);
            var (characters, clusters) = PrintScope.Characters(p.Said, p.Glyphs.Length);
            dc.DrawGlyphRun(st.Brush, new GlyphRun(typeface, 0, false, st.DrawnEm, 1, p.Glyphs, new Point(x, baseline - st.Rise), advances, null, characters, null, clusters, null, null));
        }
        if (st.Underline is UnderlineKind.Single or UnderlineKind.Double)
        {
            var h = Math.Max(1, Math.Round(st.Face.UnderlineSize * st.Em));
            var y = Math.Round(baseline + Math.Max(1, st.Face.UnderlinePosition * st.Em - h / 2));
            dc.DrawRectangle(st.Brush, null, new Rect(x, y, width, h));
            if (st.Underline == UnderlineKind.Double) dc.DrawRectangle(st.Brush, null, new Rect(x, y + h + Math.Max(1, h), width, h));
        }
        if (st.Strike)
        {
            var h = Math.Max(1, Math.Round((st.Face.StrikeSize > 0 ? st.Face.StrikeSize : 0.05) * st.Em));
            dc.DrawRectangle(st.Brush, null, new Rect(x, Math.Round(baseline - st.Rise - (st.Face.StrikePosition > 0 ? st.Face.StrikePosition : 0.26) * st.DrawnEm - h / 2), width, h));
        }
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<FontFace, GlyphTypeface> SimulatedFaces = [];

    /// <summary>The same font file with thickened / slanted glyphs, for families without a bold or italic of their own.</summary>
    private static GlyphTypeface Simulated(FontFace f) => SimulatedFaces.GetValue(f, static k =>
    {
        try
        {
            return new GlyphTypeface(k.Glyphs.FontUri, k.Simulations);
        }
        catch (Exception)
        {
            return k.Glyphs; // drawn plain rather than not at all
        }
    });
}
