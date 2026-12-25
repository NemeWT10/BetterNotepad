using System.Collections.Concurrent;
using System.Text;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>
/// A piece of text in one font, measured with the same design widths the page layout uses and drawn as glyph runs. Characters
/// the font lacks come from fallback fonts. Points; immutable, usable from any thread.
/// </summary>
internal sealed class TextLine
{
    private readonly record struct Part(FontFace Face, ushort[] Glyphs, double[] Advances, double Width);

    private static readonly ConcurrentDictionary<(Uri, StyleSimulations), GlyphTypeface> Simulated = new();

    private readonly List<Part> _parts = [];
    private readonly Brush _brush;
    private readonly FontFace _face;

    private TextLine(string text, FontFace face, double size, Brush brush)
    {
        Text = text;
        Size = size;
        _face = face;
        _brush = brush;
    }

    public string Text { get; }
    public double Size { get; }
    public double Width { get; private set; }
    public double Ascent => _face.Ascent * Size;
    public double Descent => _face.Descent * Size;
    public double LineHeight => _face.LineHeight * Size;

    /// <param name="spacing">Extra points after every character.</param>
    public static TextLine Of(string text, FontFace face, double size, Brush brush, double spacing = 0)
    {
        var t = new TextLine(text, face, size, brush);
        List<ushort>? glyphs = null;
        List<double>? advances = null;
        FontFace? current = null;
        double width = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            if (rune.Value is < 0x20 or 0xAD or 0x200B or 0xFEFF) continue;
            var f = FontLibrary.For(face, rune.Value);
            if (!ReferenceEquals(f, current))
            {
                Flush();
                (current, glyphs, advances, width) = (f, [], [], 0);
            }
            var g = f.GlyphOf(rune.Value);
            var a = f.Advance(g) * size + spacing;
            glyphs!.Add(g);
            advances!.Add(a);
            width += a;
        }
        Flush();
        return t;

        void Flush()
        {
            if (glyphs is not { Count: > 0 }) return;
            t._parts.Add(new Part(current!, [.. glyphs], [.. advances!], width));
            t.Width += width;
        }
    }

    /// <summary>The width text would take, without building it.</summary>
    public static double Measure(ReadOnlySpan<char> text, FontFace face, double size, double spacing = 0)
    {
        double w = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            if (rune.Value is < 0x20 or 0xAD or 0x200B or 0xFEFF) continue;
            var f = FontLibrary.For(face, rune.Value);
            w += f.Advance(f.GlyphOf(rune.Value)) * size + spacing;
        }
        return w;
    }

    /// <summary>The same text cut with an ellipsis when it is wider than <paramref name="width"/>.</summary>
    public TextLine Fitted(double width)
    {
        if (Width <= width) return this;
        var n = Text.Length;
        while (n > 0)
        {
            n--;
            if (n > 0 && char.IsLowSurrogate(Text[n])) continue;
            var cut = Text[..n].TrimEnd() + "…";
            if (Measure(cut, _face, Size) <= width) return Of(cut, _face, Size, _brush);
        }
        return Of("", _face, Size, _brush);
    }

    /// <summary>Draws with the left end of the baseline at (x, y).</summary>
    public void Draw(DrawingContext dc, double x, double y)
    {
        foreach (var p in _parts)
        {
            if (Run(p, x, y) is { } run) dc.DrawGlyphRun(_brush, run);
            x += p.Width;
        }
    }

    /// <summary>The outlines of the letters, for text with a border, gradient or shape of its own.</summary>
    public Geometry Outline(double x, double y)
    {
        var g = new GeometryGroup { FillRule = FillRule.Nonzero };
        foreach (var p in _parts)
        {
            if (Run(p, x, y) is { } run) g.Children.Add(run.BuildGeometry());
            x += p.Width;
        }
        return g.Frozen();
    }

    private GlyphRun? Run(Part p, double x, double y)
    {
        try
        {
            return new GlyphRun(Typeface(p.Face), 0, false, Size, 1.25f, p.Glyphs, new Point(x, y), p.Advances, null, null, null, null, null, null);
        }
        catch (Exception ex) when (ex is ArgumentException or OverflowException)
        {
            return null; // zero or absurd sizes
        }
    }

    public static GlyphTypeface Typeface(FontFace face) =>
        face.Simulations == StyleSimulations.None ? face.Glyphs : Simulated.GetOrAdd((face.Glyphs.FontUri, face.Simulations), static k => new GlyphTypeface(k.Item1, k.Item2));
}
