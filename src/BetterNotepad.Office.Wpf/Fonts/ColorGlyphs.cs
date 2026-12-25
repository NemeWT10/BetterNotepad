using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>
/// The colored glyphs of an emoji font: outlines painted over each other, from its COLR table with the colors of CPAL. WPF itself
/// draws only the black outlines. Newer fonts also describe gradients; their flat layers are used.
/// </summary>
internal sealed class ColorGlyphs
{
    private const double Size = 64;

    private readonly byte[] _glyphs, _layers, _colors;
    private readonly ConcurrentDictionary<ushort, WeakReference<DrawingGroup>> _drawings = new();

    private ColorGlyphs(byte[] glyphs, byte[] layers, byte[] colors) => (_glyphs, _layers, _colors) = (glyphs, layers, colors);

    /// <summary>Null when the font has no colors.</summary>
    public static ColorGlyphs? Load(OpenTypeFile file)
    {
        ReadOnlySpan<byte> colr = file.Table("COLR"), cpal = file.Table("CPAL");
        if (colr.Length < 14 || cpal.Length < 14) return null;
        try
        {
            int glyphs = U16(colr, 2), layers = U16(colr, 12), first = U16(cpal, 12);
            // only what is needed: these fonts are large
            return glyphs == 0 ? null : new ColorGlyphs(colr.Slice(U32(colr, 4), glyphs * 6).ToArray(), colr.Slice(U32(colr, 8), layers * 4).ToArray(), cpal.Slice(U32(cpal, 8) + first * 4, U16(cpal, 2) * 4).ToArray());
        }
        catch (ArgumentOutOfRangeException)
        {
            return null; // a damaged table
        }
    }

    /// <summary>A glyph with its origin at (0, 0) for a font size of one, null when it has no colors.</summary>
    public DrawingGroup? Of(GlyphTypeface face, ushort glyph)
    {
        if (_drawings.TryGetValue(glyph, out var weak) && weak.TryGetTarget(out var known)) return known;
        int low = 0, high = _glyphs.Length / 6 - 1;
        while (low <= high)
        {
            int middle = (low + high) / 2, g = U16(_glyphs, middle * 6);
            if (g < glyph) low = middle + 1;
            else if (g > glyph) high = middle - 1;
            else
            {
                var drawing = Make(face, U16(_glyphs, middle * 6 + 2), U16(_glyphs, middle * 6 + 4));
                _drawings[glyph] = new WeakReference<DrawingGroup>(drawing);
                return drawing;
            }
        }
        return null;
    }

    private DrawingGroup Make(GlyphTypeface face, int first, int count)
    {
        var all = new DrawingGroup { Transform = new ScaleTransform(1 / Size, 1 / Size) };
        for (var i = first; i < first + count && i * 4 + 4 <= _layers.Length; i++)
        {
            int color = U16(_layers, i * 4 + 2) * 4;
            // the color without a place in the table is that of the text
            var brush = new SolidColorBrush(color + 4 <= _colors.Length ? Color.FromArgb(_colors[color + 3], _colors[color + 2], _colors[color + 1], _colors[color]) : Colors.Black);
            all.Children.Add(new GeometryDrawing(brush, null, face.GetGlyphOutline((ushort)U16(_layers, i * 4), Size, Size)));
        }
        all.Freeze();
        return all;
    }

    private static int U16(ReadOnlySpan<byte> s, int at) => BinaryPrimitives.ReadUInt16BigEndian(s[at..]);

    private static int U32(ReadOnlySpan<byte> s, int at) => (int)BinaryPrimitives.ReadUInt32BigEndian(s[at..]);
}
