using System.Buffers.Binary;
using System.Collections.Concurrent;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Excel's measures of cells: paddings, how wide a text counts, column widths in characters, row heights by font.</summary>
internal static class CellMetrics
{
    /// <summary>Pixels between the edge of a cell and its text.</summary>
    public const int Padding = 2;

    public static FontFace Face(CellFont f) => FontLibrary.Get(f.Name, f.Bold, f.Italic);

    /// <summary>Points to Excel's pixels.</summary>
    public static double Px(double points) => points * 96 / 72;

    /// <summary>The widest digit of a font in whole pixels: the unit of column widths.</summary>
    public static int DigitWidth(CellFont normal) => Math.Max(1, (int)Math.Round(FontLibrary.Get(normal.Name).MaxDigitWidth * Px(normal.Size)));

    /// <summary>One step of indent: three spaces of the normal font, each in whole pixels.</summary>
    public static double IndentStep(CellFont normal)
    {
        var f = Face(normal);
        return 3 * Math.Max(1, Math.Round(f.Advance(f.GlyphOf(' ')) * Px(normal.Size)));
    }

    /// <summary>The same on paper: the spaces are counted in whole dots of the printer (measured in Excel's PDFs), which gives a little more.</summary>
    /// <param name="scale">Dots per pixel of Excel.</param>
    public static double PrintedIndentStep(CellFont normal, double scale)
    {
        var f = Face(normal);
        return 3 * Math.Max(1, Math.Round(f.Advance(f.GlyphOf(' ')) * Math.Round(Px(normal.Size) * scale)));
    }

    /// <summary>Width of a text as Excel counts it when it decides what fits: every glyph in whole pixels at 100 %.</summary>
    public static double CountedWidth(ReadOnlySpan<char> s, FontFace face, double em)
    {
        double w = 0;
        for (var i = 0; i < s.Length; i++)
        {
            int c = s[i];
            if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length) c = char.ConvertToUtf32(s[i], s[++i]);
            var g = face.GlyphOf(c);
            var f = face;
            if (g == 0 && c >= 0x20)
            {
                f = FontLibrary.For(face, c);
                g = f.GlyphOf(c);
            }
            w += Math.Round(f.Advance(g) * em);
        }
        return w;
    }

    private static readonly ConcurrentDictionary<(FontFace, int), (int Ascent, int Descent, int Air)> Parts = new();

    /// <summary>
    /// What a line of text takes at 100 %, in the whole pixels Windows gives a font of that size: above the baseline, below it, and the
    /// air Excel adds (a pixel on both sides, more for large letters).
    /// </summary>
    public static (int Ascent, int Descent, int Air) LineParts(FontFace f, double em) => Parts.GetOrAdd((f, Math.Max(1, (int)Math.Round(em))), static k =>
    {
        var (face, ppem) = k;
        if (DeviceHeights(face, ppem) is var (up, down)) return (up, down, ppem < 15 ? 1 : 2 + ppem / 32); // these round up themselves
        return ((int)Math.Round(face.Ascent * ppem), (int)Math.Round(face.Descent * ppem), 2 + ppem / 32);
    });

    /// <summary>The same on a printer: whole dots of the font at its real size, and the line between the rows as air.</summary>
    /// <param name="em">Font size in dots.</param>
    /// <param name="scale">Dots per pixel of Excel.</param>
    public static (int Ascent, int Descent, int Air) PrintedLineParts(FontFace f, double em, double scale)
    {
        em = Math.Max(1, Math.Round(em));
        return ((int)Math.Round(f.Ascent * em), (int)Math.Round(f.Descent * em), (int)Math.Round(scale * 4 / 3));
    }

    /// <summary>The heights a font states itself for a size (table "VDMX": Arial, Times New Roman and other old ones).</summary>
    private static (int, int)? DeviceHeights(FontFace f, int ppem)
    {
        var t = new OpenTypeFile(f.Glyphs).Table("VDMX");
        if (t.Length < 6) return null;
        int ratios = BinaryPrimitives.ReadUInt16BigEndian(t[4..]);
        for (var i = 0; i < ratios && 6 + 4 * i + 4 <= t.Length; i++)
        {
            byte x = t[6 + 4 * i + 1], y0 = t[6 + 4 * i + 2], y1 = t[6 + 4 * i + 3];
            if (!(x == 0 && y0 == 0 && y1 == 0) && !(x >= y0 && x <= y1)) continue; // not for square pixels
            var at = 6 + 4 * ratios + 2 * i;
            if (at + 2 > t.Length) return null;
            int group = BinaryPrimitives.ReadUInt16BigEndian(t[at..]);
            if (group + 4 > t.Length) return null;
            int count = BinaryPrimitives.ReadUInt16BigEndian(t[group..]);
            for (var r = 0; r < count && group + 4 + 6 * r + 6 <= t.Length; r++)
            {
                var e = t[(group + 4 + 6 * r)..];
                if (BinaryPrimitives.ReadUInt16BigEndian(e) == ppem) return (BinaryPrimitives.ReadInt16BigEndian(e[2..]), -BinaryPrimitives.ReadInt16BigEndian(e[4..]));
            }
            return null;
        }
        return null;
    }

    /// <summary>Height of a row with one line of this font, in pixels.</summary>
    public static double LineHeight(CellFont f)
    {
        var (up, down, air) = LineParts(Face(f), Px(f.Size));
        return up + down + air;
    }

    /// <summary>Lets go of fonts (the last sheet was closed).</summary>
    public static void Trim() => Parts.Clear();
}
