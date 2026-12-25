using System.Text;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>How a run's glyphs are painted (PDF text rendering modes).</summary>
internal enum TextMode { Fill = 0, FillAndStroke = 2, Invisible = 3, Clip = 7 }

/// <summary>The fonts of one file and the text operators of glyph runs: every glyph exactly where WPF draws it.</summary>
internal sealed class PdfText(PdfFile file)
{
    /// <summary>The slant of simulated italic, as DirectWrite's (87/256).</summary>
    private const double Slant = 87.0 / 256;

    /// <summary>What simulated bold adds to the outlines, as a part of the size: that much to the right and upwards.</summary>
    public const double BoldGrowth = 0.02;

    private readonly Dictionary<string, PdfFont> _fonts = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<PdfFont> _order = [];

    public PdfFont Font(GlyphTypeface face)
    {
        // simulations are applied by the text state, so all of them share the font of the file; the instances of a variable
        // font share the file too, but look different
        var key = face.FontUri.OriginalString;
        if (_fonts.TryGetValue(key, out var font) && font.IsVariable)
        {
            key += $"|{face.Weight.ToOpenTypeWeight()}|{face.Stretch.ToOpenTypeStretch()}";
            _fonts.TryGetValue(key, out font);
        }
        if (font is not null) return font;
        font = new PdfFont(face, file.Reserve());
        _fonts[key] = font;
        _order.Add(font);
        return font;
    }

    public void WriteFonts()
    {
        foreach (var font in _order) font.Write(file);
    }

    /// <param name="visible">What can be seen, in the run's coordinates: glyphs outside are left out, so that nobody finds text cut away.</param>
    public void Write(PdfStreamBuilder to, GlyphRun run, TextMode mode, System.Windows.Rect? visible = null)
    {
        var glyphs = run.GlyphIndices;
        var count = glyphs.Count;
        if (count == 0) return;
        var font = Font(run.GlyphTypeface);
        var size = run.FontRenderingEmSize;
        if (!(size > 0)) return;
        var (texts, spans) = Texts(run, font);

        var italic = (run.GlyphTypeface.StyleSimulations & StyleSimulations.ItalicSimulation) != 0;
        var slant = italic ? Slant : 0;
        // a stroke grows the outline evenly; WPF's grows only to the right and up, so the glyphs move by half of it
        var grow = (run.GlyphTypeface.StyleSimulations & StyleSimulations.BoldSimulation) != 0 ? size * BoldGrowth / 2 : 0;
        var origin = run.BaselineOrigin + new System.Windows.Vector(grow, -grow);
        var rtl = (run.BidiLevel & 1) != 0;

        to.Op("BT");
        to.Op($"{to.Font(font.Id)} {PdfFile.N(size)} Tf {(int)mode} Tr");
        to.Op($"1 0 {PdfFile.N6(slant)} -1 {PdfFile.N(origin.X)} {PdfFile.N(origin.Y)} Tm");

        var line = new StringBuilder("[");
        var open = false; // inside a hex string
        double pen = 0, rise = 0, advanced = 0;
        void Flush()
        {
            if (open) line.Append('>');
            open = false;
            if (line.Length > 1) to.Op(line.Append("]TJ").ToString());
            line.Clear().Append('[');
        }

        // where every glyph sits along the line
        var places = new (double X, double Rise)[count];
        for (var i = 0; i < count; i++)
        {
            var advance = run.AdvanceWidths[i];
            var offset = run.GlyphOffsets is { } offsets && i < offsets.Count ? offsets[i] : default;
            places[i] = (rtl ? -advanced - advance - offset.X : advanced + offset.X, offset.Y);
            advanced += advance;
        }

        var span = -1; // the ActualText span being written
        // readers expect right-to-left text in the order it is seen, left to right
        for (var k = 0; k < count; k++)
        {
            var i = rtl ? count - 1 - k : k;
            if (visible is { } v && (run.BaselineOrigin.X + places[i].X + run.AdvanceWidths[i] < v.Left || run.BaselineOrigin.X + places[i].X > v.Right)) continue;
            var inside = spans?.FindIndex(s => i >= s.Start && i < s.Start + s.Count) ?? -1;
            if (inside != span)
            {
                Flush();
                if (span >= 0) to.Op("EMC");
                span = inside;
                if (span >= 0) to.Op($"/Span <</ActualText {PdfFile.Text(spans![span].Text)}>> BDC");
            }
            var (x, up) = places[i];
            if (Math.Abs(up - rise) > 1e-6)
            {
                Flush();
                rise = up;
                to.Op($"{PdfFile.N(rise)} Ts");
            }

            var (cid, width) = font.Use(glyphs[i], texts[i]);
            var target = x - slant * rise;
            var adjust = Math.Round((pen - target) * 1000 / size, 2);
            if (adjust != 0)
            {
                if (open) line.Append('>');
                open = false;
                line.Append(PdfFile.N(adjust));
                pen -= adjust * size / 1000;
            }
            if (!open) line.Append('<');
            open = true;
            line.Append(cid.ToString("X4"));
            pen += width * size / 1000;
        }
        Flush();
        if (span >= 0) to.Op("EMC");
        if (rise != 0) to.Op("0 Ts");
        to.Op("ET");
    }

    /// <summary>
    /// The text every glyph stands for. Clusters that are neither one glyph nor one glyph per character (decomposed letters,
    /// reordered scripts) are returned as spans whose text is given as a whole.
    /// </summary>
    private static (string[] Glyphs, List<(int Start, int Count, string Text)>? Spans) Texts(GlyphRun run, PdfFont font)
    {
        var glyphs = run.GlyphIndices;
        var texts = new string[glyphs.Count];
        var characters = run.Characters;
        if (characters is null || characters.Count == 0)
        {
            for (var i = 0; i < texts.Length; i++) texts[i] = font.Readable(font.CharacterOf(glyphs[i]));
            return (texts, null);
        }
        Array.Fill(texts, "");
        var map = run.ClusterMap;
        List<(int, int, string)>? spans = null;
        for (var c = 0; c < characters.Count;)
        {
            var first = map is null || c >= map.Count ? Math.Min(c, texts.Length - 1) : map[c];
            var end = c + 1;
            while (end < characters.Count && (map is null || end >= map.Count ? Math.Min(end, texts.Length - 1) : map[end]) == first) end++;
            var next = end >= characters.Count ? texts.Length : map is null || end >= map.Count ? Math.Min(end, texts.Length - 1) : map[end];
            var n = next - first;
            if (n == 1) texts[first] = font.Readable(Clean(characters, c, end - c));
            else if (n == end - c)
                for (var i = 0; i < n; i++) texts[first + i] = font.Readable(Clean(characters, c + i, 1));
            else if (n > 1) (spans ??= []).Add((first, n, Clean(characters, c, end - c)));
            c = end;
        }
        return (texts, spans);
    }

    private static string Clean(IList<char> characters, int start, int length)
    {
        var sb = new StringBuilder(length);
        for (var i = start; i < start + length; i++) sb.Append(characters[i] < ' ' ? ' ' : characters[i]);
        return sb.ToString();
    }
}
