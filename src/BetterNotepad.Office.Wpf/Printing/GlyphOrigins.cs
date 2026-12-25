using System.Buffers.Binary;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// Finds what a glyph without a character of its own stands for: the small digits and tall brackets of equations, ligatures and other
/// stylistic forms. Read backwards from the font's substitutions ('GSUB') and its table of stretched forms ('MATH').
/// </summary>
internal static class GlyphOrigins
{
    /// <returns>Glyph → the glyphs it was made of.</returns>
    public static Dictionary<ushort, ushort[]> Read(OpenTypeFile font)
    {
        var origins = new Dictionary<ushort, ushort[]>();
        try
        {
            Substitutions(font.Table("GSUB"), origins);
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException)
        {
            // a damaged table: what was found so far
        }
        try
        {
            Stretched(font.Table("MATH"), origins);
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException)
        {
        }
        return origins;
    }

    private static int U16(ReadOnlySpan<byte> t, int at) => BinaryPrimitives.ReadUInt16BigEndian(t[at..]);

    private static void Substitutions(ReadOnlySpan<byte> t, Dictionary<ushort, ushort[]> origins)
    {
        if (t.Length < 10) return;
        var lookups = U16(t, 8);
        for (int i = 0, n = U16(t, lookups); i < n; i++)
        {
            var lookup = lookups + U16(t, lookups + 2 + 2 * i);
            int type = U16(t, lookup), tables = U16(t, lookup + 4);
            for (var k = 0; k < tables; k++)
            {
                int at = lookup + U16(t, lookup + 6 + 2 * k), kind = type;
                if (kind == 7) // the real table lies further away
                {
                    kind = U16(t, at + 2);
                    at += (int)BinaryPrimitives.ReadUInt32BigEndian(t[(at + 4)..]);
                }
                if (kind is not (1 or 3 or 4)) continue;
                var from = Coverage(t, at + U16(t, at + 2));
                var format = U16(t, at);
                for (var c = 0; c < from.Count; c++)
                    switch (kind)
                    {
                        case 1 when format == 1: origins.TryAdd((ushort)(from[c] + U16(t, at + 4)), [from[c]]); break;
                        case 1: origins.TryAdd((ushort)U16(t, at + 6 + 2 * c), [from[c]]); break;
                        case 3:
                            var set = at + U16(t, at + 6 + 2 * c);
                            for (int a = 0, count = U16(t, set); a < count; a++) origins.TryAdd((ushort)U16(t, set + 2 + 2 * a), [from[c]]);
                            break;
                        default:
                            var ligatures = at + U16(t, at + 6 + 2 * c);
                            for (int a = 0, count = U16(t, ligatures); a < count; a++)
                            {
                                var one = ligatures + U16(t, ligatures + 2 + 2 * a);
                                var parts = new ushort[U16(t, one + 2)];
                                if (parts.Length is 0 or > 16) continue;
                                parts[0] = from[c];
                                for (var p = 1; p < parts.Length; p++) parts[p] = (ushort)U16(t, one + 2 + 2 * p);
                                origins.TryAdd((ushort)U16(t, one), parts);
                            }
                            break;
                    }
            }
        }
    }

    private static void Stretched(ReadOnlySpan<byte> t, Dictionary<ushort, ushort[]> origins)
    {
        if (t.Length < 10 || U16(t, 8) is not (> 0 and var variants)) return;
        for (int axis = 0, first = 0; axis < 2; axis++) // vertical, then horizontal
        {
            var count = U16(t, variants + 6 + 2 * axis);
            if (U16(t, variants + 2 + 2 * axis) is > 0 and var coverage)
            {
                var glyphs = Coverage(t, variants + coverage);
                for (var i = 0; i < count && i < glyphs.Count; i++)
                {
                    var one = variants + U16(t, variants + 10 + 2 * (first + i));
                    for (int v = 0, n = U16(t, one + 2); v < n; v++) Add(U16(t, one + 4 + 4 * v), glyphs[i]);
                    if (U16(t, one) is not (> 0 and var assembly)) continue;
                    for (int p = 0, n = U16(t, one + assembly + 4); p < n; p++) Add(U16(t, one + assembly + 6 + 10 * p), glyphs[i]);
                }
            }
            first += count;
        }

        void Add(int glyph, ushort of)
        {
            if (glyph != of) origins.TryAdd((ushort)glyph, [of]);
        }
    }

    private static List<ushort> Coverage(ReadOnlySpan<byte> t, int at)
    {
        var glyphs = new List<ushort>();
        var n = U16(t, at + 2);
        for (var i = 0; i < n; i++)
            if (U16(t, at) == 1) glyphs.Add((ushort)U16(t, at + 4 + 2 * i));
            else
                for (int g = U16(t, at + 4 + 6 * i), last = U16(t, at + 6 + 6 * i); g <= last; g++) glyphs.Add((ushort)g);
        return glyphs;
    }
}
