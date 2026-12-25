using System.Buffers.Binary;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>
/// Standard ligatures of a font ("fi", "tt"): the "liga" and "clig" substitutions of its GSUB table for Latin text. Contextual
/// alternates are not applied.
/// </summary>
internal sealed class Ligatures
{
    /// <summary>By first glyph: the glyphs that have to follow and what all of them become, longest first.</summary>
    private readonly Dictionary<ushort, List<(ushort[] Others, ushort Glyph)>> _byFirst = [];

    /// <summary>All of them: the letters' glyphs and the one that stands for them.</summary>
    public IEnumerable<(ushort[] Letters, ushort Glyph)> All => _byFirst.SelectMany(p => p.Value.Select(l => ((ushort[])[p.Key, .. l.Others], l.Glyph)));

    /// <param name="features">The features whose substitutions count.</param>
    public static Ligatures Load(OpenTypeFile file, params ReadOnlySpan<string> features)
    {
        var l = new Ligatures();
        try
        {
            var t = file.Table("GSUB");
            if (t.Length > 10) l.Read(t, features.IsEmpty ? ["liga", "clig"] : features);
        }
        catch (ArgumentOutOfRangeException)
        {
            l._byFirst.Clear(); // a damaged table: no ligatures
        }
        foreach (var list in l._byFirst.Values) list.Sort((a, b) => b.Others.Length.CompareTo(a.Others.Length));
        return l;
    }

    /// <summary>The longest ligature the glyphs begin with; 0 = none.</summary>
    public int Match(ReadOnlySpan<ushort> glyphs, out ushort ligature)
    {
        ligature = 0;
        if (glyphs.Length < 2 || !_byFirst.TryGetValue(glyphs[0], out var list)) return 0;
        foreach (var (rest, glyph) in list)
            if (glyphs[1..].StartsWith(rest))
            {
                ligature = glyph;
                return rest.Length + 1;
            }
        return 0;
    }

    private void Read(ReadOnlySpan<byte> t, ReadOnlySpan<string> tags)
    {
        ReadOnlySpan<byte> scripts = t[U16(t, 4)..], features = t[U16(t, 6)..], lookups = t[U16(t, 8)..];
        var wanted = new HashSet<int>();
        foreach (var f in FeaturesOf(scripts))
        {
            if (f >= U16(features, 0)) continue;
            var record = features[(2 + 6 * f)..];
            var tag = System.Text.Encoding.ASCII.GetString(record[..4]);
            if (!tags.Contains(tag)) continue;
            var feature = features[U16(record, 4)..];
            for (var i = 0; i < U16(feature, 2); i++) wanted.Add(U16(feature, 4 + 2 * i));
        }
        foreach (var index in wanted.Order())
        {
            if (index >= U16(lookups, 0)) continue;
            var lookup = lookups[U16(lookups, 2 + 2 * index)..];
            int type = U16(lookup, 0), count = U16(lookup, 4);
            for (var i = 0; i < count; i++)
            {
                var sub = lookup[U16(lookup, 6 + 2 * i)..];
                var kind = type;
                if (kind == 7)
                {
                    kind = U16(sub, 2);
                    sub = sub[(int)BinaryPrimitives.ReadUInt32BigEndian(sub[4..])..];
                }
                if (kind == 4) ReadLigatures(sub);
            }
        }
    }

    /// <summary>Feature indices of the Latin script, else of the default one.</summary>
    private static List<int> FeaturesOf(ReadOnlySpan<byte> scripts)
    {
        int count = U16(scripts, 0), at = -1;
        for (var i = 0; i < count; i++)
        {
            var tag = System.Text.Encoding.ASCII.GetString(scripts.Slice(2 + 6 * i, 4));
            if (tag == "latn" || tag == "DFLT" && at < 0) at = U16(scripts, 6 + 6 * i);
        }
        var list = new List<int>();
        if (at < 0) return list;
        var script = scripts[at..];
        var language = U16(script, 0);
        if (language == 0) return list;
        var system = script[language..];
        for (var i = 0; i < U16(system, 4); i++) list.Add(U16(system, 6 + 2 * i));
        return list;
    }

    private void ReadLigatures(ReadOnlySpan<byte> sub)
    {
        var first = Coverage(sub[U16(sub, 2)..]);
        for (var i = 0; i < U16(sub, 4) && i < first.Count; i++)
        {
            var set = sub[U16(sub, 6 + 2 * i)..];
            for (var k = 0; k < U16(set, 0); k++)
            {
                var lig = set[U16(set, 2 + 2 * k)..];
                var rest = new ushort[Math.Max(0, U16(lig, 2) - 1)];
                for (var c = 0; c < rest.Length; c++) rest[c] = U16(lig, 4 + 2 * c);
                if (rest.Length == 0) continue;
                if (!_byFirst.TryGetValue(first[i], out var list)) _byFirst[first[i]] = list = [];
                list.Add((rest, U16(lig, 0)));
            }
        }
    }

    private static List<ushort> Coverage(ReadOnlySpan<byte> c)
    {
        var list = new List<ushort>();
        for (var i = 0; i < U16(c, 2); i++)
        {
            if (U16(c, 0) == 1) list.Add(U16(c, 4 + 2 * i));
            else
                for (int g = U16(c, 4 + 6 * i), end = U16(c, 6 + 6 * i); g <= end; g++) list.Add((ushort)g);
        }
        return list;
    }

    private static ushort U16(ReadOnlySpan<byte> s, int at) => BinaryPrimitives.ReadUInt16BigEndian(s[at..]);
}
