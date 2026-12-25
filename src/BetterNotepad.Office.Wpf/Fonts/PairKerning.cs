using System.Buffers.Binary;
using System.Collections.Concurrent;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>Corrections between two glyphs from the "kern" feature of a font's GPOS table: single pairs and pairs of glyph classes.</summary>
internal sealed class PairKerning
{
    private readonly byte[] _table;
    private readonly double _em;
    /// <summary>Places of the pair subtables, by lookup: the first one that knows the pair counts, all lookups add up.</summary>
    private readonly List<int[]> _lookups = [];
    private readonly ConcurrentDictionary<uint, double> _known = new();

    private PairKerning(byte[] table, double em) => (_table, _em) = (table, em);

    /// <summary>The feature is there for Latin letters, not only for other scripts.</summary>
    public bool IsLatin { get; private set; }

    /// <summary>Null when the font has no such feature.</summary>
    public static PairKerning? Load(OpenTypeFile file)
    {
        var t = file.Table("GPOS");
        if (t.Length < 12) return null;
        var k = new PairKerning(t.ToArray(), file.Table("head") is { Length: >= 54 } head ? BinaryPrimitives.ReadUInt16BigEndian(head[18..]) : 2048);
        try
        {
            return k.Find() ? k : null;
        }
        catch (Exception e) when (e is ArgumentOutOfRangeException or IndexOutOfRangeException)
        {
            return null; // a damaged table
        }
    }

    /// <summary>As a fraction of the font size.</summary>
    public double Of(ushort left, ushort right)
    {
        var key = (uint)left << 16 | right;
        if (_known.TryGetValue(key, out var v)) return v;
        try
        {
            foreach (var subtables in _lookups)
                foreach (var at in subtables)
                    if (Value(at, left, right) is { } units)
                    {
                        v += units / _em;
                        break;
                    }
        }
        catch (Exception e) when (e is ArgumentOutOfRangeException or IndexOutOfRangeException)
        {
            v = 0;
        }
        return _known[key] = v;
    }

    /// <summary>All scripts together: a pair of glyphs belongs to one of them anyway.</summary>
    private bool Find()
    {
        int features = U16(6), lookups = U16(8);
        var wanted = new SortedSet<int>();
        var found = false;
        for (var i = 0; i < U16(features); i++)
        {
            var record = features + 2 + 6 * i;
            if (_table[record] != 'k' || _table[record + 1] != 'e' || _table[record + 2] != 'r' || _table[record + 3] != 'n') continue;
            found = true;
            var feature = features + U16(record + 4);
            for (var k = 0; k < U16(feature + 2); k++) wanted.Add(U16(feature + 4 + 2 * k));
        }
        IsLatin = found && HasLatin(features);
        foreach (var index in wanted)
        {
            if (index >= U16(lookups)) continue;
            var lookup = lookups + U16(lookups + 2 + 2 * index);
            var type = U16(lookup);
            var places = new List<int>();
            for (var i = 0; i < U16(lookup + 4); i++)
            {
                int at = lookup + U16(lookup + 6 + 2 * i), kind = type;
                if (kind == 9)
                {
                    kind = U16(at + 2);
                    at += (int)BinaryPrimitives.ReadUInt32BigEndian(_table.AsSpan(at + 4));
                }
                if (kind == 2) places.Add(at);
            }
            if (places.Count > 0) _lookups.Add([.. places]);
        }
        return found;
    }

    private bool HasLatin(int features)
    {
        int scripts = U16(4), at = 0;
        for (var i = 0; i < U16(scripts); i++)
        {
            var record = scripts + 2 + 6 * i;
            var tag = System.Text.Encoding.ASCII.GetString(_table, record, 4);
            if (tag == "latn" || tag == "DFLT" && at == 0) at = scripts + U16(record + 4);
        }
        if (at == 0 || U16(at) == 0) return false;
        var language = at + U16(at);
        for (var i = 0; i < U16(language + 4); i++)
        {
            var record = features + 2 + 6 * U16(language + 6 + 2 * i);
            if (_table.AsSpan(record, 4).SequenceEqual("kern"u8)) return true;
        }
        return false;
    }

    /// <summary>What a subtable says about the pair; null = it does not know it.</summary>
    private int? Value(int at, ushort left, ushort right)
    {
        var covered = Coverage(at + U16(at + 2), left);
        if (covered < 0) return null;
        int first = U16(at + 4), second = U16(at + 6), size = 2 * (System.Numerics.BitOperations.PopCount((uint)first) + System.Numerics.BitOperations.PopCount((uint)second));
        if (U16(at) == 1)
        {
            if (covered >= U16(at + 8)) return null;
            var set = at + U16(at + 10 + 2 * covered);
            int low = 0, high = U16(set) - 1;
            while (low <= high)
            {
                int middle = (low + high) / 2, record = set + 2 + middle * (2 + size), glyph = U16(record);
                if (glyph == right) return Advance(record + 2, first);
                if (glyph < right) low = middle + 1;
                else high = middle - 1;
            }
            return null;
        }
        int c1 = Class(at + U16(at + 8), left), c2 = Class(at + U16(at + 10), right);
        if (c1 >= U16(at + 12) || c2 >= U16(at + 14)) return null;
        return Advance(at + 16 + (c1 * U16(at + 14) + c2) * size, first);
    }

    /// <summary>The change of the first glyph's width in a value record.</summary>
    private int Advance(int at, int format) => (format & 4) == 0 ? 0 : BinaryPrimitives.ReadInt16BigEndian(_table.AsSpan(at + 2 * System.Numerics.BitOperations.PopCount((uint)format & 3)));

    private int Coverage(int at, ushort glyph)
    {
        int low = 0, high = U16(at + 2) - 1;
        var ranges = U16(at) == 2;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var e = at + 4 + middle * (ranges ? 6 : 2);
            if (glyph < U16(e)) high = middle - 1;
            else if (glyph > U16(ranges ? e + 2 : e)) low = middle + 1;
            else return ranges ? U16(e + 4) + glyph - U16(e) : middle;
        }
        return -1;
    }

    private int Class(int at, ushort glyph)
    {
        if (U16(at) == 1)
        {
            var i = glyph - U16(at + 2);
            return i >= 0 && i < U16(at + 4) ? U16(at + 6 + 2 * i) : 0;
        }
        int low = 0, high = U16(at + 2) - 1;
        while (low <= high)
        {
            int middle = (low + high) / 2, e = at + 4 + 6 * middle;
            if (glyph < U16(e)) high = middle - 1;
            else if (glyph > U16(e + 2)) low = middle + 1;
            else return U16(e + 4);
        }
        return 0;
    }

    private int U16(int at) => BinaryPrimitives.ReadUInt16BigEndian(_table.AsSpan(at));
}
