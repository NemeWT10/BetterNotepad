using System.Buffers.Binary;
using System.IO;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>A TrueType font holding only some glyphs, renumbered from 0 (.notdef), for embedding in a PDF.</summary>
internal static class TrueTypeSubset
{
    /// <summary>
    /// <paramref name="glyphs"/> are the glyph numbers of the source that are drawn; <paramref name="map"/> gives their numbers in
    /// the result. Null when the font's tables cannot be read. Without <paramref name="hinting"/> the programs that fit outlines to
    /// screen pixels are left out (most of the size of many fonts, and no use on paper).
    /// </summary>
    public static byte[]? Build(OpenTypeFile font, IEnumerable<ushort> glyphs, bool hinting, out Dictionary<ushort, ushort> map)
    {
        map = new() { [0] = 0 };
        var head = font.Table("head");
        var maxp = font.Table("maxp");
        var hhea = font.Table("hhea");
        var hmtx = font.Table("hmtx");
        var loca = font.Table("loca");
        var glyf = font.Table("glyf");
        if (head.Length < 54 || maxp.Length < 6 || hhea.Length < 36 || loca.IsEmpty || hmtx.Length < 4) return null;
        var longLoca = BinaryPrimitives.ReadInt16BigEndian(head[50..]) != 0;
        int count = BinaryPrimitives.ReadUInt16BigEndian(maxp[4..]), metrics = BinaryPrimitives.ReadUInt16BigEndian(hhea[34..]);
        if (metrics == 0 || loca.Length < (count + 1) * (longLoca ? 4 : 2)) return null;

        var order = new List<ushort> { 0 };
        foreach (var g in glyphs.Order())
            if (g < count && map.TryAdd(g, (ushort)order.Count)) order.Add(g);

        var outlines = new MemoryStream();
        var offsets = new List<int> { 0 };
        for (var i = 0; i < order.Count; i++) // grows while composite glyphs name their parts
        {
            var g = order[i];
            long from = longLoca ? BinaryPrimitives.ReadUInt32BigEndian(loca[(4 * g)..]) : 2L * BinaryPrimitives.ReadUInt16BigEndian(loca[(2 * g)..]);
            long to = longLoca ? BinaryPrimitives.ReadUInt32BigEndian(loca[(4 * g + 4)..]) : 2L * BinaryPrimitives.ReadUInt16BigEndian(loca[(2 * g + 2)..]);
            if (to > from && to <= glyf.Length)
            {
                var data = glyf[(int)from..(int)to].ToArray();
                if (data.Length >= 10 && BinaryPrimitives.ReadInt16BigEndian(data) < 0) Renumber(data, order, map, count);
                if (!hinting) data = Unhinted(data);
                outlines.Write(data);
                if ((data.Length & 1) != 0) outlines.WriteByte(0);
            }
            offsets.Add((int)outlines.Length);
        }

        var newLoca = new byte[offsets.Count * 4];
        for (var i = 0; i < offsets.Count; i++) BinaryPrimitives.WriteUInt32BigEndian(newLoca.AsSpan(4 * i), (uint)offsets[i]);
        var newMetrics = new byte[order.Count * 4];
        for (var i = 0; i < order.Count; i++)
        {
            var g = order[i];
            var at = Math.Min(g, metrics - 1) * 4;
            var bearingAt = g < metrics ? at + 2 : metrics * 4 + 2 * (g - metrics);
            if (at + 2 <= hmtx.Length) hmtx.Slice(at, 2).CopyTo(newMetrics.AsSpan(4 * i));
            if (bearingAt + 2 <= hmtx.Length) hmtx.Slice(bearingAt, 2).CopyTo(newMetrics.AsSpan(4 * i + 2));
        }
        var newHead = head.ToArray();
        newHead.AsSpan(8, 4).Clear(); // checkSumAdjustment, set below
        BinaryPrimitives.WriteInt16BigEndian(newHead.AsSpan(50), 1);
        var newHhea = hhea.ToArray();
        BinaryPrimitives.WriteUInt16BigEndian(newHhea.AsSpan(34), (ushort)order.Count);
        var newMaxp = maxp.ToArray();
        BinaryPrimitives.WriteUInt16BigEndian(newMaxp.AsSpan(4), (ushort)order.Count);

        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal)
        {
            ["glyf"] = outlines.ToArray(), ["head"] = newHead, ["hhea"] = newHhea, ["hmtx"] = newMetrics, ["loca"] = newLoca, ["maxp"] = newMaxp,
        };
        // the hinting programs the glyphs call
        foreach (var tag in hinting ? new[] { "cvt ", "fpgm", "prep" } : [])
            if (font.Table(tag) is { IsEmpty: false } t) tables[tag] = t.ToArray();
        return Assemble(tables);
    }

    private static void Renumber(byte[] glyph, List<ushort> order, Dictionary<ushort, ushort> map, int count)
    {
        var at = 10;
        while (at + 4 <= glyph.Length)
        {
            var flags = BinaryPrimitives.ReadUInt16BigEndian(glyph.AsSpan(at));
            var part = BinaryPrimitives.ReadUInt16BigEndian(glyph.AsSpan(at + 2));
            if (part >= count) part = 0;
            if (!map.TryGetValue(part, out var to))
            {
                map[part] = to = (ushort)order.Count;
                order.Add(part);
            }
            BinaryPrimitives.WriteUInt16BigEndian(glyph.AsSpan(at + 2), to);
            at += 4 + ((flags & 1) != 0 ? 4 : 2) + ((flags & 8) != 0 ? 2 : (flags & 0x40) != 0 ? 4 : (flags & 0x80) != 0 ? 8 : 0);
            if ((flags & 0x20) == 0) break;
        }
    }

    /// <summary>A glyph without its hinting instructions.</summary>
    private static byte[] Unhinted(byte[] glyph)
    {
        if (glyph.Length < 12) return glyph;
        int contours = BinaryPrimitives.ReadInt16BigEndian(glyph);
        if (contours >= 0)
        {
            var at = 10 + 2 * contours;
            if (at + 2 > glyph.Length) return glyph;
            int length = BinaryPrimitives.ReadUInt16BigEndian(glyph.AsSpan(at));
            if (length == 0 || at + 2 + length > glyph.Length) return glyph;
            var result = new byte[glyph.Length - length];
            glyph.AsSpan(0, at).CopyTo(result);
            glyph.AsSpan(at + 2 + length).CopyTo(result.AsSpan(at + 2));
            return result;
        }
        for (var at = 10; at + 4 <= glyph.Length;)
        {
            var flags = BinaryPrimitives.ReadUInt16BigEndian(glyph.AsSpan(at));
            BinaryPrimitives.WriteUInt16BigEndian(glyph.AsSpan(at), (ushort)(flags & ~0x100));
            at += 4 + ((flags & 1) != 0 ? 4 : 2) + ((flags & 8) != 0 ? 2 : (flags & 0x40) != 0 ? 4 : (flags & 0x80) != 0 ? 8 : 0);
            if ((flags & 0x20) == 0) return at < glyph.Length ? glyph[..at] : glyph;
        }
        return glyph;
    }

    private static byte[] Assemble(SortedDictionary<string, byte[]> tables)
    {
        var n = tables.Count;
        var power = 1;
        while (power * 2 <= n) power *= 2;
        var length = 12 + 16 * n + tables.Values.Sum(t => (t.Length + 3) & ~3);
        var file = new byte[length];
        var span = file.AsSpan();
        BinaryPrimitives.WriteUInt32BigEndian(span, 0x00010000);
        BinaryPrimitives.WriteUInt16BigEndian(span[4..], (ushort)n);
        BinaryPrimitives.WriteUInt16BigEndian(span[6..], (ushort)(power * 16));
        BinaryPrimitives.WriteUInt16BigEndian(span[8..], (ushort)Math.Log2(power));
        BinaryPrimitives.WriteUInt16BigEndian(span[10..], (ushort)(n * 16 - power * 16));
        int record = 12, at = 12 + 16 * n, headAt = 0;
        foreach (var (tag, data) in tables)
        {
            data.CopyTo(span[at..]);
            for (var i = 0; i < 4; i++) file[record + i] = (byte)tag[i];
            BinaryPrimitives.WriteUInt32BigEndian(span[(record + 4)..], Sum(span.Slice(at, (data.Length + 3) & ~3)));
            BinaryPrimitives.WriteUInt32BigEndian(span[(record + 8)..], (uint)at);
            BinaryPrimitives.WriteUInt32BigEndian(span[(record + 12)..], (uint)data.Length);
            if (tag == "head") headAt = at;
            record += 16;
            at += (data.Length + 3) & ~3;
        }
        BinaryPrimitives.WriteUInt32BigEndian(span[(headAt + 8)..], 0xB1B0AFBA - Sum(span));
        return file;
    }

    private static uint Sum(ReadOnlySpan<byte> data)
    {
        uint sum = 0;
        for (var i = 0; i + 4 <= data.Length; i += 4) sum += BinaryPrimitives.ReadUInt32BigEndian(data[i..]);
        return sum;
    }
}
