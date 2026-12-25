using System.Buffers.Binary;
using System.Text;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>
/// Builds a tiny OpenType font with CFF outlines (Windows ships none): boxes and curves, drawn with global and local
/// subroutines and hint masks, so that the subsetter has all of them to deal with.
/// </summary>
internal static class TestCffFont
{
    /// <summary>The letters the font has, besides space; glyph numbers are 1… in this order, space is last.</summary>
    public const string Letters = "ABCDE";

    /// <param name="outlines">Another 'CFF ' table with the same seven glyphs, instead of the built one.</param>
    public static byte[] Build(string family, ushort fsType = 0, byte[]? outlines = null)
    {
        const int glyphs = 7;
        var cff = outlines ?? Cff(family);
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);

        var os2 = new byte[96];
        U16(os2, 0, 4); U16(os2, 2, 600); U16(os2, 4, 400); U16(os2, 6, 5); U16(os2, 8, fsType);
        U16(os2, 62, 0x40); U16(os2, 64, 0x20); U16(os2, 66, 0x45);
        U16(os2, 68, 800); U16(os2, 70, -200); U16(os2, 72, 0); U16(os2, 74, 800); U16(os2, 76, 200);
        U16(os2, 86, 500); U16(os2, 88, 700);
        tables["OS/2"] = os2;

        var segments = new[] { (Start: 32, End: 32, Glyph: 6), (Start: 65, End: 69, Glyph: 1), (Start: 0xFFFF, End: 0xFFFF, Glyph: 0) };
        var sub = new byte[16 + 8 * segments.Length];
        U16(sub, 0, 4); U16(sub, 2, sub.Length); U16(sub, 6, segments.Length * 2); U16(sub, 8, 4); U16(sub, 10, 1); U16(sub, 12, segments.Length * 2 - 4);
        for (var i = 0; i < segments.Length; i++)
        {
            U16(sub, 14 + 2 * i, segments[i].End);
            U16(sub, 16 + 2 * segments.Length + 2 * i, segments[i].Start);
            U16(sub, 16 + 4 * segments.Length + 2 * i, segments[i].Start == 0xFFFF ? 1 : segments[i].Glyph - segments[i].Start);
        }
        var cmap = new byte[12 + sub.Length];
        U16(cmap, 2, 1); U16(cmap, 4, 3); U16(cmap, 6, 1); U32(cmap, 8, 12);
        sub.CopyTo(cmap, 12);
        tables["cmap"] = cmap;

        var head = new byte[54];
        U32(head, 0, 0x00010000); U32(head, 12, 0x5F0F3CF5); U16(head, 16, 3); U16(head, 18, 1000);
        U16(head, 36, 0); U16(head, 38, -200); U16(head, 40, 700); U16(head, 42, 800); U16(head, 46, 8); U16(head, 48, 2);
        tables["head"] = head;
        var hhea = new byte[36];
        U32(hhea, 0, 0x00010000); U16(hhea, 4, 800); U16(hhea, 6, -200); U16(hhea, 10, 700); U16(hhea, 16, 700); U16(hhea, 18, 1); U16(hhea, 34, glyphs);
        tables["hhea"] = hhea;
        var hmtx = new byte[4 * glyphs];
        for (var i = 0; i < glyphs; i++)
        {
            U16(hmtx, 4 * i, i == 6 ? 300 : 700);
            U16(hmtx, 4 * i + 2, i == 6 ? 0 : 50);
        }
        tables["hmtx"] = hmtx;
        var maxp = new byte[6];
        U32(maxp, 0, 0x00005000); U16(maxp, 4, glyphs);
        tables["maxp"] = maxp;

        (int Id, string Text)[] names = [(1, family), (2, "Regular"), (3, family + " 1"), (4, family), (5, "Version 1"), (6, family.Replace(" ", ""))];
        var strings = names.Select(n => Encoding.BigEndianUnicode.GetBytes(n.Text)).ToList();
        var name = new byte[6 + 12 * names.Length + strings.Sum(s => s.Length)];
        U16(name, 2, names.Length); U16(name, 4, 6 + 12 * names.Length);
        var at = 0;
        for (var i = 0; i < names.Length; i++)
        {
            var r = 6 + 12 * i;
            U16(name, r, 3); U16(name, r + 2, 1); U16(name, r + 4, 0x409); U16(name, r + 6, names[i].Id); U16(name, r + 8, strings[i].Length); U16(name, r + 10, at);
            strings[i].CopyTo(name, 6 + 12 * names.Length + at);
            at += strings[i].Length;
        }
        tables["name"] = name;
        var post = new byte[32];
        U32(post, 0, 0x00030000);
        tables["post"] = post;
        tables["CFF "] = cff;

        var file = new MemoryStream();
        var header = new byte[12 + 16 * tables.Count];
        "OTTO"u8.CopyTo(header);
        U16(header, 4, tables.Count); U16(header, 6, 128); U16(header, 8, 3); U16(header, 10, tables.Count * 16 - 128);
        var offset = header.Length;
        var record = 12;
        foreach (var (tag, data) in tables)
        {
            Encoding.ASCII.GetBytes(tag).CopyTo(header, record);
            var padded = new byte[(data.Length + 3) & ~3];
            data.CopyTo(padded, 0);
            uint sum = 0;
            for (var i = 0; i < padded.Length; i += 4) sum += BinaryPrimitives.ReadUInt32BigEndian(padded.AsSpan(i));
            U32(header, record + 4, sum); U32(header, record + 8, (uint)offset); U32(header, record + 12, (uint)data.Length);
            record += 16;
            offset += padded.Length;
        }
        file.Write(header);
        foreach (var data in tables.Values)
        {
            file.Write(data);
            file.Write(new byte[((data.Length + 3) & ~3) - data.Length]);
        }
        return file.ToArray();
    }

    /// <param name="composed">E is B with C put on it by naming both ('seac': "!" and the quote in the standard encoding are glyphs 2 and 3 here).</param>
    public static byte[] Cff(string family, bool composed = false)
    {
        // Type 2 charstrings. Subroutine numbers are biased by 107.
        byte[] N(params int[] values)
        {
            var bytes = new List<byte>();
            foreach (var v in values) bytes.AddRange([28, (byte)(v >> 8), (byte)v]);
            return [.. bytes];
        }
        byte[] Code(params byte[][] parts) => [.. parts.SelectMany(p => p)];
        const byte vmoveto = 4, hlineto = 6, vlineto = 7, rrcurveto = 8, callsubr = 10, ret = 11, endchar = 14, hstemhm = 18, hintmask = 19, rmoveto = 21, vstemhm = 23, callgsubr = 29;

        // global 0: an upright box; global 1: unused; local 0: a round bulge that calls global 0's neighbour; local 1: unused
        byte[][] global = [Code(N(100), [hlineto], N(600), [vlineto], N(-100), [hlineto, ret]), Code(N(1, 1), [rmoveto, ret]), Code(N(200), [hlineto, ret])];
        byte[][] local = [Code(N(150, 0, 100, 150, 0, 150), [rrcurveto], N(0, 150, -100, 150, -150, 0), [rrcurveto, ret]), Code(N(5, 5), [rmoveto, ret])];
        var box = Code(N(50, 0), [rmoveto], N(-107), [callgsubr]);
        byte[][] chars =
        [
            Code(N(100, 0), [rmoveto], N(400), [hlineto], N(700), [vlineto], N(-400), [hlineto, endchar]),
            Code(box, [endchar]),
            Code(box, N(100, -600), [rmoveto], N(-107), [callsubr, endchar]),
            Code(box, N(250, -600), [rmoveto], N(-105), [callgsubr], N(200), [vlineto], N(-200), [hlineto, endchar]),
            Code(N(0, 700), [hstemhm], N(50, 100), [vstemhm, hintmask, 0xC0], box, N(100, -600), [rmoveto], N(600), [vmoveto], N(-107), [callsubr, endchar]),
            Code(box, N(100, -300), [rmoveto], N(-105), [callgsubr], N(80), [vlineto], N(-200), [hlineto, endchar]),
            Code([endchar]),
        ];

        if (composed) chars[5] = Code(N(60, 40, 33, 34), [endchar]);

        byte[] Index(params byte[][] items)
        {
            var result = new MemoryStream();
            result.WriteByte(0);
            result.WriteByte((byte)items.Length);
            result.WriteByte(2);
            var offset = 1;
            for (var i = 0; i <= items.Length; i++)
            {
                result.WriteByte((byte)(offset >> 8));
                result.WriteByte((byte)offset);
                if (i < items.Length) offset += items[i].Length;
            }
            foreach (var item in items) result.Write(item);
            return result.ToArray();
        }
        byte[] Number(int v)
        {
            var b = new byte[5];
            b[0] = 29;
            BinaryPrimitives.WriteInt32BigEndian(b.AsSpan(1), v);
            return b;
        }

        byte[] header = [1, 0, 4, 2];
        var names = Index(Encoding.ASCII.GetBytes(family.Replace(" ", "")));
        var stringsIndex = Index("A"u8.ToArray());
        var gsubrs = Index(global);
        var charStrings = Index(chars);
        var subrs = Index(local);
        // Private: defaultWidthX 700, nominalWidthX 0, Subrs right behind the dictionary
        var privateDict = Code(Number(700), [20], Number(0), [21], Number(18), [19]);

        byte[] Top(int charStringsAt, int privateAt) =>
            Code(Number(0), Number(-200), Number(700), Number(800), [5], Number(charStringsAt), [17], Number(privateDict.Length), Number(privateAt), [18]);

        var at = header.Length + names.Length + Index(Top(0, 0)).Length + stringsIndex.Length + gsubrs.Length;
        return Code(header, names, Index(Top(at, at + charStrings.Length)), stringsIndex, gsubrs, charStrings, privateDict, subrs);
    }

    private static void U16(byte[] to, int at, int value) => BinaryPrimitives.WriteUInt16BigEndian(to.AsSpan(at), (ushort)value);

    private static void U32(byte[] to, int at, uint value) => BinaryPrimitives.WriteUInt32BigEndian(to.AsSpan(at), value);
}
