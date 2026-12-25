using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>
/// A small PowerPoint 97 presentation built byte by byte: a master, a slide with its text in the outline, one with shapes, a picture, a
/// table and a link, and a hidden one. It is saved twice, so the first version of the second slide is still in the file.
/// </summary>
internal static class MicroPpt
{
    private const int Master = unchecked((int)0x80000000), TitleMaster = Master + 1;

    /// <param name="titles">The first slide belongs to a master for title slides.</param>
    public static byte[] Build(OldProtection? protection = null, Action<CompoundWriter>? more = null, bool titles = false)
    {
        var objects = new List<(int Id, byte[] Data)>
        {
            (1, Document(protection is null, titles)), (2, MainMaster()), (3, Slide(TitleSlide(), 7, master: titles ? TitleMaster : Master)), (4, Slide(Shape(1, 0x21, [], Box(0, 0, 100, 100), Text(4, "old version")), 7)), (5, Slide(Third(), 7, [.. Record(0, 0, 1017, [.. Ints(5000), .. Ints(0), 2, 13, 5, 4, 1, 0, 0, 0])])),
        };
        var stream = new MemoryStream();
        var places = new Dictionary<int, int>();
        void Put(int id, byte[] data)
        {
            places[id] = (int)stream.Length;
            // every object is encrypted with a key of its own number
            stream.Write(protection is null ? data : protection.Piece(id, data));
        }
        foreach (var (id, data) in objects) Put(id, data);
        if (titles) Put(8, Slide([.. Shape(4097, 1, Placeholder(3, 0), Box(432, 1342, 5328, 2268), Text(6, "Click")), .. Shape(4098, 1, Placeholder(4, 1), Box(864, 2448, 4896, 3552), Text(5, "Click")), .. Shape(4099, 3, [], Box(2600, 300, 3100, 800), [], (0x181, 0x08000005), (0x1BF, 0x100010))], 6));
        if (protection is not null)
        {
            places[6] = (int)stream.Length;
            stream.Write(Record(15, 0, 12052, protection.Header));
        }
        int Edit(int last, params int[] ids)
        {
            var directory = (int)stream.Length;
            stream.Write(Record(0, 0, 6002, [.. ids.SelectMany(i => Ints(i | 1 << 20, places[i]))]));
            var edit = (int)stream.Length;
            stream.Write(Record(0, 0, 4085, [.. Ints(256, 0x03000000, last, directory, 1, 7), 1, 0, 0, 0, .. protection is null ? [] : Ints(6)]));
            return edit;
        }
        var first = Edit(0, [.. places.Keys]);
        Put(4, Slide(Second(), 7));
        var second = Edit(first, 4);

        var w = new CompoundWriter();
        w.Add("PowerPoint Document", stream.ToArray());
        w.Add("Current User", Record(0, 0, 4086, [.. Ints(20, protection is null ? unchecked((int)0xE391C05F) : unchecked((int)0xF3D1C4DF), second), 0, 0, 0xF4, 3, 3, 0, 0, 0, .. Ints(8)]));
        var pixel = Pixel();
        w.Add("Pictures", protection is null ? pixel : protection.Pieces(0, pixel, 8, 16, 1, pixel.Length - 25));
        more?.Invoke(w);
        return w.ToArray();
    }

    private static byte[] Document(bool links, bool titles)
    {
        byte[] font = [.. Encoding.Unicode.GetBytes("Verdana").Concat(new byte[64]).Take(64), 0, 0, 4, 34];
        byte[] outline = [.. Persist(3, 256), .. Record(0, 0, 3999, Ints(0)), .. Record(0, 0, 4000, Encoding.Unicode.GetBytes("Zażółć gęślą jaźń")), .. Record(0, 1, 3999, Ints(1)), .. Record(0, 0, 4008, Encoding.Latin1.GetBytes("First\rSecond level\rThird")),
            .. Record(0, 0, 4001, [.. Ints(6), 0, 0, .. Ints(0), .. Ints(13), 1, 0, .. Ints(0x800), 1, 0, .. Ints(6), 0, 0, .. Ints(0), .. Ints(6, 0), .. Ints(6, 0x20001), 1, 0, 40, 0, .. Ints(13, 0)]), .. Persist(4, 257), .. Persist(5, 258)];
        return Record(15, 0, 1000,
        [
            .. Record(1, 0, 1001, [.. Ints(5760, 4320, 4320, 5760, 1, 1, 0, 0), 3, 0, 0, 0, 0, 0, 0, 1]),
            .. links ? Record(15, 0, 1033, [.. Record(0, 0, 1034, Ints(1)), .. Record(15, 0, 4055, [.. Record(0, 0, 4051, Ints(1)), .. Record(0, 0, 4026, Encoding.Unicode.GetBytes("Example")), .. Record(0, 1, 4026, Encoding.Unicode.GetBytes("https://example.com/a b"))])]) : [],
            .. Record(15, 0, 1010, [.. Record(15, 0, 2005, Record(0, 0, 4023, font)), .. MasterStyle(4, 18)]),
            .. Record(15, 0, 1035, Record(15, 0, 0xF000, Record(15, 1, 0xF001, Record(2, 6, 0xF007, [6, 6, .. new byte[18], .. Ints(Pixel().Length, 1, 0), 0, 0, 0, 0])))),
            .. Record(15, 1, 4080, [.. Persist(2, Master), .. titles ? Persist(8, TitleMaster) : []]),
            .. Record(15, 3, 4057, [.. Record(0, 0, 4058, [0, 0, 0x29, 0]), .. Record(0, 0, 4026, Encoding.Unicode.GetBytes("1 May")), .. Record(0, 2, 4026, Encoding.Unicode.GetBytes("The footer"))]),
            .. Record(15, 0, 4080, outline),
            .. Record(0, 0, 1002, []),
        ]);
    }

    private static byte[] Persist(int persist, int id) => Record(0, 0, 1011, Ints(persist, 4, 0, id, 0));

    /// <summary>One level with everything said; the others are like it.</summary>
    private static byte[] MasterStyle(int type, int size) =>
        Record(0, type, 4003, [1, 0, .. Ints(0x3FFDFF), .. Shorts(type == 1 ? 1 : 0, '•', 0, 100), .. Ints(0), .. Shorts(0, 100, 20, 0, type == 1 ? 216 : 0, 0, 576, 0, 0, 7, 0), .. Ints(0x2F0001), .. Shorts(0, 0, 0xFFFF, size), .. Ints(0x01000000), 0, 0]);

    private static byte[] MainMaster() => Record(15, 0, 1016,
    [
        .. Record(2, 0, 1007, [.. Ints(1), 1, 2, 7, 9, 8, 0, 0, 0, .. Ints(0, 0), 7, 0, 0, 0]),
        .. MasterStyle(0, 44), .. MasterStyle(1, 32), .. MasterStyle(2, 12), .. MasterStyle(4, 18),
        .. Record(15, 0, 1036, Drawing(
        [
            .. Shape(1025, 1, Placeholder(1, 0), Box(288, 173, 5472, 893), Text(0, "Click")), .. Shape(1026, 1, Placeholder(2, 1), Box(288, 1008, 5472, 3859), Text(1, "Click")),
            .. Shape(1027, 1, Placeholder(7, 2), Box(288, 3934, 1632, 4234), Text(4, "*", [.. Record(0, 0, 4088, Ints(0))])), .. Shape(1028, 1, Placeholder(9, 3), Box(1968, 3934, 3792, 4234), Text(4, "*", [.. Record(0, 0, 4090, Ints(0))])),
            .. Shape(1029, 1, Placeholder(8, 4), Box(4128, 3934, 5472, 4234), Text(4, "*", [.. Record(0, 0, 4056, Ints(0))])), .. Shape(1030, 1, [], Box(0, 0, 5760, 72), [], (0x181, 0x08000004), (0x1BF, 0x100010)),
        ], (0x181, 0x08000000))),
        .. Scheme(1),
    ]);

    private static byte[] Scheme(int instance) => Record(0, instance, 2032, [0xFF, 0xFF, 0xFF, 0, 0x11, 0x22, 0x33, 0, 0x80, 0x80, 0x80, 0, 0, 0, 0x66, 0, 0x12, 0x34, 0x56, 0, 0x99, 0, 0, 0, 0, 0, 0xFF, 0, 0x80, 0, 0x80, 0]);

    private static byte[] Slide(byte[] shapes, int flags, byte[]? more = null, int master = Master) => Record(15, 0, 1006,
        [.. Record(2, 0, 1007, [.. Ints(1), 13, 14, 0, 0, 0, 0, 0, 0, .. Ints(master, 0), (byte)flags, 0, 0, 0]), .. more ?? [], .. Record(15, 0, 1036, Drawing(shapes)), .. Scheme(1)]);

    private static byte[] TitleSlide() =>
        [.. Shape(2050, 1, Placeholder(13, 0), Box(288, 173, 5472, 893), Record(0, 0, 3998, Ints(0))), .. Shape(2051, 1, Placeholder(14, 1), Box(288, 1008, 5472, 3859), Record(0, 0, 3998, Ints(1)))];

    private static byte[] Second()
    {
        // a link over the first word
        byte[] link = [.. Record(15, 0, 4082, Record(0, 0, 4083, [.. Ints(0, 1), 4, 0, 0, 0, 8, 0, 0, 0])), .. Record(0, 0, 4063, Ints(0, 4))];
        byte[] cells = [.. Record(15, 0, 0xF004, [.. Record(1, 0, 0xF009, Ints(0, 0, 200, 100)), .. Record(2, 0, 0xF00A, Ints(3000, 0x201)), .. Record(3, 1, 0xF122, [0x9F, 3, .. Ints(1)]), .. Record(0, 0, 0xF010, Shorts(1000, 100, 1100, 1200))])];
        for (var i = 0; i < 4; i++) cells = [.. cells, .. Shape(3001 + i, 1, [], Record(0, 0, 0xF00F, Ints(i % 2 * 100, i / 2 * 50, i % 2 * 100 + 100, i / 2 * 50 + 50)), Text(4, "Cell " + i))];
        cells = [.. cells, .. Shape(3010, 20, [], Record(0, 0, 0xF00F, Ints(0, 50, 200, 50)), [], (0x1C0, 0xFF), (0x1CB, 25400), (0x1FF, 0x80008))];
        return
        [
            .. Shape(2060, 2, [], Box(100, 200, 1000, 800), Text(4, "Link here", link), (4, 30 << 16), (0x147, 5400), (0x181, 0x08000005), (0x1BF, 0x100010)),
            .. Shape(2061, 75, [], Box(1200, 200, 1800, 800), [], (0x104, 1), (0x102, 16384)),
            .. Record(15, 0, 0xF003, cells),
        ];
    }

    /// <summary>What only files from before 2002 have: letters bent into a form, an effect for each shape, paths with arcs and formulas.</summary>
    private static byte[] Third()
    {
        byte[] letters = Encoding.Unicode.GetBytes("Bent\0"), points = [.. Shorts(4, 4, 8), .. Ints(0, 0, unchecked((int)0x80000000), 50, 100, 100, 50 << 16, 90 << 16)], joins = [.. Shorts(3, 3, 2), .. Shorts(0x4000, 1, 0x8000)],
            formulas = [.. Shorts(1, 1, 8), .. Shorts(0x2001, 0x142, 1, 2)];
        byte[] options = [.. Shorts(0x80C0), .. Ints(letters.Length), .. Shorts(0xC3), .. Ints(48 << 16), .. Shorts(0x181), .. Ints(0xFF), .. Shorts(0x1BF), .. Ints(0x100010), .. letters];
        byte[] path = [.. Shorts(0x142), .. Ints(100), .. Shorts(0x143), .. Ints(100), .. Shorts(0x8145), .. Ints(points.Length), .. Shorts(0x8146), .. Ints(joins.Length), .. Shorts(0x8156), .. Ints(formulas.Length), .. points, .. joins, .. formulas];
        byte[] effect = Record(15, 0, 4116, Record(1, 0, 4081, [.. Ints(0, 4, 0, 1500), 1, 0, 1, 0, 2, 12, 0, 0, 0, 0, 0, 0]));
        return
        [
            .. Record(15, 0, 0xF004, [.. Record(2, 144, 0xF00A, Ints(2070, 0xA00)), .. Record(3, 4, 0xF00B, options), .. Box(100, 100, 1000, 500)]),
            .. Record(15, 0, 0xF004, [.. Record(2, 0, 0xF00A, Ints(2071, 0xA00)), .. Record(3, 5, 0xF00B, path), .. Box(100, 600, 1000, 1500)]),
            .. Shape(2072, 8, effect, Box(1200, 600, 2000, 1500), Text(4, "One\rTwo")),
        ];
    }

    private static byte[] Drawing(byte[] shapes, params (int Id, int Value)[] background) => Record(15, 0, 0xF002,
    [
        .. Record(0, 1, 0xF008, Ints(1, 2)),
        .. Record(15, 0, 0xF003, [.. Record(15, 0, 0xF004, [.. Record(1, 0, 0xF009, Ints(0, 0, 0, 0)), .. Record(2, 0, 0xF00A, Ints(2048, 5))]), .. shapes]),
        .. background.Length == 0 ? [] : Record(15, 0, 0xF004, [.. Record(2, 1, 0xF00A, Ints(2049, 0xC00)), .. Options(background)]),
    ]);

    private static byte[] Shape(int number, int type, byte[] data, byte[] anchor, byte[] text, params (int Id, int Value)[] options) => Record(15, 0, 0xF004,
        [.. Record(2, type, 0xF00A, Ints(number, 0xA00)), .. Options(options), .. anchor, .. data.Length == 0 ? [] : Record(15, 0, 0xF011, data), .. text.Length == 0 ? [] : Record(15, 0, 0xF00D, text)]);

    internal static byte[] Options((int Id, int Value)[] options) => options.Length == 0 ? [] : Record(3, options.Length, 0xF00B, [.. options.SelectMany(static o => (byte[])[.. Shorts(o.Id), .. Ints(o.Value)])]);

    private static byte[] Placeholder(int kind, int position) => Record(0, 0, 3011, [.. Ints(position), (byte)kind, 0, 0, 0]);

    private static byte[] Box(int left, int top, int right, int bottom) => Record(0, 0, 0xF010, Shorts(top, left, right, bottom));

    private static byte[] Text(int type, string text, byte[]? more = null) => [.. Record(0, 0, 3999, Ints(type)), .. Record(0, 0, 4000, Encoding.Unicode.GetBytes(text)), .. more ?? []];

    /// <summary>The picture stream: one PNG of a single point.</summary>
    private static byte[] Pixel() => Record(0, 0x6E0, 0xF01E, [.. new byte[16], 0xFF, .. Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")]);

    internal static byte[] Record(int version, int instance, int type, byte[] body)
    {
        var r = new byte[8 + body.Length];
        BinaryPrimitives.WriteUInt16LittleEndian(r, (ushort)(version | instance << 4));
        BinaryPrimitives.WriteUInt16LittleEndian(r.AsSpan(2), (ushort)type);
        BinaryPrimitives.WriteInt32LittleEndian(r.AsSpan(4), body.Length);
        body.CopyTo(r, 8);
        return r;
    }

    private static byte[] Shorts(params int[] values) => values.SelectMany(static v => BitConverter.GetBytes((ushort)v)).ToArray();

    internal static byte[] Ints(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();
}
