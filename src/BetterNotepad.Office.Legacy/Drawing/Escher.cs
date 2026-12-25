using System.Buffers.Binary;
using System.IO.Compression;

namespace BetterNotepad.Office.Legacy.Drawing;

/// <summary>A record of the drawing format old Word, Excel and PowerPoint files share; it holds others when it is a container.</summary>
internal sealed class EscherRecord
{
    public const int GroupStore = 0xF000, BlipStore = 0xF001, Drawing = 0xF002, Group = 0xF003, Shape = 0xF004, BlipEntry = 0xF007, GroupBox = 0xF009, ShapeInfo = 0xF00A, Options = 0xF00B,
        TextBox = 0xF00D, ChildAnchor = 0xF00F, ClientAnchor = 0xF010, ClientData = 0xF011, MoreOptions = 0xF122;

    private const int MaxDepth = 48;

    public int Type, Instance;

    /// <summary>The content; empty for containers.</summary>
    public ReadOnlyMemory<byte> Data;

    public readonly List<EscherRecord> Children = [];

    public EscherRecord? Child(int type) => Children.Find(c => c.Type == type);

    public int Int(int at) => at + 4 <= Data.Length ? BinaryPrimitives.ReadInt32LittleEndian(Data.Span[at..]) : 0;

    public int Short(int at) => at + 2 <= Data.Length ? BinaryPrimitives.ReadUInt16LittleEndian(Data.Span[at..]) : 0;

    /// <summary>All direct children of a kind.</summary>
    public IEnumerable<EscherRecord> All(int type) => Children.Where(c => c.Type == type);

    /// <summary>Reads the records one after another; what is cut short is left out.</summary>
    /// <param name="any">Also records of other kinds: all of an old presentation is written this way, the texts in its shapes too.</param>
    public static List<EscherRecord> Read(ReadOnlyMemory<byte> data, int depth = 0, bool one = false, bool any = false)
    {
        var list = new List<EscherRecord>();
        while (data.Length >= 8)
        {
            var head = BinaryPrimitives.ReadUInt16LittleEndian(data.Span);
            var type = BinaryPrimitives.ReadUInt16LittleEndian(data.Span[2..]);
            var length = BinaryPrimitives.ReadUInt32LittleEndian(data.Span[4..]);
            if (type < 0xF000 && !any) break;
            var body = data.Slice(8, (int)Math.Min(length, data.Length - 8));
            var r = new EscherRecord { Type = type, Instance = head >> 4 };
            if ((head & 15) == 15 && (any || type != TextBox))
            {
                if (depth < MaxDepth) r.Children.AddRange(Read(body, depth + 1, any: any));
            }
            else r.Data = body;
            list.Add(r);
            if (one) break;
            data = data[(8 + body.Length)..];
        }
        return list;
    }
}

/// <summary>The options of a shape (line, fill, picture, text margins…) by their number.</summary>
internal sealed class EscherOptions
{
    private readonly Dictionary<int, (int Value, ReadOnlyMemory<byte> Data)> _all = [];

    private EscherOptions()
    {
    }

    public EscherOptions(EscherRecord shape)
    {
        foreach (var r in shape.Children.Where(c => c.Type is EscherRecord.Options or EscherRecord.MoreOptions or 0xF121))
        {
            var after = Math.Min(r.Instance * 6, r.Data.Length);
            for (var i = 0; i < r.Instance && (i + 1) * 6 <= r.Data.Length; i++)
            {
                int id = r.Short(i * 6), value = r.Int(i * 6 + 2);
                ReadOnlyMemory<byte> data = default;
                // long values stand behind the list, in the same order
                if ((id & 0x8000) != 0 && value > 0 && after + value <= r.Data.Length)
                {
                    // lists of points and the like: some writers do not count the six bytes in front of the items
                    if ((id & 0x3FFF) is 0x145 or 0x146 or 0x151 or 0x152 or 0x155 or 0x156 or 0x197 or 0x383 or 0x3A0 && value % 2 == 0 && after + value + 6 <= r.Data.Length
                        && r.Short(after) * (r.Short(after + 4) == 0xFFF0 ? 4 : r.Short(after + 4)) == value) value += 6;
                    data = r.Data.Slice(after, value);
                    after += value;
                }
                id &= 0x3FFF;
                // sets of switches may be spread over several lists: each says in its upper half which ones it knows
                if ((id & 0x3F) == 0x3F && _all.TryGetValue(id, out var before))
                    value = Switches(before.Value, value);
                _all[id] = (value, data);
            }
        }
    }

    public bool Has(int id) => _all.ContainsKey(id);

    public int Get(int id, int otherwise = 0) => _all.TryGetValue(id, out var v) ? v.Value : otherwise;

    public ReadOnlyMemory<byte> Data(int id) => _all.TryGetValue(id, out var v) ? v.Data : default;

    /// <summary>One switch of a set: the lower half has the values, the upper half says which of them count.</summary>
    public bool Flag(int set, int bit, bool otherwise)
    {
        var v = Get(set);
        return (v & bit << 16) != 0 ? (v & bit) != 0 : otherwise;
    }

    /// <summary>These options, and behind them others that count where these say nothing.</summary>
    public EscherOptions Over(EscherOptions? under)
    {
        if (under is null) return this;
        var both = new EscherOptions();
        foreach (var (id, v) in under._all) both._all[id] = v;
        foreach (var (id, v) in _all) both._all[id] = (id & 0x3F) == 0x3F && under._all.TryGetValue(id, out var u) ? (Switches(u.Value, v.Value), v.Data) : v;
        return both;
    }

    private static int Switches(int under, int over)
    {
        var known = over >> 16 & 0xFFFF;
        return (under & ~(known << 16 | known)) | over;
    }

    public string Text(int id) => System.Text.Encoding.Unicode.GetString(Data(id).Span).TrimEnd('\0');
}

/// <summary>A picture stored in an old file, as a file of its own.</summary>
internal sealed record EscherPicture(byte[] Data, string Extension, string ContentType)
{
    private const int MaxUnpacked = 256 << 20;

    /// <summary>All pictures of a drawing group, null where one cannot be read. Shapes name them by number, from 1.</summary>
    /// <param name="elsewhere">The stream Word keeps the pictures in; the list then only says where.</param>
    public static List<EscherPicture?> Store(EscherRecord? drawingGroup, ReadOnlyMemory<byte> elsewhere = default) =>
        drawingGroup?.Child(EscherRecord.BlipStore) is not { } store ? [] : [.. store.Children.Select(e => Entry(e, elsewhere))];

    /// <summary>A picture, or the entry that describes one and has it inside or somewhere else.</summary>
    public static EscherPicture? Entry(EscherRecord e, ReadOnlyMemory<byte> elsewhere = default)
    {
        if (e.Type != EscherRecord.BlipEntry) return Read(e);
        if (e.Data.Length < 36) return null;
        var inside = 36 + e.Data.Span[33];
        if (e.Data.Length > inside + 8) return Read(e.Data[inside..]);
        var at = e.Int(28);
        return at >= 0 && at < elsewhere.Length ? Read(elsewhere[at..]) : null;
    }

    private static EscherPicture? Read(ReadOnlyMemory<byte> data) => EscherRecord.Read(data, one: true).FirstOrDefault() is { } r ? Read(r) : null;

    public static EscherPicture? Read(EscherRecord r)
    {
        try
        {
            // a second identifier follows the first in some variants, marked by the lowest bit
            var skip = 16 + ((r.Instance & 1) != 0 ? 16 : 0);
            if (r.Data.Length < skip + 1) return null;
            var body = r.Data[skip..];
            switch (r.Type)
            {
                case 0xF01A or 0xF01B when body.Length > 34:
                    var packed = body.Span[32] == 0;
                    var content = packed ? Unpack(body[34..]) : body[34..].ToArray();
                    return r.Type == 0xF01A ? new(content, ".emf", "image/x-emf") : new(Placeable(content, body.Span), ".wmf", "image/x-wmf");
                case 0xF01D or 0xF02A: return new(body[1..].ToArray(), ".jpeg", "image/jpeg");
                case 0xF01E: return new(body[1..].ToArray(), ".png", "image/png");
                case 0xF01F when body.Length > 41: return new(Bitmap(body.Span[1..]), ".bmp", "image/bmp");
                case 0xF029: return new(body[1..].ToArray(), ".tiff", "image/tiff");
                default: return null;
            }
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>A metafile of the oldest kind of picture, with nothing around it but its size in twentieths of a point.</summary>
    public static EscherPicture Metafile(byte[] wmf, int width, int height)
    {
        var info = new byte[34];
        BinaryPrimitives.WriteInt32LittleEndian(info.AsSpan(12), width);
        BinaryPrimitives.WriteInt32LittleEndian(info.AsSpan(16), height);
        BinaryPrimitives.WriteInt32LittleEndian(info.AsSpan(20), width * 635);
        return new(Placeable(wmf, info), ".wmf", "image/x-wmf");
    }

    /// <summary>A bitmap without the header its files have; null when it is damaged.</summary>
    public static EscherPicture? Dib(byte[] dib)
    {
        try
        {
            return new(Bitmap(dib), ".bmp", "image/bmp");
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    private static byte[] Unpack(ReadOnlyMemory<byte> data)
    {
        using var from = new ZLibStream(new MemoryStream(data.ToArray()), CompressionMode.Decompress);
        var to = new MemoryStream();
        var buffer = new byte[81920];
        int n;
        while ((n = from.Read(buffer)) > 0)
        {
            if (to.Length + n > MaxUnpacked) throw new InvalidDataException("A picture is too large.");
            to.Write(buffer, 0, n);
        }
        return to.ToArray();
    }

    /// <summary>A Windows metafile says nothing about its size: a small header in front of it does.</summary>
    private static byte[] Placeable(byte[] wmf, ReadOnlySpan<byte> info)
    {
        if (wmf.Length > 4 && BinaryPrimitives.ReadUInt32LittleEndian(wmf) == 0x9AC6CDD7) return wmf;
        int left = BinaryPrimitives.ReadInt32LittleEndian(info[4..]), top = BinaryPrimitives.ReadInt32LittleEndian(info[8..]),
            right = BinaryPrimitives.ReadInt32LittleEndian(info[12..]), bottom = BinaryPrimitives.ReadInt32LittleEndian(info[16..]);
        var width = BinaryPrimitives.ReadInt32LittleEndian(info[20..]) / 914400.0; // inches
        var units = width > 0 && right > left ? Math.Clamp((right - (double)left) / width, 1, 65535) : 1440;
        var head = new byte[22];
        BinaryPrimitives.WriteUInt32LittleEndian(head, 0x9AC6CDD7);
        BinaryPrimitives.WriteInt16LittleEndian(head.AsSpan(6), (short)left);
        BinaryPrimitives.WriteInt16LittleEndian(head.AsSpan(8), (short)top);
        BinaryPrimitives.WriteInt16LittleEndian(head.AsSpan(10), (short)right);
        BinaryPrimitives.WriteInt16LittleEndian(head.AsSpan(12), (short)bottom);
        BinaryPrimitives.WriteUInt16LittleEndian(head.AsSpan(14), (ushort)units);
        ushort sum = 0;
        for (var i = 0; i < 20; i += 2) sum ^= BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(i));
        BinaryPrimitives.WriteUInt16LittleEndian(head.AsSpan(20), sum);
        return [.. head, .. wmf];
    }

    /// <summary>A bitmap is stored without the header its files have.</summary>
    private static byte[] Bitmap(ReadOnlySpan<byte> dib)
    {
        var head = BinaryPrimitives.ReadInt32LittleEndian(dib);
        if (head is < 12 or > 200 || dib.Length < Math.Max(40, head)) throw new InvalidDataException("A picture is damaged.");
        int bits = head == 12 ? BinaryPrimitives.ReadUInt16LittleEndian(dib[10..]) : BinaryPrimitives.ReadUInt16LittleEndian(dib[14..]);
        var used = head == 12 ? 0 : BinaryPrimitives.ReadInt32LittleEndian(dib[32..]);
        var masks = head == 40 && BinaryPrimitives.ReadInt32LittleEndian(dib[16..]) == 3 ? 12 : 0;
        long colors = (used is > 0 and <= 256 ? used : bits <= 8 ? 1 << bits : 0) * (head == 12 ? 3L : 4L);
        var file = new byte[14 + dib.Length];
        (file[0], file[1]) = ((byte)'B', (byte)'M');
        BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(2), file.Length);
        BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(10), (int)(14 + head + masks + colors));
        dib.CopyTo(file.AsSpan(14));
        return file;
    }
}
