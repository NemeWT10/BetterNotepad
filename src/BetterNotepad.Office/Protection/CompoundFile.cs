using System.Buffers.Binary;
using System.Text;

namespace BetterNotepad.Office.Protection;

/// <summary>
/// Reads a compound file (OLE2: the container of old .doc / .xls files and of password protected docx / xlsx). Streams are named
/// by their path ("EncryptionInfo", "\u0006DataSpaces/Version"), letter case is ignored. Made for files from anywhere: every
/// sector number is checked, chains cannot loop and nothing larger than the file itself is ever allocated.
/// </summary>
public sealed class CompoundFile
{
    /// <summary>Larger files are refused.</summary>
    public const long MaxLength = 1L << 30;

    private const uint MaxSector = 0xFFFFFFFA, EndOfChain = 0xFFFFFFFE, NoEntry = 0xFFFFFFFF;
    private const int MiniSize = 64, Cutoff = 4096, MaxEntries = 65536;

    private readonly record struct Entry(string Name, byte Type, uint Left, uint Right, uint Child, uint Start, long Size);

    private readonly ReadOnlyMemory<byte> _data;
    private readonly int _sector;
    private readonly int _sectors;
    private readonly uint[] _fat;
    private readonly uint[] _miniFat;
    private readonly byte[] _mini;
    private readonly Dictionary<string, Entry> _streams = new(StringComparer.OrdinalIgnoreCase);

    private CompoundFile(ReadOnlyMemory<byte> data)
    {
        _data = data;
        var h = data.Span;
        if (!IsCompound(h)) throw Damaged("not a compound file");
        if (data.Length > MaxLength) throw Damaged("too large");
        if (data.Length < 512 || U16(h, 28) != 0xFFFE) throw Damaged("header");
        var shift = U16(h, 30);
        if (shift is not (9 or 12) || U16(h, 32) != 6) throw Damaged("sector size");
        _sector = 1 << shift;
        // the last sector may be cut short by some writers: count it, reading it checks the length
        _sectors = (int)Math.Max(0, (data.Length - _sector + _sector - 1) / _sector);
        _fat = ReadFat(h);
        var directory = ReadChain(U32(h, 48), long.MaxValue);
        var entries = ReadEntries(directory);
        if (entries.Count == 0 || entries[0].Type != 5) throw Damaged("no root");

        var miniFat = U32(h, 60) < MaxSector ? ReadChain(U32(h, 60), long.MaxValue) : [];
        _miniFat = new uint[miniFat.Length / 4];
        for (var i = 0; i < _miniFat.Length; i++) _miniFat[i] = U32(miniFat, i * 4);
        _mini = entries[0].Size > 0 ? ReadChain(entries[0].Start, entries[0].Size) : [];
        Walk(entries);
    }

    public static bool IsCompound(ReadOnlySpan<byte> head) => Package.OfficePackage.IsCompoundFile(head);

    /// <summary>Reads the directory; the bytes are kept and must not change while the object is used.</summary>
    /// <exception cref="InvalidDataException">The file is damaged or not a compound file.</exception>
    public static CompoundFile Open(ReadOnlyMemory<byte> data) => new(data);

    public IEnumerable<string> StreamPaths => _streams.Keys;

    public bool Exists(string path) => _streams.ContainsKey(path);

    public long SizeOf(string path) => _streams.TryGetValue(path, out var e) ? e.Size : 0;

    public byte[] Read(string path)
    {
        if (!_streams.TryGetValue(path, out var e)) throw Damaged($"no stream {path.TrimStart('\u0001', '\u0005', '\u0006')}");
        if (e.Size == 0) return [];
        return e.Size < Cutoff ? ReadMini(e.Start, (int)e.Size) : ReadChain(e.Start, e.Size);
    }

    private uint[] ReadFat(ReadOnlySpan<byte> h)
    {
        var count = U32(h, 44);
        if (count > _sectors) throw Damaged("FAT size");
        var perSector = _sector / 4;
        var fat = new uint[(long)count * perSector];
        var listed = new List<uint>((int)count);
        for (var i = 0; i < 109 && listed.Count < count; i++) listed.Add(U32(h, 76 + i * 4));
        var next = U32(h, 68);
        for (var steps = 0; listed.Count < count; steps++)
        {
            if (next >= MaxSector || steps > _sectors) throw Damaged("DIFAT");
            var s = Sector(next);
            for (var i = 0; i < perSector - 1 && listed.Count < count; i++) listed.Add(U32(s, i * 4));
            next = U32(s, _sector - 4);
        }
        for (var n = 0; n < listed.Count; n++)
        {
            var s = Sector(listed[n]);
            for (var i = 0; i < s.Length / 4; i++) fat[n * perSector + i] = U32(s, i * 4);
        }
        return fat;
    }

    /// <summary>One sector; the last one of the file may be shorter.</summary>
    private ReadOnlySpan<byte> Sector(uint number)
    {
        var at = ((long)number + 1) * _sector;
        if (number >= _sectors || at >= _data.Length) throw Damaged("sector outside the file");
        return _data.Span.Slice((int)at, (int)Math.Min(_sector, _data.Length - at));
    }

    /// <summary>The bytes of a chain of sectors: <paramref name="size"/> of them, or the whole chain when it is long.MaxValue.</summary>
    private byte[] ReadChain(uint start, long size)
    {
        var whole = size == long.MaxValue;
        if (!whole && (size < 0 || size > _data.Length)) throw Damaged("stream size");
        var chain = new List<uint>();
        var limit = whole ? _sectors : (int)((size + _sector - 1) / _sector);
        for (var s = start; s != EndOfChain && chain.Count < limit; s = _fat[s])
        {
            if (s >= _sectors || s >= _fat.Length) throw Damaged("sector chain");
            chain.Add(s);
        }
        if (whole && chain.Count == _sectors && chain.Count > 0 && _fat[chain[^1]] != EndOfChain) throw Damaged("sector chain loops");
        if (whole) size = (long)chain.Count * _sector;
        else if (chain.Count < limit) throw Damaged("stream ends early");
        if (size > (long)_data.Length + _sector) throw Damaged("stream size");
        var result = new byte[size];
        var at = 0;
        foreach (var s in chain)
        {
            var from = Sector(s);
            var n = (int)Math.Min(_sector, size - at);
            if (from.Length < n)
            {
                if (!whole) throw Damaged("file ends early");
                n = from.Length;
            }
            from[..n].CopyTo(result.AsSpan(at));
            at += n;
        }
        return result;
    }

    private byte[] ReadMini(uint start, int size)
    {
        var result = new byte[size];
        var s = start;
        for (var at = 0; at < size; at += MiniSize)
        {
            var from = (long)s * MiniSize;
            var n = Math.Min(MiniSize, size - at);
            if (s >= _miniFat.Length || from + n > _mini.Length) throw Damaged("small stream");
            Array.Copy(_mini, (int)from, result, at, n);
            s = _miniFat[s];
        }
        return result;
    }

    private List<Entry> ReadEntries(byte[] directory)
    {
        var count = directory.Length / 128;
        if (count > MaxEntries) throw Damaged("directory size");
        var list = new List<Entry>(count);
        for (var i = 0; i < count; i++)
        {
            var e = directory.AsSpan(i * 128, 128);
            var length = Math.Clamp(U16(e, 64) - 2, 0, 62) & ~1;
            var size = BinaryPrimitives.ReadInt64LittleEndian(e[120..]);
            if (_sector == 512) size &= 0xFFFFFFFF; // the upper half is not reliable in version 3 files
            list.Add(new Entry(Encoding.Unicode.GetString(e[..length]), e[66], U32(e, 68), U32(e, 72), U32(e, 76), U32(e, 116), size));
        }
        return list;
    }

    private void Walk(List<Entry> entries)
    {
        var seen = new bool[entries.Count];
        var todo = new Stack<(uint Id, string Folder)>();
        todo.Push((entries[0].Child, ""));
        while (todo.Count > 0)
        {
            var (id, folder) = todo.Pop();
            if (id == NoEntry) continue;
            if (id >= entries.Count || seen[id]) throw Damaged("directory tree");
            seen[id] = true;
            var e = entries[(int)id];
            todo.Push((e.Left, folder));
            todo.Push((e.Right, folder));
            var path = folder + e.Name;
            if (path.Length > 1024) throw Damaged("directory tree");
            if (e.Type == 1) todo.Push((e.Child, path + "/"));
            else if (e.Type == 2) _streams.TryAdd(path, e);
        }
    }

    private static ushort U16(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt16LittleEndian(b[at..]);

    private static uint U32(ReadOnlySpan<byte> b, int at) => at + 4 <= b.Length ? BinaryPrimitives.ReadUInt32LittleEndian(b[at..]) : NoEntry;

    private static InvalidDataException Damaged(string what) => new($"The file is damaged ({what}).");
}
