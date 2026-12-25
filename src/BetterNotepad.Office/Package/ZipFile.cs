using System.Buffers;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace BetterNotepad.Office.Package;

/// <summary>One entry of the zip directory. The data stays compressed until somebody reads it.</summary>
internal sealed class ZipItem
{
    public required string Name { get; init; }
    public required ushort Method { get; init; }
    public required ushort Flags { get; init; }
    public required uint DosTime { get; init; }
    public required uint Crc { get; init; }
    public required long Packed { get; init; }
    public required long Size { get; init; }
    public required long HeaderOffset { get; init; }
}

/// <summary>Random access to the bytes of a zip: a file held open (shared, so other programs can replace it) or memory.</summary>
internal sealed class ZipSource : IDisposable
{
    /// <summary>Files up to this size are read at once and not held open.</summary>
    public const long InMemoryLimit = 16L << 20;

    private readonly byte[]? _bytes;
    private readonly SafeFileHandle? _file;

    public ZipSource(byte[] bytes)
    {
        _bytes = bytes;
        Length = bytes.Length;
    }

    public ZipSource(string path)
    {
        var h = File.OpenHandle(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, FileOptions.RandomAccess);
        try
        {
            Length = RandomAccess.GetLength(h);
            if (Length <= InMemoryLimit)
            {
                _bytes = new byte[Length];
                ReadFile(h, _bytes, 0);
                h.Dispose();
            }
            else
            {
                _file = h;
            }
        }
        catch
        {
            h.Dispose();
            throw;
        }
    }

    public long Length { get; }

    public void Read(Span<byte> into, long offset)
    {
        if (offset < 0 || offset + into.Length > Length) throw new InvalidDataException("The file is damaged (it ends too early).");
        if (_bytes is not null) _bytes.AsSpan((int)offset, into.Length).CopyTo(into);
        else ReadFile(_file!, into, offset);
    }

    public Stream Slice(long offset, long length) =>
        offset < 0 || length < 0 || offset + length > Length ? throw new InvalidDataException("The file is damaged (an entry ends outside of it).")
        : _bytes is not null ? new MemoryStream(_bytes, (int)offset, (int)length, writable: false)
        : new BufferedStream(new SliceStream(this, offset, length), 64 << 10);

    public void Dispose() => _file?.Dispose();

    private static void ReadFile(SafeFileHandle h, Span<byte> into, long offset)
    {
        while (into.Length > 0)
        {
            var n = RandomAccess.Read(h, into, offset);
            if (n <= 0) throw new EndOfStreamException("The file is damaged (it ends too early).");
            into = into[n..];
            offset += n;
        }
    }

    private sealed class SliceStream(ZipSource source, long start, long length) : Stream
    {
        private long _pos;

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => length;
        public override long Position { get => _pos; set => _pos = value; }

        public override int Read(Span<byte> buffer)
        {
            var n = (int)Math.Min(buffer.Length, length - _pos);
            if (n <= 0) return 0;
            source.Read(buffer[..n], start + _pos);
            _pos += n;
            return n;
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override long Seek(long offset, SeekOrigin origin) => _pos = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _pos + offset,
            _ => length + offset,
        };

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}

/// <summary>
/// Reads the directory of a zip and hands out entries; <see cref="ZipOutput"/> can copy an entry as it is (still compressed),
/// so saving a document rewrites only the parts that changed.
/// </summary>
internal sealed class ZipInput : IDisposable
{
    private const uint EndSignature = 0x06054b50, DirectorySignature = 0x02014b50, LocalSignature = 0x04034b50;
    private const uint End64Locator = 0x07064b50, End64Signature = 0x06064b50;

    /// <summary>No sane document part unpacks to more than this (a zip bomb guard).</summary>
    private const long MaxPart = 2000L << 20;

    private readonly ZipSource _source;

    public ZipInput(ZipSource source)
    {
        _source = source;
        Items = ReadDirectory();
    }

    public IReadOnlyList<ZipItem> Items { get; }

    public Stream Open(ZipItem item)
    {
        if (item.Size > MaxPart) throw new InvalidDataException($"The part {item.Name} is too large.");
        var raw = _source.Slice(DataOffset(item), item.Packed);
        return item.Method switch
        {
            0 => raw,
            8 => new DeflateStream(raw, CompressionMode.Decompress),
            _ => throw new InvalidDataException($"The part {item.Name} uses an unsupported compression ({item.Method})."),
        };
    }

    public byte[] ReadAll(ZipItem item)
    {
        using var s = Open(item);
        if (item.Size > int.MaxValue - 64) throw new InvalidDataException($"The part {item.Name} is too large.");
        var data = new byte[item.Size];
        var at = s.ReadAtLeast(data, data.Length, throwOnEndOfStream: false);
        if (at != data.Length || s.ReadByte() >= 0) throw new InvalidDataException($"The part {item.Name} is damaged.");
        return data;
    }

    public void CopyRaw(ZipItem item, Stream to)
    {
        using var raw = _source.Slice(DataOffset(item), item.Packed);
        raw.CopyTo(to);
    }

    public void Dispose() => _source.Dispose();

    private long DataOffset(ZipItem item)
    {
        Span<byte> h = stackalloc byte[30];
        _source.Read(h, item.HeaderOffset);
        if (BinaryPrimitives.ReadUInt32LittleEndian(h) != LocalSignature) throw new InvalidDataException($"The part {item.Name} is damaged.");
        return item.HeaderOffset + 30 + BinaryPrimitives.ReadUInt16LittleEndian(h[26..]) + BinaryPrimitives.ReadUInt16LittleEndian(h[28..]);
    }

    private List<ZipItem> ReadDirectory()
    {
        // the end record is in the last 64 KB (its comment is at most that long)
        var tail = (int)Math.Min(_source.Length, 22 + 65535);
        if (tail < 22) throw new InvalidDataException("This is not an Office document (no zip directory).");
        var buf = new byte[tail];
        _source.Read(buf, _source.Length - tail);
        var end = -1;
        for (var i = tail - 22; i >= 0; i--)
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(buf.AsSpan(i)) != EndSignature) continue;
            end = i;
            break;
        }
        if (end < 0) throw new InvalidDataException("This is not an Office document (no zip directory).");
        long count = BinaryPrimitives.ReadUInt16LittleEndian(buf.AsSpan(end + 10));
        long size = BinaryPrimitives.ReadUInt32LittleEndian(buf.AsSpan(end + 12));
        long offset = BinaryPrimitives.ReadUInt32LittleEndian(buf.AsSpan(end + 16));
        if (count == 0xFFFF || size == 0xFFFFFFFF || offset == 0xFFFFFFFF)
        {
            Span<byte> loc = stackalloc byte[20];
            var at = _source.Length - tail + end - 20;
            if (at >= 0)
            {
                _source.Read(loc, at);
                if (BinaryPrimitives.ReadUInt32LittleEndian(loc) == End64Locator)
                {
                    Span<byte> e64 = stackalloc byte[56];
                    _source.Read(e64, BinaryPrimitives.ReadInt64LittleEndian(loc[8..]));
                    if (BinaryPrimitives.ReadUInt32LittleEndian(e64) != End64Signature) throw new InvalidDataException("The file is damaged (zip64 directory).");
                    count = BinaryPrimitives.ReadInt64LittleEndian(e64[32..]);
                    size = BinaryPrimitives.ReadInt64LittleEndian(e64[40..]);
                    offset = BinaryPrimitives.ReadInt64LittleEndian(e64[48..]);
                }
            }
        }
        if (size < 0 || size > 256 << 20) throw new InvalidDataException("The file is damaged (zip directory).");
        var dir = new byte[size];
        _source.Read(dir, offset);
        var items = new List<ZipItem>((int)Math.Min(count, 65536));
        var p = 0;
        while (p + 46 <= dir.Length && BinaryPrimitives.ReadUInt32LittleEndian(dir.AsSpan(p)) == DirectorySignature)
        {
            var h = dir.AsSpan(p);
            int nameLen = BinaryPrimitives.ReadUInt16LittleEndian(h[28..]), extraLen = BinaryPrimitives.ReadUInt16LittleEndian(h[30..]), commentLen = BinaryPrimitives.ReadUInt16LittleEndian(h[32..]);
            var flags = BinaryPrimitives.ReadUInt16LittleEndian(h[8..]);
            long packed = BinaryPrimitives.ReadUInt32LittleEndian(h[20..]), full = BinaryPrimitives.ReadUInt32LittleEndian(h[24..]), local = BinaryPrimitives.ReadUInt32LittleEndian(h[42..]);
            var name = ((flags & 0x800) != 0 ? Encoding.UTF8 : Encoding.Latin1).GetString(h.Slice(46, nameLen)).Replace('\\', '/').TrimStart('/');
            var extra = h.Slice(46 + nameLen, extraLen);
            while (extra.Length >= 4)
            {
                int id = BinaryPrimitives.ReadUInt16LittleEndian(extra), len = BinaryPrimitives.ReadUInt16LittleEndian(extra[2..]);
                if (4 + len > extra.Length) break;
                if (id == 1)
                {
                    var x = extra.Slice(4, len);
                    if (full == 0xFFFFFFFF && x.Length >= 8) { full = BinaryPrimitives.ReadInt64LittleEndian(x); x = x[8..]; }
                    if (packed == 0xFFFFFFFF && x.Length >= 8) { packed = BinaryPrimitives.ReadInt64LittleEndian(x); x = x[8..]; }
                    if (local == 0xFFFFFFFF && x.Length >= 8) local = BinaryPrimitives.ReadInt64LittleEndian(x);
                }
                extra = extra[(4 + len)..];
            }
            if ((flags & 1) != 0) throw new InvalidDataException("The zip file is encrypted.");
            if (!name.EndsWith('/'))
                items.Add(new ZipItem
                {
                    Name = name, Flags = flags, Method = BinaryPrimitives.ReadUInt16LittleEndian(h[10..]), DosTime = BinaryPrimitives.ReadUInt32LittleEndian(h[12..]),
                    Crc = BinaryPrimitives.ReadUInt32LittleEndian(h[16..]), Packed = packed, Size = full, HeaderOffset = local,
                });
            p += 46 + nameLen + extraLen + commentLen;
        }
        if (items.Count == 0) throw new InvalidDataException("The file is damaged (empty zip directory).");
        return items;
    }
}

/// <summary>A part as it stands in a zip: compressed, with its check sum.</summary>
internal sealed record PackedData(byte[] Body, uint Crc, int Size)
{
    public Stream Open() => new DeflateStream(new MemoryStream(Body, writable: false), CompressionMode.Decompress);

    public byte[] Unpack()
    {
        var data = new byte[Size];
        using var s = Open();
        s.ReadExactly(data);
        return data;
    }
}

/// <summary>Writes a zip: new parts are compressed, untouched ones copied as they are.</summary>
internal sealed class ZipOutput(Stream to)
{
    private readonly record struct Written(byte[] Name, ushort Method, uint DosTime, uint Crc, long Packed, long Size, long Offset);

    private readonly List<Written> _written = [];
    private long _at;

    public void Copy(ZipInput from, ZipItem item)
    {
        var name = Encoding.UTF8.GetBytes(item.Name);
        var w = new Written(name, item.Method, item.DosTime, item.Crc, item.Packed, item.Size, _at);
        Header(w);
        from.CopyRaw(item, to);
        _at += item.Packed;
        _written.Add(w);
    }

    public void Add(string name, ReadOnlySpan<byte> data, bool compress = true)
    {
        var packed = Deflate(data, compress);
        var store = packed is null;
        Add(name, (ushort)(store ? 0 : 8), Crc32(data), store ? data : packed!.WrittenSpan, data.Length);
    }

    /// <summary>Data that was compressed before.</summary>
    public void Add(string name, PackedData data) => Add(name, 8, data.Crc, data.Body, data.Size);

    private void Add(string name, ushort method, uint crc, ReadOnlySpan<byte> body, long size)
    {
        var w = new Written(Encoding.UTF8.GetBytes(name), method, DosNow(), crc, body.Length, size, _at);
        Header(w);
        to.Write(body);
        _at += body.Length;
        _written.Add(w);
    }

    /// <summary>Null when it is not wanted or gives nothing.</summary>
    private static ArrayBufferWriter<byte>? Deflate(ReadOnlySpan<byte> data, bool compress)
    {
        if (!compress || data.Length == 0) return null;
        var packed = new ArrayBufferWriter<byte>(Math.Max(256, data.Length / 4));
        using var sink = new WriterStream(packed);
        using (var d = new DeflateStream(sink, CompressionLevel.Optimal, leaveOpen: true)) d.Write(data);
        return packed.WrittenCount < data.Length ? packed : null;
    }

    private const int Piece = 4 << 20;

    /// <summary>
    /// Large data (the XML of a sheet with 200,000 rows is 80 MB) on several processors: every piece ends on a whole byte without closing the
    /// stream, so that the pieces one after another are one stream like any other, larger by a few bytes each.
    /// </summary>
    private static ArrayBufferWriter<byte>? DeflateInPieces(IReadOnlyList<ReadOnlyMemory<byte>> data)
    {
        var length = data.Sum(static d => (long)d.Length);
        var pieces = new ArrayBufferWriter<byte>[data.Count];
        var ends = new int[pieces.Length];
        Parallel.For(0, pieces.Length, new ParallelOptions { MaxDegreeOfParallelism = Math.Min(4, Environment.ProcessorCount) }, i =>
        {
            var packed = pieces[i] = new ArrayBufferWriter<byte>(Math.Max(256, data[i].Length / 4));
            using var sink = new WriterStream(packed);
            using (var d = new DeflateStream(sink, CompressionLevel.Optimal, leaveOpen: true))
            {
                d.Write(data[i].Span);
                d.Flush();
                ends[i] = packed.WrittenCount;
            }
            if (i == pieces.Length - 1) ends[i] = packed.WrittenCount;
        });
        var total = checked(ends.Sum());
        if (total >= length) return null;
        var all = new ArrayBufferWriter<byte>(total);
        for (var i = 0; i < pieces.Length; i++) all.Write(pieces[i].WrittenSpan[..ends[i]]);
        return all;
    }

    /// <summary>Compresses data as an entry of a zip holds it; null when that gives nothing.</summary>
    public static PackedData? Pack(ReadOnlyMemory<byte> data) =>
        data.Length >= 2 * Piece ? Pack([.. Enumerable.Range(0, (data.Length + Piece - 1) / Piece).Select(i => data.Slice(i * Piece, Math.Min(Piece, data.Length - i * Piece)))])
            : Deflate(data.Span, true) is { } p ? new PackedData(p.WrittenSpan.ToArray(), Crc32(data.Span), data.Length) : null;

    /// <summary>The same for data that lies in pieces of some megabytes.</summary>
    public static PackedData? Pack(IReadOnlyList<ReadOnlyMemory<byte>> data)
    {
        if (data.Any(static d => d.IsEmpty)) data = [.. data.Where(static d => !d.IsEmpty)]; // an empty last one would leave the stream open
        if (data.Count == 0 || DeflateInPieces(data) is not { } packed) return null;
        var crc = 0u;
        foreach (var d in data) crc = Crc32(d.Span, crc);
        return new PackedData(packed.WrittenSpan.ToArray(), crc, checked((int)data.Sum(static d => (long)d.Length)));
    }

    public void Finish()
    {
        var start = _at;
        Span<byte> h = stackalloc byte[46];
        foreach (var w in _written)
        {
            h.Clear();
            BinaryPrimitives.WriteUInt32LittleEndian(h, 0x02014b50);
            BinaryPrimitives.WriteUInt16LittleEndian(h[4..], 20);
            BinaryPrimitives.WriteUInt16LittleEndian(h[6..], 20);
            BinaryPrimitives.WriteUInt16LittleEndian(h[8..], 0x800);
            BinaryPrimitives.WriteUInt16LittleEndian(h[10..], w.Method);
            BinaryPrimitives.WriteUInt32LittleEndian(h[12..], w.DosTime);
            BinaryPrimitives.WriteUInt32LittleEndian(h[16..], w.Crc);
            BinaryPrimitives.WriteUInt32LittleEndian(h[20..], (uint)w.Packed);
            BinaryPrimitives.WriteUInt32LittleEndian(h[24..], (uint)w.Size);
            BinaryPrimitives.WriteUInt16LittleEndian(h[28..], (ushort)w.Name.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(h[42..], (uint)w.Offset);
            to.Write(h);
            to.Write(w.Name);
            _at += 46 + w.Name.Length;
        }
        if (_at > uint.MaxValue || _written.Count >= 0xFFFF) throw new IOException("The document is too large to save (over 4 GB).");
        Span<byte> e = stackalloc byte[22];
        e.Clear();
        BinaryPrimitives.WriteUInt32LittleEndian(e, 0x06054b50);
        BinaryPrimitives.WriteUInt16LittleEndian(e[8..], (ushort)_written.Count);
        BinaryPrimitives.WriteUInt16LittleEndian(e[10..], (ushort)_written.Count);
        BinaryPrimitives.WriteUInt32LittleEndian(e[12..], (uint)(_at - start));
        BinaryPrimitives.WriteUInt32LittleEndian(e[16..], (uint)start);
        to.Write(e);
    }

    private void Header(in Written w)
    {
        Span<byte> h = stackalloc byte[30];
        h.Clear();
        BinaryPrimitives.WriteUInt32LittleEndian(h, 0x04034b50);
        BinaryPrimitives.WriteUInt16LittleEndian(h[4..], 20);
        BinaryPrimitives.WriteUInt16LittleEndian(h[6..], 0x800);
        BinaryPrimitives.WriteUInt16LittleEndian(h[8..], w.Method);
        BinaryPrimitives.WriteUInt32LittleEndian(h[10..], w.DosTime);
        BinaryPrimitives.WriteUInt32LittleEndian(h[14..], w.Crc);
        BinaryPrimitives.WriteUInt32LittleEndian(h[18..], (uint)w.Packed);
        BinaryPrimitives.WriteUInt32LittleEndian(h[22..], (uint)w.Size);
        BinaryPrimitives.WriteUInt16LittleEndian(h[26..], (ushort)w.Name.Length);
        to.Write(h);
        to.Write(w.Name);
        _at += 30 + w.Name.Length;
    }

    private static uint DosNow()
    {
        var t = DateTime.Now;
        return (uint)((t.Year - 1980) << 25 | t.Month << 21 | t.Day << 16 | t.Hour << 11 | t.Minute << 5 | t.Second / 2);
    }

    private static readonly uint[] CrcTable = MakeTable();

    /// <summary>Eight tables in a row: the check sum goes eight bytes at a time (a large sheet has 50 MB of XML).</summary>
    private static uint[] MakeTable()
    {
        var t = new uint[8 * 256];
        for (uint i = 0; i < 256; i++)
        {
            var c = i;
            for (var k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            t[i] = c;
        }
        for (var i = 256; i < t.Length; i++) t[i] = t[t[i - 256] & 0xFF] ^ (t[i - 256] >> 8);
        return t;
    }

    /// <param name="before">The check sum of what comes before the data.</param>
    internal static uint Crc32(ReadOnlySpan<byte> data, uint before = 0)
    {
        var c = ~before;
        var t = CrcTable.AsSpan(0, 8 * 256);
        for (; data.Length >= 8; data = data[8..])
        {
            uint a = BinaryPrimitives.ReadUInt32LittleEndian(data) ^ c, b = BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
            c = t[(int)(7 * 256 + (a & 0xFF))] ^ t[(int)(6 * 256 + (a >> 8 & 0xFF))] ^ t[(int)(5 * 256 + (a >> 16 & 0xFF))] ^ t[(int)(4 * 256 + (a >> 24))]
                ^ t[(int)(3 * 256 + (b & 0xFF))] ^ t[(int)(2 * 256 + (b >> 8 & 0xFF))] ^ t[(int)(256 + (b >> 16 & 0xFF))] ^ t[(int)(b >> 24)];
        }
        foreach (var x in data) c = t[(int)((c ^ x) & 0xFF)] ^ (c >> 8);
        return ~c;
    }

    private sealed class WriterStream(ArrayBufferWriter<byte> writer) : Stream
    {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => writer.WrittenCount;
        public override long Position { get => writer.WrittenCount; set => throw new NotSupportedException(); }
        public override void Write(ReadOnlySpan<byte> buffer) => writer.Write(buffer);
        public override void Write(byte[] buffer, int offset, int count) => writer.Write(buffer.AsSpan(offset, count));
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
