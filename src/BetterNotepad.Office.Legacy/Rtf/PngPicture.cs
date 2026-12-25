using System.Buffers.Binary;
using System.IO.Compression;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// Pictures in formats RTF does not know (GIF, BMP) as PNG, without a library for pictures: this runs in the converter, which has no
/// Windows parts loaded. The first picture of an animation counts.
/// </summary>
internal static class PngPicture
{
    private const int MaxPixels = 100_000_000;

    /// <summary>Null when it is none of the two, damaged, or of a rare kind.</summary>
    public static byte[]? From(byte[] file)
    {
        try
        {
            return file.AsSpan().StartsWith("GIF8"u8) ? Gif(file) : file.AsSpan().StartsWith("BM"u8) ? Bmp(file) : null;
        }
        catch (Exception e) when (e is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            return null;
        }
    }

    private static byte[]? Bmp(ReadOnlySpan<byte> d)
    {
        int data = BinaryPrimitives.ReadInt32LittleEndian(d[10..]), head = BinaryPrimitives.ReadInt32LittleEndian(d[14..]);
        if (head < 40) return null;
        int width = BinaryPrimitives.ReadInt32LittleEndian(d[18..]), tall = BinaryPrimitives.ReadInt32LittleEndian(d[22..]), bits = BinaryPrimitives.ReadUInt16LittleEndian(d[28..]), packing = BinaryPrimitives.ReadInt32LittleEndian(d[30..]);
        var height = Math.Abs(tall);
        if (width <= 0 || height <= 0 || (long)width * height > MaxPixels || packing is not (0 or 3) || packing == 3 && bits != 32 || bits is not (1 or 4 or 8 or 24 or 32)) return null;
        var row = (width * bits + 31) / 32 * 4;
        var pixels = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        {
            var from = d.Slice(data + (tall > 0 ? height - 1 - y : y) * row, row);
            for (var x = 0; x < width; x++)
            {
                var to = (y * width + x) * 4;
                ReadOnlySpan<byte> c;
                if (bits >= 24) c = from.Slice(x * bits / 8, 3);
                else
                {
                    var index = bits == 8 ? from[x] : bits == 4 ? from[x / 2] >> (x % 2 == 0 ? 4 : 0) & 15 : from[x / 8] >> 7 - x % 8 & 1;
                    c = d.Slice(14 + head + index * 4, 3);
                }
                (pixels[to], pixels[to + 1], pixels[to + 2], pixels[to + 3]) = (c[2], c[1], c[0], 255);
            }
        }
        return Encode(pixels, width, height);
    }

    private static byte[]? Gif(ReadOnlySpan<byte> d)
    {
        int width = BinaryPrimitives.ReadUInt16LittleEndian(d[6..]), height = BinaryPrimitives.ReadUInt16LittleEndian(d[8..]);
        if (width == 0 || height == 0 || (long)width * height > MaxPixels) return null;
        var at = 13;
        ReadOnlySpan<byte> palette = default;
        if ((d[10] & 0x80) != 0)
        {
            palette = d.Slice(at, 3 << (d[10] & 7) + 1);
            at += palette.Length;
        }
        var clear = -1;
        while (true)
        {
            switch (d[at++])
            {
                case 0x21:
                    if (d[at] == 0xF9 && (d[at + 2] & 1) != 0) clear = d[at + 5];
                    for (at++; d[at] != 0; at += d[at] + 1)
                    {
                    }
                    at++;
                    continue;
                case 0x2C: break;
                default: return null;
            }
            int left = BinaryPrimitives.ReadUInt16LittleEndian(d[at..]), top = BinaryPrimitives.ReadUInt16LittleEndian(d[(at + 2)..]), w = BinaryPrimitives.ReadUInt16LittleEndian(d[(at + 4)..]), h = BinaryPrimitives.ReadUInt16LittleEndian(d[(at + 6)..]);
            var flags = d[at + 8];
            at += 9;
            if ((flags & 0x80) != 0)
            {
                palette = d.Slice(at, 3 << (flags & 7) + 1);
                at += palette.Length;
            }
            if (palette.IsEmpty || (long)w * h > MaxPixels) return null;
            int size = d[at++];
            var packed = new MemoryStream();
            for (; at < d.Length && d[at] != 0; at += d[at] + 1) packed.Write(d.Slice(at + 1, d[at]));
            var indexes = Unpack(packed.ToArray(), size, w * h);
            var pixels = new byte[width * height * 4];
            var line = 0;
            // rows of an interlaced picture come in four rounds
            foreach (var (start, step) in (flags & 0x40) != 0 ? (ReadOnlySpan<(int, int)>)[(0, 8), (4, 8), (2, 4), (1, 2)] : [(0, 1)])
                for (var y = start; y < h; y += step, line++)
                    for (var x = 0; x < w; x++)
                    {
                        var index = indexes[line * w + x];
                        if (index == clear || left + x >= width || top + y >= height || index * 3 + 2 >= palette.Length) continue;
                        var to = ((top + y) * width + left + x) * 4;
                        palette.Slice(index * 3, 3).CopyTo(pixels.AsSpan(to));
                        pixels[to + 3] = 255;
                    }
            return Encode(pixels, width, height);
        }
    }

    private static byte[] Unpack(byte[] data, int size, int count)
    {
        var result = new byte[count];
        int clear = 1 << size, end = clear + 1, next = end + 1, width = size + 1, bits = 0, held = 0, at = 0, done = 0, before = -1;
        var prefix = new int[4096];
        var suffix = new byte[4096];
        var length = new int[4096];
        for (var i = 0; i < clear; i++) (suffix[i], length[i]) = ((byte)i, 1);
        while (done < count)
        {
            while (held < width)
            {
                if (at >= data.Length) return result;
                bits |= data[at++] << held;
                held += 8;
            }
            var code = bits & (1 << width) - 1;
            bits >>= width;
            held -= width;
            if (code == clear)
            {
                (next, width, before) = (end + 1, size + 1, -1);
                continue;
            }
            if (code == end || code > next || code == next && before < 0) return result;
            var entry = code < next ? code : before;
            var run = length[entry];
            var first = entry;
            for (var i = run - 1; i >= 0; i--)
            {
                if (done + i < count) result[done + i] = suffix[first];
                if (i > 0) first = prefix[first];
            }
            if (code == next && done + run < count) result[done + run] = suffix[first];
            done += run + (code == next ? 1 : 0);
            if (before >= 0 && next < 4096)
            {
                (prefix[next], suffix[next], length[next]) = (before, suffix[first], length[before] + 1);
                if (++next == 1 << width && width < 12) width++;
            }
            before = code;
        }
        return result;
    }

    private static byte[] Encode(byte[] rgba, int width, int height)
    {
        var png = new MemoryStream();
        png.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        var head = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(head, width);
        BinaryPrimitives.WriteInt32BigEndian(head.AsSpan(4), height);
        (head[8], head[9]) = (8, 6);
        Chunk(png, "IHDR"u8, head);
        var packed = new MemoryStream();
        using (var z = new ZLibStream(packed, CompressionLevel.Optimal, leaveOpen: true))
            for (var y = 0; y < height; y++)
            {
                z.WriteByte(0);
                z.Write(rgba, y * width * 4, width * 4);
            }
        Chunk(png, "IDAT"u8, packed.ToArray());
        Chunk(png, "IEND"u8, []);
        return png.ToArray();
    }

    private static void Chunk(Stream to, ReadOnlySpan<byte> type, ReadOnlySpan<byte> data)
    {
        Span<byte> number = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(number, data.Length);
        to.Write(number);
        to.Write(type);
        to.Write(data);
        var crc = 0xFFFFFFFFu;
        foreach (var part in (ReadOnlySpan<byte[]>)[type.ToArray(), data.ToArray()])
            foreach (var b in part)
            {
                crc ^= b;
                for (var i = 0; i < 8; i++) crc = (crc & 1) != 0 ? crc >> 1 ^ 0xEDB88320 : crc >> 1;
            }
        BinaryPrimitives.WriteUInt32BigEndian(number, ~crc);
        to.Write(number);
    }
}
