using System.Buffers.Binary;
using System.IO.Compression;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Patterns of two colors: small black and white pictures, eight points wide and high, that get the colors of the shape.</summary>
internal static class PptPattern
{
    private const int Largest = 64;

    /// <summary>The points that are dark; null when the picture is no pattern.</summary>
    public static bool[,]? Read(EscherPicture picture)
    {
        try
        {
            return picture.Extension switch { ".bmp" => Bitmap(picture.Data), ".png" => Png(picture.Data), _ => null };
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentException or IndexOutOfRangeException or EndOfStreamException)
        {
            return null;
        }
    }

    /// <summary>A bitmap of one bit for each point: the first color where it was dark, the second elsewhere.</summary>
    public static EscherPicture Write(bool[,] dark, uint first, uint second)
    {
        int height = dark.GetLength(0), width = dark.GetLength(1), row = (width + 31) / 32 * 4;
        var file = new byte[62 + row * height];
        (file[0], file[1], file[14], file[26], file[28]) = ((byte)'B', (byte)'M', 40, 1, 1);
        void Set(int at, int v) => BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(at), v);
        Set(2, file.Length);
        Set(10, 62);
        Set(18, width);
        Set(22, height);
        Set(34, row * height);
        // 96 points an inch
        Set(38, 3780);
        Set(42, 3780);
        Set(54, (int)first);
        Set(58, (int)second);
        for (var y = 0; y < height; y++)
            for (var x = 0; x < width; x++)
                if (!dark[y, x]) file[62 + (height - 1 - y) * row + x / 8] |= (byte)(0x80 >> (x & 7));
        return new EscherPicture(file, ".bmp", "image/bmp");
    }

    private static bool[,]? Bitmap(byte[] d)
    {
        if (d.Length < 62 || BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(14)) < 40) return null;
        int start = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(10)), width = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(18)), height = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(22)), bits = d[28];
        var up = height > 0;
        height = Math.Abs(height);
        if (width is < 1 or > Largest || height is < 1 or > Largest || bits is not (1 or 4 or 8 or 24)) return null;
        var row = (width * bits + 31) / 32 * 4;
        var dark = new bool[height, width];
        for (var y = 0; y < height; y++)
            for (var x = 0; x < width; x++)
            {
                var line = start + (up ? height - 1 - y : y) * row;
                dark[y, x] = bits == 24 ? d[line + x * 3] < 128 : d[54 + (d[line + x * bits / 8] >> (8 - bits - x * bits % 8) & (1 << bits) - 1) * 4] < 128;
            }
        return dark;
    }

    private static bool[,]? Png(byte[] d)
    {
        int width = 0, height = 0, bits = 0, kind = 0;
        byte[] colors = [];
        var packed = new MemoryStream();
        for (var at = 8; at + 12 <= d.Length;)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(d.AsSpan(at));
            if (length < 0 || at + 12L + length > d.Length) break;
            var body = d.AsSpan(at + 8, length);
            if (d.AsSpan(at + 4, 4).SequenceEqual("IHDR"u8)) (width, height, bits, kind) = (BinaryPrimitives.ReadInt32BigEndian(body), BinaryPrimitives.ReadInt32BigEndian(body[4..]), body[8], body[9]);
            else if (d.AsSpan(at + 4, 4).SequenceEqual("PLTE"u8)) colors = body.ToArray();
            else if (d.AsSpan(at + 4, 4).SequenceEqual("IDAT"u8)) packed.Write(body);
            at += 12 + length;
        }
        var parts = kind switch { 0 or 3 => 1, 2 => 3, 4 => 2, 6 => 4, _ => 0 };
        if (width is < 1 or > Largest || height is < 1 or > Largest || parts == 0 || bits is not (1 or 2 or 4 or 8) || (parts > 1 && bits != 8)) return null;
        int step = Math.Max(1, parts * bits / 8), row = (width * parts * bits + 7) / 8;
        var all = new byte[(row + 1) * height];
        packed.Position = 0;
        using (var z = new ZLibStream(packed, CompressionMode.Decompress)) z.ReadExactly(all);
        var dark = new bool[height, width];
        var above = new byte[row];
        for (var y = 0; y < height; y++)
        {
            var filter = all[y * (row + 1)];
            var line = all.AsSpan(y * (row + 1) + 1, row);
            for (var i = 0; i < row; i++)
            {
                int a = i >= step ? line[i - step] : 0, b = above[i], c = i >= step ? above[i - step] : 0;
                line[i] += (byte)(filter switch { 1 => a, 2 => b, 3 => (a + b) / 2, 4 => Paeth(a, b, c), _ => 0 });
            }
            line.CopyTo(above);
            for (var x = 0; x < width; x++)
            {
                int v = parts > 1 ? line[x * parts] : line[x * bits / 8] >> (8 - bits - x * bits % 8) & (1 << bits) - 1;
                dark[y, x] = kind == 3 ? colors[v * 3] < 128 : v * 255 / ((1 << bits) - 1) < 128;
            }
        }
        return dark;
    }

    private static int Paeth(int a, int b, int c)
    {
        int p = a + b - c, x = Math.Abs(p - a), y = Math.Abs(p - b), z = Math.Abs(p - c);
        return x <= y && x <= z ? a : y <= z ? b : c;
    }
}
