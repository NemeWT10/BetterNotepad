using System.Buffers.Binary;

namespace BetterNotepad.Office.Drawing;

/// <summary>What a picture file says about itself in its first bytes: kind, size in pixels, resolution. Nothing is decoded.</summary>
public sealed record ImageInfo(string Extension, string ContentType, double Width, double Height, double DpiX, double DpiY)
{
    /// <summary>Size in points at its own resolution (96 dpi when it does not say).</summary>
    public (double Width, double Height) Points => (Width * 72 / DpiX, Height * 72 / DpiY);

    /// <summary>Null for a format Word cannot hold (webp, heic…) or a damaged file.</summary>
    public static ImageInfo? Read(ReadOnlySpan<byte> b)
    {
        try
        {
            if (b.StartsWith<byte>([0x89, 0x50, 0x4E, 0x47])) return Png(b);
            if (b.StartsWith<byte>([0xFF, 0xD8])) return Jpeg(b);
            if (b.StartsWith("GIF8"u8)) return Made(".gif", "image/gif", BinaryPrimitives.ReadUInt16LittleEndian(b[6..]), BinaryPrimitives.ReadUInt16LittleEndian(b[8..]));
            if (b.StartsWith("BM"u8))
                return Made(".bmp", "image/bmp", BinaryPrimitives.ReadInt32LittleEndian(b[18..]), Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(b[22..])),
                    BinaryPrimitives.ReadInt32LittleEndian(b[38..]) * 0.0254,
                    BinaryPrimitives.ReadInt32LittleEndian(b[42..]) * 0.0254);
            if (b.StartsWith<byte>([0x49, 0x49, 0x2A, 0]) || b.StartsWith<byte>([0x4D, 0x4D, 0, 0x2A])) return Tiff(b);
            // EMF: its frame in hundredths of a millimeter; WMF with the placeable header: its box and units per inch
            if (b.Length > 44 && BinaryPrimitives.ReadUInt32LittleEndian(b) == 1 && b[40..44].SequenceEqual(" EMF"u8))
                return Made(".emf", "image/x-emf", (Int(b, 32) - Int(b, 24)) / 2540.0 * 96, (Int(b, 36) - Int(b, 28)) / 2540.0 * 96);
            if (b.StartsWith<byte>([0xD7, 0xCD, 0xC6, 0x9A]))
            {
                double inch = Math.Max((ushort)1, BinaryPrimitives.ReadUInt16LittleEndian(b[14..]));
                return Made(".wmf", "image/x-wmf", (Short(b, 10) - Short(b, 6)) / inch * 96, (Short(b, 12) - Short(b, 8)) / inch * 96);
            }
        }
        catch (ArgumentOutOfRangeException)
        {
        }
        catch (IndexOutOfRangeException)
        {
        }
        return null;

        static int Int(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadInt32LittleEndian(b[at..]);
        static int Short(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadInt16LittleEndian(b[at..]);
    }

    private static ImageInfo? Made(string extension, string type, double width, double height, double dpiX = 0, double dpiY = 0) =>
        width <= 0 || height <= 0 ? null : new ImageInfo(extension, type, width, height, dpiX is > 10 and < 10000 ? Math.Round(dpiX, 1) : 96, dpiY is > 10 and < 10000 ? Math.Round(dpiY, 1) : 96);

    private static ImageInfo? Png(ReadOnlySpan<byte> b)
    {
        double w = BinaryPrimitives.ReadUInt32BigEndian(b[16..]), h = BinaryPrimitives.ReadUInt32BigEndian(b[20..]), dx = 0, dy = 0;
        for (var at = 8; at + 12 <= b.Length;)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(b[at..]);
            var type = b.Slice(at + 4, 4);
            if (length < 0 || type.SequenceEqual("IDAT"u8)) break;
            if (type.SequenceEqual("pHYs"u8) && b[at + 16] == 1)
            {
                dx = BinaryPrimitives.ReadUInt32BigEndian(b[(at + 8)..]) * 0.0254;
                dy = BinaryPrimitives.ReadUInt32BigEndian(b[(at + 12)..]) * 0.0254;
            }
            at += length + 12;
        }
        return Made(".png", "image/png", w, h, dx, dy);
    }

    private static ImageInfo? Jpeg(ReadOnlySpan<byte> b)
    {
        double dx = 0, dy = 0;
        for (var at = 2; at + 9 < b.Length;)
        {
            if (b[at] != 0xFF)
            {
                at++;
                continue;
            }
            var marker = b[at + 1];
            if (marker is 0xFF or 0x01 or (>= 0xD0 and <= 0xD8))
            {
                at += marker == 0xFF ? 1 : 2;
                continue;
            }
            var length = BinaryPrimitives.ReadUInt16BigEndian(b[(at + 2)..]);
            if (marker == 0xE0 && b.Slice(at + 4, 4).SequenceEqual("JFIF"u8))
            {
                var unit = b[at + 11] switch { 1 => 1.0, 2 => 2.54, _ => 0 };
                dx = BinaryPrimitives.ReadUInt16BigEndian(b[(at + 12)..]) * unit;
                dy = BinaryPrimitives.ReadUInt16BigEndian(b[(at + 14)..]) * unit;
            }
            if (marker is >= 0xC0 and <= 0xCF and not (0xC4 or 0xC8 or 0xCC))
                return Made(".jpeg", "image/jpeg", BinaryPrimitives.ReadUInt16BigEndian(b[(at + 7)..]), BinaryPrimitives.ReadUInt16BigEndian(b[(at + 5)..]), dx, dy);
            at += 2 + length;
        }
        return null;
    }

    private static ImageInfo? Tiff(ReadOnlySpan<byte> b)
    {
        var little = b[0] == 0x49;
        double w = 0, h = 0, dx = 0, dy = 0, unit = 1;
        var at = (int)U32(b, 4);
        var count = U16(b, at);
        for (var i = 0; i < count; i++)
        {
            var e = at + 2 + i * 12;
            var tag = U16(b, e);
            double value = U16(b, e + 2) == 3 ? U16(b, e + 8) : U32(b, e + 8);
            switch (tag)
            {
                case 256: w = value; break;
                case 257: h = value; break;
                case 282 or 283:
                    var p = (int)U32(b, e + 8);
                    var ratio = U32(b, p + 4) is var den && den == 0 ? 0 : U32(b, p) / (double)den;
                    if (tag == 282) dx = ratio;
                    else dy = ratio;
                    break;
                case 296: unit = value == 3 ? 2.54 : value == 1 ? 0 : 1; break;
            }
        }
        return Made(".tiff", "image/tiff", w, h, dx * unit, dy * unit);

        ushort U16(ReadOnlySpan<byte> s, int o) => little ? BinaryPrimitives.ReadUInt16LittleEndian(s[o..]) : BinaryPrimitives.ReadUInt16BigEndian(s[o..]);
        uint U32(ReadOnlySpan<byte> s, int o) => little ? BinaryPrimitives.ReadUInt32LittleEndian(s[o..]) : BinaryPrimitives.ReadUInt32BigEndian(s[o..]);
    }
}
