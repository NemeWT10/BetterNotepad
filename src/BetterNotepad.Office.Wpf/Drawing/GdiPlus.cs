using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>
/// The part of GDI+ this app needs: playing EMF, EMF+ and WMF pictures (WPF cannot) into a bitmap of the wanted size, and the
/// built-in hatch patterns. Usable from any thread.
/// </summary>
internal static partial class GdiPlus
{
    private const int Rgb32 = 0x00022009, Argb32 = 0x0026200A;

    private static readonly Lazy<bool> Started = new(() =>
    {
        var input = new StartupInput { Version = 1 };
        return GdiplusStartup(out _, ref input, 0) == 0;
    });

    public static bool IsMetafile(ReadOnlySpan<byte> d) =>
        d.Length > 44 && (IsEnhanced(d)
                          || BinaryPrimitives.ReadUInt32LittleEndian(d) == 0x9AC6CDD7 // WMF with a size header
                          || (BinaryPrimitives.ReadUInt16LittleEndian(d) is 1 or 2 && BinaryPrimitives.ReadUInt16LittleEndian(d[2..]) == 9 && BinaryPrimitives.ReadUInt16LittleEndian(d[4..]) is 0x0100 or 0x0300));

    private static bool IsEnhanced(ReadOnlySpan<byte> d) => d.Length > 44 && BinaryPrimitives.ReadUInt32LittleEndian(d) == 1 && BinaryPrimitives.ReadUInt32LittleEndian(d[40..]) == 0x464D4520; // " EMF"

    /// <summary>.emz and .wmz are the same files, zipped.</summary>
    public static byte[] Unzipped(byte[] data)
    {
        if (data is not [0x1F, 0x8B, ..]) return data;
        using var gz = new GZipStream(new MemoryStream(data, writable: false), CompressionMode.Decompress);
        var ms = new MemoryStream();
        var buffer = new byte[81920];
        int n;
        while ((n = gz.Read(buffer)) > 0)
        {
            ms.Write(buffer, 0, n);
            if (ms.Length > 256 << 20) throw new InvalidDataException("The picture is too large.");
        }
        return ms.ToArray();
    }

    /// <summary>
    /// The metafile stretched over a bitmap. It is played on white and on black: the difference tells how transparent each pixel
    /// is (GDI records know no transparency), and at twice the size so that lines come out smooth.
    /// </summary>
    public static BitmapSource? RenderMetafile(byte[] data, int width, int height)
    {
        if (!Started.Value || width <= 0 || height <= 0) return null;
        data = WithSizeHeader(data);
        var stream = SHCreateMemStream(data, (uint)data.Length);
        if (stream == 0) return null;
        nint image = 0;
        try
        {
            if (GdipLoadImageFromStream(stream, out image) != 0) return null;
            var twice = (long)width * height <= 3_000_000;
            int w = twice ? width * 2 : width, h = twice ? height * 2 : height;
            var white = new uint[w * h];
            var black = new uint[w * h];
            if (!Play(image, white, w, h, 0xFFFFFFFF) || !Play(image, black, w, h, 0xFF000000)) return null;
            var pixels = new byte[width * height * 4];
            var k = twice ? 2 : 1;
            for (var y = 0; y < height; y++)
                for (var x = 0; x < width; x++)
                {
                    int r = 0, g = 0, b = 0, a = 0;
                    for (var i = 0; i < k * k; i++)
                    {
                        var at = (y * k + i / k) * w + x * k + i % k;
                        uint on = white[at], off = black[at];
                        a += 255 - Math.Clamp((int)(on >> 8 & 255) - (int)(off >> 8 & 255), 0, 255);
                        r += (int)(off >> 16 & 255);
                        g += (int)(off >> 8 & 255);
                        b += (int)(off & 255);
                    }
                    var o = (y * width + x) * 4;
                    a /= k * k;
                    pixels[o] = (byte)Math.Min(b / (k * k), a);
                    pixels[o + 1] = (byte)Math.Min(g / (k * k), a);
                    pixels[o + 2] = (byte)Math.Min(r / (k * k), a);
                    pixels[o + 3] = (byte)a;
                }
            var bmp = BitmapSource.Create(width, height, 96, 96, PixelFormats.Pbgra32, null, pixels, width * 4);
            bmp.Freeze();
            return bmp;
        }
        finally
        {
            if (image != 0) GdipDisposeImage(image);
            Marshal.Release(stream);
        }
    }

    private static unsafe bool Play(nint image, uint[] pixels, int w, int h, uint background)
    {
        fixed (uint* p = pixels)
        {
            if (GdipCreateBitmapFromScan0(w, h, w * 4, Rgb32, (nint)p, out var bmp) != 0) return false;
            try
            {
                if (GdipGetImageGraphicsContext(bmp, out var g) != 0) return false;
                GdipGraphicsClear(g, background);
                GdipSetSmoothingMode(g, 4);
                GdipSetTextRenderingHint(g, 4);
                GdipSetInterpolationMode(g, 7);
                GdipSetPixelOffsetMode(g, 4);
                var ok = GdipDrawImageRectI(g, image, 0, 0, w, h) == 0;
                GdipDeleteGraphics(g);
                return ok;
            }
            finally
            {
                GdipDisposeImage(bmp);
            }
        }
    }

    /// <summary>An 8 × 8 tile (BGRA) of a hatch style; the numbers are GDI+'s HatchStyle.</summary>
    public static unsafe byte[]? HatchTile(int style, Rgba fore, Rgba back)
    {
        if (!Started.Value) return null;
        var pixels = new byte[8 * 8 * 4];
        fixed (byte* p = pixels)
        {
            if (GdipCreateBitmapFromScan0(8, 8, 32, Argb32, (nint)p, out var bmp) != 0) return null;
            nint g = 0, brush = 0;
            try
            {
                if (GdipGetImageGraphicsContext(bmp, out g) != 0 || GdipCreateHatchBrush(style, fore.Value, back.Value, out brush) != 0) return null;
                return GdipFillRectangleI(g, brush, 0, 0, 8, 8) == 0 ? pixels : null;
            }
            finally
            {
                if (brush != 0) GdipDeleteBrush(brush);
                if (g != 0) GdipDeleteGraphics(g);
                GdipDisposeImage(bmp);
            }
        }
    }

    /// <summary>A WMF without the header that tells its size gets one, made from its window records: GDI+ refuses it otherwise.</summary>
    private static byte[] WithSizeHeader(byte[] d)
    {
        if (d.Length < 18 || BinaryPrimitives.ReadUInt32LittleEndian(d) == 0x9AC6CDD7 || IsEnhanced(d)) return d;
        short left = 0, top = 0, width = 0, height = 0;
        long at = 18;
        while (at + 6 <= d.Length)
        {
            var size = BinaryPrimitives.ReadUInt32LittleEndian(d.AsSpan((int)at)) * 2L;
            var function = BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan((int)at + 4));
            if (size < 6) break;
            if (at + 10 <= d.Length && function is 0x020B or 0x020C)
            {
                short y = BinaryPrimitives.ReadInt16LittleEndian(d.AsSpan((int)at + 6)), x = BinaryPrimitives.ReadInt16LittleEndian(d.AsSpan((int)at + 8));
                if (function == 0x020B) (left, top) = (x, y);
                else if (width == 0) (width, height) = (x, y);
            }
            at += size;
        }
        if (width == 0 || height == 0) (width, height) = (1000, 1000);
        var r = new byte[d.Length + 22];
        BinaryPrimitives.WriteUInt32LittleEndian(r, 0x9AC6CDD7);
        BinaryPrimitives.WriteInt16LittleEndian(r.AsSpan(6), left);
        BinaryPrimitives.WriteInt16LittleEndian(r.AsSpan(8), top);
        BinaryPrimitives.WriteInt16LittleEndian(r.AsSpan(10), (short)(left + width));
        BinaryPrimitives.WriteInt16LittleEndian(r.AsSpan(12), (short)(top + height));
        BinaryPrimitives.WriteUInt16LittleEndian(r.AsSpan(14), 96);
        ushort sum = 0;
        for (var i = 0; i < 20; i += 2) sum ^= BinaryPrimitives.ReadUInt16LittleEndian(r.AsSpan(i));
        BinaryPrimitives.WriteUInt16LittleEndian(r.AsSpan(20), sum);
        d.CopyTo(r, 22);
        return r;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct StartupInput
    {
        public int Version;
        public nint DebugCallback;
        public int SuppressBackgroundThread, SuppressExternalCodecs;
    }

    [LibraryImport("shlwapi.dll")] private static partial nint SHCreateMemStream(byte[] init, uint size);
    [LibraryImport("gdiplus.dll")] private static partial int GdiplusStartup(out nint token, ref StartupInput input, nint output);
    [LibraryImport("gdiplus.dll")] private static partial int GdipLoadImageFromStream(nint stream, out nint image);
    [LibraryImport("gdiplus.dll")] private static partial int GdipDisposeImage(nint image);
    [LibraryImport("gdiplus.dll")] private static partial int GdipCreateBitmapFromScan0(int width, int height, int stride, int format, nint scan0, out nint bitmap);
    [LibraryImport("gdiplus.dll")] private static partial int GdipGetImageGraphicsContext(nint image, out nint graphics);
    [LibraryImport("gdiplus.dll")] private static partial int GdipDeleteGraphics(nint graphics);
    [LibraryImport("gdiplus.dll")] private static partial int GdipGraphicsClear(nint graphics, uint color);
    [LibraryImport("gdiplus.dll")] private static partial int GdipSetSmoothingMode(nint graphics, int mode);
    [LibraryImport("gdiplus.dll")] private static partial int GdipSetTextRenderingHint(nint graphics, int hint);
    [LibraryImport("gdiplus.dll")] private static partial int GdipSetInterpolationMode(nint graphics, int mode);
    [LibraryImport("gdiplus.dll")] private static partial int GdipSetPixelOffsetMode(nint graphics, int mode);
    [LibraryImport("gdiplus.dll")] private static partial int GdipDrawImageRectI(nint graphics, nint image, int x, int y, int width, int height);
    [LibraryImport("gdiplus.dll")] private static partial int GdipCreateHatchBrush(int style, uint fore, uint back, out nint brush);
    [LibraryImport("gdiplus.dll")] private static partial int GdipFillRectangleI(nint graphics, nint brush, int x, int y, int width, int height);
    [LibraryImport("gdiplus.dll")] private static partial int GdipDeleteBrush(nint brush);
}
