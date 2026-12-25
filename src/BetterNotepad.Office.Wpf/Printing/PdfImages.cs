using System.IO;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// Remembers the file bytes a picture was decoded from, so that a JPEG goes into a PDF as it is instead of being packed again
/// losslessly (many times larger). Whoever decodes document pictures calls <see cref="Set"/>.
/// </summary>
public static class PictureBytes
{
    private static readonly ConditionalWeakTable<BitmapSource, Func<byte[]>> Known = new();

    public static void Set(BitmapSource picture, byte[] file) => Set(picture, () => file);

    /// <summary>For pictures whose file can be read again: nothing is kept in memory until a PDF asks.</summary>
    public static void Set(BitmapSource picture, Func<byte[]> file) => Known.AddOrUpdate(picture, file);

    internal static byte[]? Get(BitmapSource picture)
    {
        if (Known.TryGetValue(picture, out var read))
        {
            try
            {
                return read();
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ObjectDisposedException or InvalidDataException or KeyNotFoundException)
            {
                return null;
            }
        }
        if (picture is not BitmapImage image) return null;
        try
        {
            if (image.UriSource is { IsAbsoluteUri: true, IsFile: true } uri && File.Exists(uri.LocalPath)) return File.ReadAllBytes(uri.LocalPath);
            if (image.StreamSource is { CanSeek: true, CanRead: true } s)
            {
                var at = s.Position;
                s.Position = 0;
                var data = new byte[s.Length];
                s.ReadExactly(data);
                s.Position = at;
                return data;
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ObjectDisposedException or InvalidOperationException)
        {
            // the source is gone: the pixels are used
        }
        return null;
    }
}

/// <summary>The picture objects of one file; every picture is stored once, however often it is drawn.</summary>
internal sealed class PdfImages(PdfFile file, bool photosAsJpeg = false, int quality = 88)
{
    private readonly ConditionalWeakTable<BitmapSource, StrongBox<(int Id, bool Smooth)>> _seen = new();
    private readonly Dictionary<(string Hash, bool Smooth), int> _byContent = [];

    public int Add(BitmapSource picture, bool smooth)
    {
        if (picture.IsFrozen && _seen.TryGetValue(picture, out var known) && known.Value.Smooth == smooth) return known.Value.Id;
        var id = Jpeg(picture, smooth) ?? Pixels(picture, smooth);
        if (picture.IsFrozen) _seen.AddOrUpdate(picture, new((id, smooth)));
        return id;
    }

    private int? Jpeg(BitmapSource picture, bool smooth)
    {
        if (PictureBytes.Get(picture) is not { } data || !JpegHeader(data, out var width, out var height, out var components)) return null;
        // CMYK files need their inversion guessed: they go through the pixels
        if (components is not (1 or 3) || Math.Abs((double)width / height - (double)picture.PixelWidth / picture.PixelHeight) > 0.02 * width / height) return null;
        if (picture.PixelWidth < width * 0.9)
        {
            // decoded smaller than the file because it is shown small: packed again the way it was, when that is smaller
            var encoder = new JpegBitmapEncoder { QualityLevel = quality };
            encoder.Frames.Add(BitmapFrame.Create(picture));
            var small = new MemoryStream();
            encoder.Save(small);
            if (small.Length < data.Length && JpegHeader(small.GetBuffer().AsSpan(0, (int)small.Length), out var w, out var h, out var c)) (data, width, height, components) = (small.ToArray(), w, h, c);
        }
        var key = (Convert.ToHexString(SHA256.HashData(data)), smooth);
        if (_byContent.TryGetValue(key, out var id)) return id;
        id = file.Reserve();
        file.Stream(id, $"/Type/XObject/Subtype/Image/Width {width}/Height {height}/ColorSpace/{(components == 1 ? "DeviceGray" : "DeviceRGB")}" +
            $"/BitsPerComponent 8{(smooth ? "/Interpolate true" : "")}/Filter/DCTDecode", data, compress: false);
        return _byContent[key] = id;
    }

    internal static bool JpegHeader(ReadOnlySpan<byte> d, out int width, out int height, out int components)
    {
        width = height = components = 0;
        if (d.Length < 4 || d[0] != 0xFF || d[1] != 0xD8) return false;
        var at = 2;
        while (at + 9 < d.Length)
        {
            if (d[at] != 0xFF) return false;
            var marker = d[at + 1];
            if (marker == 0xFF) { at++; continue; }
            if (marker is 0x01 or >= 0xD0 and <= 0xD7) { at += 2; continue; }
            // baseline, extended and progressive frames; the rest PDF readers may not decode
            if (marker is 0xC0 or 0xC1 or 0xC2)
            {
                if (d[at + 4] != 8) return false;
                height = d[at + 5] << 8 | d[at + 6];
                width = d[at + 7] << 8 | d[at + 8];
                components = d[at + 9];
                return width > 0 && height > 0;
            }
            if (marker is >= 0xC3 and <= 0xCF && marker is not (0xC4 or 0xC8 or 0xCC) || marker == 0xDA) return false;
            at += 2 + (d[at + 2] << 8 | d[at + 3]);
        }
        return false;
    }

    private int Pixels(BitmapSource picture, bool smooth)
    {
        BitmapSource source = picture.Format == PixelFormats.Bgra32 ? picture : new FormatConvertedBitmap(picture, PixelFormats.Bgra32, null, 0);
        int width = source.PixelWidth, height = source.PixelHeight;
        var bgra = new byte[checked(width * height * 4)];
        source.CopyPixels(bgra, width * 4, 0);
        var key = (width + "x" + height + ":" + Convert.ToHexString(SHA256.HashData(bgra)), smooth);
        if (_byContent.TryGetValue(key, out var id)) return id;

        bool gray = true, opaque = true;
        for (var i = 0; i < bgra.Length; i += 4)
        {
            if (bgra[i] != bgra[i + 1] || bgra[i] != bgra[i + 2]) gray = false;
            if (bgra[i + 3] != 255) opaque = false;
        }
        var common = $"/Type/XObject/Subtype/Image/Width {width}/Height {height}{(smooth ? "/Interpolate true" : "")}";
        var mask = "";
        if (!opaque)
        {
            var alpha = new byte[width * height];
            for (var i = 0; i < alpha.Length; i++) alpha[i] = bgra[4 * i + 3];
            var maskId = file.Reserve();
            Write(maskId, common + "/BitsPerComponent 8/ColorSpace/DeviceGray", alpha, width, 1);
            mask = $"/SMask {maskId} 0 R";
        }
        if (Palette(bgra, width, height, gray ? 16 : 256) is var (indices, bits, colors))
        {
            id = file.Reserve();
            file.Stream(id, common + $"/BitsPerComponent {bits}/ColorSpace[/Indexed/DeviceRGB {colors.Length / 6 - 1}<{colors}>]{mask}", indices);
            return _byContent[key] = id;
        }
        var channels = gray ? 1 : 3;
        var color = new byte[width * height * channels];
        for (int i = 0, p = 0; i < width * height; i++)
        {
            if (gray) color[p++] = bgra[4 * i];
            else
            {
                color[p++] = bgra[4 * i + 2];
                color[p++] = bgra[4 * i + 1];
                color[p++] = bgra[4 * i];
            }
        }
        if (photosAsJpeg && width * height > 20000 && Photo(source, bgra, width, height, gray) is { } photo)
        {
            id = file.Reserve();
            file.Stream(id, common + "/BitsPerComponent 8" + (gray ? "/ColorSpace/DeviceGray" : "/ColorSpace/DeviceRGB") + mask + "/Filter/DCTDecode", photo, compress: false);
            return _byContent[key] = id;
        }
        id = file.Reserve();
        Write(id, common + "/BitsPerComponent 8" + (gray ? "/ColorSpace/DeviceGray" : "/ColorSpace/DeviceRGB") + mask, color, width, channels);
        return _byContent[key] = id;
    }

    /// <summary>The picture as a JPEG when it is a photo: hardly two neighbors in it are the same. Null = better kept exact.</summary>
    private byte[]? Photo(BitmapSource source, byte[] bgra, int width, int height, bool gray)
    {
        int same = 0, compared = 0;
        for (var y = 0; y < height; y += 3)
        for (int x = 1, i = 4 * (y * width + 1); x < width; x += 2, i += 8)
        {
            if (bgra[i + 3] == 0) continue; // nothing is seen here
            compared++;
            if (bgra[i] == bgra[i - 4] && bgra[i + 1] == bgra[i - 3] && bgra[i + 2] == bgra[i - 2]) same++;
        }
        if (compared < 2000 || same > compared * 0.45) return null;
        var encoder = new JpegBitmapEncoder { QualityLevel = quality };
        encoder.Frames.Add(BitmapFrame.Create(new FormatConvertedBitmap(source, gray ? PixelFormats.Gray8 : PixelFormats.Bgr24, null, 0)));
        var packed = new MemoryStream();
        encoder.Save(packed);
        return JpegHeader(packed.GetBuffer().AsSpan(0, (int)packed.Length), out _, out _, out var components) && components == (gray ? 1 : 3) ? packed.ToArray() : null;
    }

    /// <summary>A picture of few colors (screenshots, drawings) as rows of packed indices; null when it has more than <paramref name="most"/>.</summary>
    private static (byte[] Indices, int Bits, string Colors)? Palette(byte[] bgra, int width, int height, int most)
    {
        var pixels = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(bgra);
        var known = new Dictionary<uint, byte>();
        var each = new byte[pixels.Length];
        uint last = 0;
        byte index = 0;
        for (var i = 0; i < pixels.Length; i++)
        {
            var c = pixels[i] & 0xFFFFFF;
            if (c != last || i == 0)
            {
                if (!known.TryGetValue(c, out index))
                {
                    if (known.Count == most) return null;
                    known[c] = index = (byte)known.Count;
                }
                last = c;
            }
            each[i] = index;
        }
        var colors = string.Concat(known.OrderBy(k => k.Value).Select(k => k.Key.ToString("X6")));
        var bits = known.Count <= 2 ? 1 : known.Count <= 4 ? 2 : known.Count <= 16 ? 4 : 8;
        if (bits == 8) return (each, bits, colors);
        var stride = (width * bits + 7) / 8;
        var packed = new byte[stride * height];
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++) packed[y * stride + x * bits / 8] |= (byte)(each[y * width + x] << (8 - bits - x * bits % 8));
        return (packed, bits, colors);
    }

    /// <summary>Flate with the PNG row predictors, which make pictures with flat areas and gradients several times smaller.</summary>
    private void Write(int id, string entries, byte[] data, int width, int channels)
    {
        var stride = width * channels;
        var rows = data.Length / stride;
        var filtered = new byte[rows * (stride + 1)];
        for (var y = 0; y < rows; y++)
        {
            var row = data.AsSpan(y * stride, stride);
            var above = y == 0 ? default : data.AsSpan((y - 1) * stride, stride);
            // the usual heuristic: the filter whose output is closest to zero
            var best = 0;
            var bestSum = long.MaxValue;
            for (var f = 0; f <= 4; f++)
            {
                long sum = 0;
                for (var x = 0; x < stride && sum < bestSum; x++) sum += Math.Abs((int)(sbyte)Filter(f, row, above, x, channels));
                if (sum >= bestSum) continue;
                bestSum = sum;
                best = f;
            }
            var at = y * (stride + 1);
            filtered[at] = (byte)best;
            for (var x = 0; x < stride; x++) filtered[at + 1 + x] = Filter(best, row, above, x, channels);
        }
        file.Stream(id, entries + $"/Filter/FlateDecode/DecodeParms<</Predictor 15/Colors {channels}/Columns {width}/BitsPerComponent 8>>", PdfFile.Deflate(filtered), compress: false);
    }

    private static byte Filter(int filter, ReadOnlySpan<byte> row, ReadOnlySpan<byte> above, int x, int bpp)
    {
        int a = x >= bpp ? row[x - bpp] : 0, b = above.IsEmpty ? 0 : above[x], c = x >= bpp && !above.IsEmpty ? above[x - bpp] : 0;
        var predicted = filter switch
        {
            1 => a,
            2 => b,
            3 => (a + b) / 2,
            4 => Math.Abs(b - c) <= Math.Abs(a - c) && Math.Abs(b - c) <= Math.Abs(a + b - 2 * c) ? a : Math.Abs(a - c) <= Math.Abs(a + b - 2 * c) ? b : c,
            _ => 0,
        };
        return (byte)(row[x] - predicted);
    }
}
