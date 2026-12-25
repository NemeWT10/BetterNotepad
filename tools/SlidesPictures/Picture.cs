using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace SlidesPictures;

/// <summary>Pixels of a picture as BGRA, 32 bits.</summary>
internal sealed class Picture(int width, int height, byte[] pixels)
{
    public int Width => width;
    public int Height => height;
    public byte[] Pixels => pixels;

    public static Picture Load(string path)
    {
        using var file = File.OpenRead(path);
        return Of(BitmapDecoder.Create(file, BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.OnLoad).Frames[0]);
    }

    public static Picture Of(BitmapSource image)
    {
        var src = image.Format == PixelFormats.Bgr32 ? image : new FormatConvertedBitmap(image, PixelFormats.Bgr32, null, 0);
        var d = new byte[src.PixelWidth * src.PixelHeight * 4];
        src.CopyPixels(d, src.PixelWidth * 4, 0);
        return new Picture(src.PixelWidth, src.PixelHeight, d);
    }

    public static Picture Draw(int width, int height, Action<DrawingContext> draw)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) draw(dc);
        var bitmap = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        return Of(bitmap);
    }

    public BitmapSource ToImage()
    {
        var b = BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgr32, null, pixels, width * 4);
        b.Freeze();
        return b;
    }

    public void Save(string path, int quality = 0)
    {
        using var file = File.Create(path);
        Write(file, quality);
    }

    private void Write(Stream to, int quality)
    {
        BitmapEncoder encoder = quality > 0 ? new JpegBitmapEncoder { QualityLevel = quality } : new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(ToImage()));
        encoder.Save(to);
    }

    /// <summary>As a PNG file, to keep many of them.</summary>
    public byte[] Packed()
    {
        var file = new MemoryStream();
        Write(file, 0);
        return file.ToArray();
    }

    public static Picture? Unpacked(byte[]? packed) => packed is null ? null : Of(BitmapDecoder.Create(new MemoryStream(packed), BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.OnLoad).Frames[0]);

    /// <summary>
    /// How this picture differs from another. A pixel counts as different when no pixel right beside it in the other picture is close
    /// (and the other way round): edges a fraction of a pixel away and other smoothing of letters are no differences.
    /// </summary>
    public Difference Compare(Picture other, int tolerance)
    {
        int w = Math.Min(width, other.Width), h = Math.Min(height, other.Height);
        var map = new byte[w * h];
        long different = 0, sum = 0;
        for (var y = 0; y < h; y++)
            for (var x = 0; x < w; x++)
            {
                var plain = Far(pixels, width, x, y, other.Pixels, other.Width, x, y);
                sum += plain;
                if (plain <= tolerance) continue;
                var d = Math.Max(Nearest(pixels, width, x, y, other.Pixels, other.Width, w, h), Nearest(other.Pixels, other.Width, x, y, pixels, width, w, h));
                if (d <= tolerance) continue;
                map[y * w + x] = (byte)d;
                different++;
            }
        return new Difference(w, h, map, different / (double)(w * h), sum / (double)(w * h));

        static int Nearest(byte[] a, int aw, int x, int y, byte[] b, int bw, int w, int h)
        {
            var best = 255;
            for (var j = Math.Max(y - 1, 0); j <= Math.Min(y + 1, h - 1); j++)
                for (var i = Math.Max(x - 1, 0); i <= Math.Min(x + 1, w - 1); i++) best = Math.Min(best, Far(a, aw, x, y, b, bw, i, j));
            return best;
        }

        static int Far(byte[] a, int aw, int ax, int ay, byte[] b, int bw, int bx, int by)
        {
            int i = (ay * aw + ax) * 4, k = (by * bw + bx) * 4;
            return Math.Max(Math.Abs(a[i] - b[k]), Math.Max(Math.Abs(a[i + 1] - b[k + 1]), Math.Abs(a[i + 2] - b[k + 2])));
        }
    }
}

/// <summary>Where and how much two pictures differ.</summary>
/// <param name="Share">Of all pixels.</param>
/// <param name="Mean">The average distance of the colors, 0 … 255, without any tolerance.</param>
internal sealed record Difference(int Width, int Height, byte[] Map, double Share, double Mean)
{
    /// <summary>The squares with the most different pixels.</summary>
    public List<(Rect Box, double Share)> Worst(int count, int side = 96)
    {
        var list = new List<(Rect, double)>();
        for (var y = 0; y < Height; y += side)
            for (var x = 0; x < Width; x += side)
            {
                int n = 0, w = Math.Min(side, Width - x), h = Math.Min(side, Height - y);
                for (var j = y; j < y + h; j++)
                    for (var i = x; i < x + w; i++) n += Map[j * Width + i] > 0 ? 1 : 0;
                if (n > side) list.Add((new Rect(x, y, w, h), n / (double)(w * h)));
            }
        return [.. list.OrderByDescending(static b => b.Item2).Take(count)];
    }

    /// <summary>The reference grayed out with the differences in red.</summary>
    public Picture Show(Picture under)
    {
        var d = new byte[Width * Height * 4];
        for (var i = 0; i < Map.Length; i++)
        {
            var o = (i / Width * under.Width + i % Width) * 4;
            var gray = (byte)(200 + (under.Pixels[o] + under.Pixels[o + 1] + under.Pixels[o + 2]) / 3 * 55 / 255);
            (d[i * 4], d[i * 4 + 1], d[i * 4 + 2]) = Map[i] == 0 ? (gray, gray, gray) : ((byte)(120 - Map[i] / 3), (byte)(120 - Map[i] / 3), (byte)255);
        }
        return new Picture(Width, Height, d);
    }
}
