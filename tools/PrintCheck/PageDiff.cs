using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Printing;

namespace PrintCheck;

/// <summary>A page drawn by WPF against the same page drawn by PDFium from the exported file.</summary>
internal static class PageDiff
{
    /// <summary>Both are drawn this much larger and averaged down, which evens out how each rasterizer weighs thin strokes.</summary>
    private const int Over = 2;

    public static BitmapSource Draw(PrintPage page, double scale)
    {
        using var printing = PrintScope.Enter(220);
        var visual = new DrawingVisual();
        int width = (int)Math.Round(page.Width * scale), height = (int)Math.Round(page.Height * scale);
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, width * Over, height * Over));
            dc.PushTransform(new ScaleTransform(scale * Over, scale * Over));
            page.Draw(dc);
            dc.Pop();
        }
        var bitmap = new RenderTargetBitmap(width * Over, height * Over, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        return Shrink(bitmap);
    }

    public static BitmapSource Shrink(BitmapSource large)
    {
        var (data, w, h) = Pixels(large);
        int width = w / Over, height = h / Over;
        var small = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++)
        for (var c = 0; c < 4; c++)
        {
            var sum = 0;
            for (var v = 0; v < Over; v++)
            for (var u = 0; u < Over; u++) sum += data[4 * ((y * Over + v) * w + x * Over + u) + c];
            small[4 * (y * width + x) + c] = (byte)((sum + Over * Over / 2) / (Over * Over));
        }
        var bitmap = BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, small, width * 4);
        bitmap.Freeze();
        return bitmap;
    }

    public static double RenderScale(double scale) => scale * Over;

    private static (byte[] Data, int Width, int Height) Pixels(BitmapSource source)
    {
        var bgra = new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);
        var data = new byte[bgra.PixelWidth * bgra.PixelHeight * 4];
        bgra.CopyPixels(data, bgra.PixelWidth * 4, 0);
        return (data, bgra.PixelWidth, bgra.PixelHeight);
    }

    /// <summary>The part of the inked pixels that differ clearly after softening over 3×3; a picture of both and the differences goes to <paramref name="png"/>.</summary>
    public static double Compare(BitmapSource a, BitmapSource b, string? png, int tolerance = 40)
    {
        var (pa, w, h) = Pixels(a);
        var (pb, w2, h2) = Pixels(b);
        int width = Math.Min(w, w2), height = Math.Min(h, h2);
        var marks = new byte[width * height * 4];
        int ink = 0, wrong = 0;
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++)
        {
            int m = 4 * (y * width + x), far = 0;
            var blank = true;
            for (var c = 0; c < 3; c++)
            {
                int first = Soft(pa, w, width, height, x, y, c), second = Soft(pb, w2, width, height, x, y, c);
                far = Math.Max(far, Math.Abs(first - second));
                blank &= first >= 247 && second >= 247;
            }
            var bad = far > tolerance;
            if (!blank) ink++;
            if (bad) wrong++;
            var at = 4 * (y * w + x);
            for (var c = 0; c < 3; c++) marks[m + c] = bad ? (byte)(c == 2 ? 255 : 0) : (byte)(255 - (255 - pa[at + c]) / 3);
            marks[m + 3] = 255;
        }
        if (png is not null) Save(png, a, b, BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, marks, width * 4));
        return ink == 0 ? 0 : (double)wrong / ink;
    }

    private static int Soft(byte[] p, int stride, int width, int height, int x, int y, int channel)
    {
        int sum = 0, count = 0;
        for (var v = Math.Max(0, y - 1); v <= Math.Min(height - 1, y + 1); v++)
        for (var u = Math.Max(0, x - 1); u <= Math.Min(width - 1, x + 1); u++)
        {
            sum += p[4 * (v * stride + u) + channel];
            count++;
        }
        return sum / count;
    }

    public static void Save(string path, params BitmapSource[] pictures)
    {
        var visual = new DrawingVisual();
        int width = pictures.Sum(p => p.PixelWidth) + 8 * (pictures.Length - 1), height = pictures.Max(p => p.PixelHeight);
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.Gray, null, new Rect(0, 0, width, height));
            double x = 0;
            foreach (var p in pictures)
            {
                dc.DrawImage(p, new Rect(x, 0, p.PixelWidth, p.PixelHeight));
                x += p.PixelWidth + 8;
            }
        }
        var all = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        all.Render(visual);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(all));
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        using var stream = File.Create(path);
        encoder.Save(stream);
    }
}
