using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Draws pages with WPF and with PDFium from the exported file and compares the two.</summary>
internal static class PdfCheck
{
    /// <summary>Pixels per point of the comparison (144 dpi).</summary>
    public const double Scale = 2;

    /// <summary>Both sides are drawn this much larger and averaged down, which takes away how each rasterizer weighs thin strokes.</summary>
    private const int Over = 2;

    public static string Folder { get; } = Path.Combine(AppContext.BaseDirectory, "printing");

    public static void Sta(Action action)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try { action(); }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Throw(failure);
    }

    public static string Export(string name, IReadOnlyList<PrintPage> pages, PdfExportOptions? options = null)
    {
        Directory.CreateDirectory(Folder);
        var path = Path.Combine(Folder, name + ".pdf");
        PdfWriter.Write(pages, path, options);
        return path;
    }

    public static BitmapSource Draw(PrintPage page)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, page.Width * Scale * Over, page.Height * Scale * Over));
            dc.PushTransform(new ScaleTransform(Scale * Over, Scale * Over));
            page.Draw(dc);
            dc.Pop();
        }
        var bitmap = new RenderTargetBitmap((int)Math.Round(page.Width * Scale) * Over, (int)Math.Round(page.Height * Scale) * Over, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        return Shrink(bitmap);
    }

    private static BitmapSource Shrink(BitmapSource large)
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

    public static BitmapSource Render(string pdf, int page)
    {
        var doc = PdfDocumentHandle.OpenAsync(pdf).GetAwaiter().GetResult();
        try { return Shrink(doc.RenderPageAsync(page, Scale * Over).GetAwaiter().GetResult()); }
        finally { doc.DisposeAsync().AsTask().GetAwaiter().GetResult(); }
    }

    public static string Text(string pdf, int page)
    {
        var doc = PdfDocumentHandle.OpenAsync(pdf).GetAwaiter().GetResult();
        try { return doc.GetPageTextAsync(page).GetAwaiter().GetResult(); }
        finally { doc.DisposeAsync().AsTask().GetAwaiter().GetResult(); }
    }

    /// <summary>
    /// The part of the pixels (of those that are not blank in either picture) that differ clearly after both pictures are
    /// softened over 3×3 pixels. Differences of antialiasing stay below the tolerance, a shift of one pixel does not.
    /// </summary>
    public static double Difference(BitmapSource a, BitmapSource b, string name, int tolerance = 40)
    {
        var (pa, w, h) = Pixels(a);
        var (pb, w2, h2) = Pixels(b);
        Assert.True(Math.Abs(w - w2) <= 1 && Math.Abs(h - h2) <= 1, $"{name}: sizes {w}x{h} and {w2}x{h2}");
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
            marks[m] = bad ? (byte)0 : pa[at];
            marks[m + 1] = bad ? (byte)0 : pa[at + 1];
            marks[m + 2] = bad ? (byte)255 : pa[at + 2];
            marks[m + 3] = 255;
        }
        Save(name, a, b, BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, marks, width * 4));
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

    public static (byte[] Data, int Width, int Height) Pixels(BitmapSource source)
    {
        var bgra = new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);
        var data = new byte[bgra.PixelWidth * bgra.PixelHeight * 4];
        bgra.CopyPixels(data, bgra.PixelWidth * 4, 0);
        return (data, bgra.PixelWidth, bgra.PixelHeight);
    }

    /// <summary>WPF, PDFium and the differences side by side, for looking at.</summary>
    private static void Save(string name, params BitmapSource[] pictures)
    {
        var visual = new DrawingVisual();
        var width = pictures.Sum(p => p.PixelWidth) + 8 * (pictures.Length - 1);
        var height = pictures.Max(p => p.PixelHeight);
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
        Directory.CreateDirectory(Folder);
        using var stream = File.Create(Path.Combine(Folder, name + ".png"));
        encoder.Save(stream);
    }

    /// <summary>Exports one page and returns how much the two renderings differ.</summary>
    public static double Compare(string name, PrintPage page)
    {
        var pdf = Export(name, [page]);
        return Difference(Draw(page), Render(pdf, 0), name);
    }

    public static string Percent(double v) => v.ToString("P2", CultureInfo.InvariantCulture);
}
