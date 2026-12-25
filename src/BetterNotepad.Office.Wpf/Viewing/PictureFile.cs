using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>A picture ready to go into a document: a format Office knows, its size in points.</summary>
internal sealed record PictureFile(byte[] Bytes, string Extension, string ContentType, double Width, double Height)
{
    private const double MostDpi = 300;

    /// <summary>
    /// Takes the file as it is when Office can hold it; anything else Windows can decode (webp, heic…) becomes a PNG. Null = not a picture.
    /// </summary>
    public static PictureFile? Prepare(byte[] bytes)
    {
        if (Known(bytes) is { } k) return k.Extension == ".jpg" ? k.Upright() : k;
        try
        {
            using var s = new MemoryStream(bytes);
            var frame = BitmapDecoder.Create(s, BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.OnLoad).Frames[0];
            return Known(Png(frame));
        }
        catch (Exception ex) when (ex is NotSupportedException or FileFormatException or IOException or ArgumentException or OverflowException or System.Runtime.InteropServices.COMException)
        {
            return null;
        }
    }

    /// <summary>Phones store photos lying on their side and only note how to turn them: the pixels are turned, so every program shows them right.</summary>
    private PictureFile Upright()
    {
        try
        {
            using var s = new MemoryStream(Bytes);
            var frame = BitmapDecoder.Create(s, BitmapCreateOptions.IgnoreColorProfile | BitmapCreateOptions.DelayCreation, BitmapCacheOption.None).Frames[0];
            if (frame.Metadata is not BitmapMetadata m || m.GetQuery("/app1/ifd/{ushort=274}") is not ushort turn || turn is < 2 or > 8) return this;
            var angle = turn switch { 3 or 4 => 180, 5 or 6 => 90, 7 or 8 => 270, _ => 0 };
            var matrix = Matrix.Identity;
            if (turn is 2 or 4 or 5 or 7) matrix.Scale(-1, 1);
            matrix.Rotate(angle);
            var e = new JpegBitmapEncoder { QualityLevel = 93 };
            e.Frames.Add(BitmapFrame.Create(new TransformedBitmap(frame, new MatrixTransform(matrix))));
            using var to = new MemoryStream();
            e.Save(to);
            return Known(to.ToArray()) is { } k ? turn >= 5 ? k with { Width = Height, Height = Width } : k with { Width = Width, Height = Height } : this;
        }
        catch (Exception ex) when (ex is NotSupportedException or FileFormatException or IOException or ArgumentException or InvalidOperationException or OverflowException or System.Runtime.InteropServices.COMException)
        {
            return this;
        }
    }

    private static PictureFile? Known(byte[] bytes) => ImageInfo.Read(bytes) is { } i && i.Points is { Width: > 0, Height: > 0 } p ? new PictureFile(bytes, i.Extension, i.ContentType, p.Width, p.Height) : null;

    public static byte[] Png(BitmapSource picture)
    {
        var e = new PngBitmapEncoder();
        e.Frames.Add(BitmapFrame.Create(picture));
        using var s = new MemoryStream();
        e.Save(s);
        return s.ToArray();
    }

    public static BitmapSource? Decode(byte[] bytes, int width = 0)
    {
        try
        {
            using var s = new Drawing.LentStream(bytes);
            var b = new BitmapImage();
            b.BeginInit();
            b.CacheOption = BitmapCacheOption.OnLoad;
            b.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
            if (width > 0) b.DecodePixelWidth = width;
            b.StreamSource = s;
            b.EndInit();
            b.Freeze();
            return b;
        }
        catch (Exception ex) when (ex is NotSupportedException or FileFormatException or IOException or ArgumentException or OverflowException or System.Runtime.InteropServices.COMException)
        {
            return null;
        }
    }

    /// <summary>The picture with at most 300 pixels per inch at the size it is shown; itself when it is not larger or would not get smaller.</summary>
    public PictureFile Shrunk(double shownWidth)
    {
        if (Extension is not (".png" or ".jpg" or ".jpeg" or ".bmp") || Decode(Bytes) is not { } b) return this;
        var most = (int)Math.Ceiling(shownWidth / 72 * MostDpi);
        if (most <= 0 || b.PixelWidth <= most * 1.15) return this;
        var by = (double)most / b.PixelWidth;
        var small = new TransformedBitmap(b, new ScaleTransform(by, by));
        BitmapEncoder e = Extension is ".jpg" or ".jpeg" ? new JpegBitmapEncoder { QualityLevel = 90 } : new PngBitmapEncoder();
        e.Frames.Add(BitmapFrame.Create(small));
        using var s = new MemoryStream();
        e.Save(s);
        return s.Length < Bytes.Length && Known(s.ToArray()) is { } less ? less with { Width = Width, Height = Height } : this;
    }
}
