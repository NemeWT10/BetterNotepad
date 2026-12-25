using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using Theme = BetterNotepad.Office.Drawing.Theme;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Pictures of charts and SmartArt for formats that have neither (<see cref="BetterNotepad.Office.Formats.ForeignPictures"/>), made in the
/// converter process: WPF is loaded there only when a document has one of them.
/// </summary>
internal static class OfficePictures
{
    /// <summary>Pixels of the picture for a point of the page: sharp on paper as well.</summary>
    private const double Sharpness = 3;

    private const int MostPixels = 4000;

    /// <summary>A PNG of the drawing, null when it cannot be made.</summary>
    public static byte[]? Paint(OfficePackage package, string part, XElem drawing, double width, double height)
    {
        byte[]? picture = null;
        // WPF wants a thread of its own kind
        var thread = new Thread(() =>
        {
            try
            {
                picture = Draw(package, part, drawing, width, height);
            }
            catch (Exception e) when (e is IOException or InvalidOperationException or ArgumentException or NotSupportedException or OverflowException or System.Runtime.InteropServices.COMException)
            {
                // the document is saved without it, and that is said
            }
        }, 64 << 20);
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        return picture;
    }

    private static byte[]? Draw(OfficePackage package, string part, XElem drawing, double width, double height)
    {
        if (!(width > 0 && height > 0)) return null;
        var scale = Math.Min(Sharpness, MostPixels / Math.Max(width, height));
        var theme = Theme.Load(package, package.MainPart);
        // the frame around the content has a size of its own; the factory wants what is in it
        var content = drawing.Path("a:graphic", "a:graphicData")?.Children.FirstOrDefault() ?? drawing;
        var piece = new DrawingFactory { PixelsPerPoint = scale, DecodeInPlace = true }.Create(content, new Size(width, height), new DrawingScope(package, part, theme) { Text = new DrawingTextLayout(theme) });
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.PushTransform(new ScaleTransform(scale, scale));
            piece.Draw(dc);
        }
        var bitmap = new RenderTargetBitmap(Math.Max(1, (int)Math.Round(width * scale)), Math.Max(1, (int)Math.Round(height * scale)), 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var encoder = new PngBitmapEncoder { Frames = { BitmapFrame.Create(bitmap) } };
        using var file = new MemoryStream();
        encoder.Save(file);
        return file.ToArray();
    }
}
