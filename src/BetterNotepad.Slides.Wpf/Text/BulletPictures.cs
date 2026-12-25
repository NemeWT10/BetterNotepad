using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Small pictures in and behind text: bullets, letters filled with a picture.</summary>
internal static class BulletPictures
{
    private sealed class Picture(BitmapSource image, double width, double height) : IPiece
    {
        public double Width => width;
        public double Height => height;
        public double Baseline => height;

        public void Draw(DrawingContext dc) => dc.DrawImage(image, new Rect(0, 0, width, height));
    }

    /// <summary>The picture of a bullet, a little higher than the capital letters of the text; null when it cannot be read.</summary>
    public static IPiece? Create(OfficePackage package, PictureBullet bullet, string part, double size)
    {
        if (Load(package, part, bullet.Blip["r:embed"], 96) is not { PixelHeight: > 0 } image) return null;
        var height = size * 0.7;
        return new Picture(image, height * image.PixelWidth / image.PixelHeight, height);
    }

    /// <summary>A picture of the package, decoded on this thread for a place some pixels wide.</summary>
    public static BitmapSource? Load(OfficePackage package, string part, string? relationship, double pixels)
    {
        if (package.RelById(part, relationship) is not { External: false } r || !package.Exists(r.Target)) return null;
        return new PictureStore(package, null) { InPlace = true }.Get(r.Target, PictureEffects.None, pixels, pixels, out _, null);
    }
}
