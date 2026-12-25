using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>The picture a film or sound has on the slide until it plays: a dark sheet with a triangle, a speaker.</summary>
internal static class MediaPoster
{
    public static ImageData Make(bool video)
    {
        var (w, h) = video ? (960, 540) : (192, 192);
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
            if (video)
            {
                dc.DrawRectangle(new LinearGradientBrush(Color.FromRgb(0x2A, 0x2F, 0x3C), Color.FromRgb(0x12, 0x15, 0x1C), 90), null, new Rect(0, 0, w, h));
                dc.DrawEllipse(new SolidColorBrush(Color.FromArgb(0x38, 255, 255, 255)), new Pen(Brushes.White, 5), new Point(w / 2.0, h / 2.0), 70, 70);
                dc.DrawGeometry(Brushes.White, null, Geometry.Parse("M455 232 L455 308 L522 270 Z"));
            }
            else
            {
                dc.DrawRoundedRectangle(new SolidColorBrush(Color.FromRgb(0x2A, 0x2F, 0x3C)), null, new Rect(0, 0, w, h), 40, 40);
                dc.DrawGeometry(Brushes.White, null, Geometry.Parse("M42 78 H70 L102 50 V142 L70 114 H42 Z"));
                dc.DrawGeometry(null, new Pen(Brushes.White, 9) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round }, Geometry.Parse("M120 74 A32 32 0 0 1 120 118 M136 56 A56 56 0 0 1 136 136"));
            }
        var b = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        return new ImageData(PictureFile.Png(b), ".png") { Size = video ? (480, 270) : (48, 48) };
    }
}
