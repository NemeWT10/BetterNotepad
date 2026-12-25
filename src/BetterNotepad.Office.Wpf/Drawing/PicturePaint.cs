using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>How a picture lies in a box: cropped, stretched or as tiles (a:blipFill). Shared by everything that shows pictures.</summary>
internal static class PicturePaint
{
    /// <summary>The visible part of the picture (fractions; a:srcRect) and where it goes (a:stretch / a:fillRect).</summary>
    public static (Rect View, Rect Place) Placement(XElem blipFill, Rect box)
    {
        var src = blipFill.Child("a:srcRect");
        double l = Of(src, "l"), t = Of(src, "t"), w = Math.Max(1 - l - Of(src, "r"), 0.0001), h = Math.Max(1 - t - Of(src, "b"), 0.0001);
        var into = blipFill.Path("a:stretch", "a:fillRect");
        double il = Of(into, "l"), it = Of(into, "t");
        var place = new Rect(box.X + il * box.Width, box.Y + it * box.Height, Math.Max(box.Width * (1 - il - Of(into, "r")), 0.01), Math.Max(box.Height * (1 - it - Of(into, "b")), 0.01));
        return (new Rect(l, t, w, h), place);

        static double Of(XElem? r, string side) => (r?.Double(side) ?? 0) / 100000;
    }

    /// <summary>The whole picture's place: larger than the box when it is cropped.</summary>
    public static Rect Whole(Rect view, Rect place) =>
        new(place.X - view.X / view.Width * place.Width, place.Y - view.Y / view.Height * place.Height, place.Width / view.Width, place.Height / view.Height);

    /// <summary>A picture as a brush over a box; null while it loads or when there is none.</summary>
    /// <param name="picture">Gives the bitmap for a place of this size in points.</param>
    /// <param name="natural">The size the picture says it has, in points; asked for after the bitmap.</param>
    /// <param name="pixels">Device pixels per point: tiles are then whole pixels large, so that they repeat sharply. 0 = as they are.</param>
    public static Brush? Brush(XElem blipFill, Rect box, Func<double, double, BitmapSource?> picture, Func<Size?> natural, double pixels = 0)
    {
        if (blipFill.Child("a:tile") is { } tile)
        {
            if (picture(box.Width, box.Height) is not { } img) return null;
            var size = natural() ?? new Size(img.PixelWidth * 0.75, img.PixelHeight * 0.75);
            double w = Math.Max(size.Width * (tile.Double("sx") ?? 100000) / 100000, 1), h = Math.Max(size.Height * (tile.Double("sy") ?? 100000) / 100000, 1);
            if (pixels > 0) (w, h) = (Math.Max(Math.Round(w * pixels), 1) / pixels, Math.Max(Math.Round(h * pixels), 1) / pixels);
            var align = tile["algn"] ?? "tl";
            double x = align is "r" or "tr" or "br" ? box.Right - w : align is "t" or "ctr" or "b" ? (box.Width - w) / 2 : 0, y = align.StartsWith('b') ? box.Bottom - h : align is "l" or "ctr" or "r" ? (box.Height - h) / 2 : 0;
            return new ImageBrush(img)
            {
                TileMode = tile["flip"] switch { "x" => TileMode.FlipX, "y" => TileMode.FlipY, "xy" => TileMode.FlipXY, _ => TileMode.Tile }, Stretch = Stretch.Fill, ViewportUnits = BrushMappingMode.Absolute,
                Viewport = new Rect(x + (tile.Double("tx") ?? 0) / Units.EmuPerPoint, y + (tile.Double("ty") ?? 0) / Units.EmuPerPoint, w, h),
            }.Frozen();
        }
        var (view, place) = Placement(blipFill, box);
        if (picture(place.Width / view.Width, place.Height / view.Height) is not { } image) return null;
        return new ImageBrush(image) { Stretch = Stretch.Fill, Viewbox = view, ViewportUnits = BrushMappingMode.Absolute, Viewport = place }.Frozen();
    }

    /// <summary>The part of a picture, or why there is none.</summary>
    public static (string? Part, bool Linked) PartOf(XElem? blip, OfficePackage package, string part)
    {
        if (blip?["r:embed"] is { Length: > 0 } id && package.RelById(part, id) is { } rel)
        {
            if (rel.External) return (null, true); // never fetched
            return package.Exists(rel.Target) ? (rel.Target, false) : (null, false);
        }
        return (null, blip?["r:link"] is { Length: > 0 });
    }
}
