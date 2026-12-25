using System.Collections.Concurrent;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Cell backgrounds: plain colors, Excel's dot and stripe patterns, linear and rectangular gradients.</summary>
internal static class FillPainter
{
    /// <summary>One bit per pixel, eight rows of eight (or four rows repeated): 1 = pattern color.</summary>
    private static readonly Dictionary<FillPattern, byte[]> Bits = new()
    {
        [FillPattern.DarkGray] = [0x77, 0xFF, 0xDD, 0xFF], [FillPattern.MediumGray] = [0xAA, 0x55], [FillPattern.LightGray] = [0x88, 0x22], [FillPattern.Gray125] = [0x88, 0x00, 0x22, 0x00],
        [FillPattern.Gray0625] = [0x80, 0x00, 0x08, 0x00], [FillPattern.DarkHorizontal] = [0xFF, 0xFF, 0x00, 0x00], [FillPattern.DarkVertical] = [0xCC],
            [FillPattern.DarkDown] = [0xCC, 0x66, 0x33, 0x99],
        [FillPattern.DarkUp] = [0x33, 0x66, 0xCC, 0x99], [FillPattern.DarkGrid] = [0xCC, 0xCC, 0x33, 0x33], [FillPattern.DarkTrellis] = [0xFF, 0x66, 0xFF, 0x99],
        [FillPattern.LightHorizontal] = [0xFF, 0x00, 0x00, 0x00], [FillPattern.LightVertical] = [0x88], [FillPattern.LightDown] = [0x88, 0x44, 0x22, 0x11],
            [FillPattern.LightUp] = [0x11, 0x22, 0x44, 0x88],
        [FillPattern.LightGrid] = [0xFF, 0x88, 0x88, 0x88], [FillPattern.LightTrellis] = [0x88, 0x55, 0x22, 0x55],
    };

    private static readonly ConcurrentDictionary<(FillPattern, uint, uint, int), Brush> Patterns = new();

    /// <summary>Whether something is drawn at all (then the gridlines around the cell vanish).</summary>
    public static bool Shows(CellFill f, Palette palette) => f.Gradient is not null || f.Pattern switch
    {
        FillPattern.None => false,
        FillPattern.Solid => palette.Resolve(f.Foreground) is not null || f.Foreground.Kind == ColorKind.Auto,
        _ => true,
    };

    public static void Draw(DrawingContext dc, CellFill f, Rect r, Palette palette, SheetInk ink, int unit)
    {
        if (r.Width <= 0 || r.Height <= 0) return;
        if (f.Gradient is { } g)
        {
            Gradient(dc, g, r, palette, ink);
            return;
        }
        var front = palette.Resolve(f.Foreground);
        if (f.Pattern == FillPattern.Solid)
        {
            dc.DrawRectangle(Ink.Brush(front is { } c ? ink.Map(c) : ink.Text), null, r);
            return;
        }
        if (f.Pattern == FillPattern.None) return;
        var back = palette.Resolve(f.Background) is { } b ? ink.Map(b) : ink.Paper;
        dc.DrawRectangle(PatternBrush(f.Pattern, front is { } p ? ink.Map(p) : ink.Text, back, unit), null, r);
    }

    /// <summary>The pattern as a brush for the fill dialog's samples too.</summary>
    public static Brush PatternBrush(FillPattern pattern, Rgba front, Rgba back, int unit) => Patterns.GetOrAdd((pattern, front.Value, back.Value, unit), static k =>
    {
        var bits = Bits[k.Item1];
        var u = k.Item4;
        var pixels = new uint[64 * u * u];
        for (var y = 0; y < 8 * u; y++)
            for (var x = 0; x < 8 * u; x++) pixels[y * 8 * u + x] = (bits[y / u % bits.Length] >> (7 - x / u) & 1) != 0 ? k.Item2 : k.Item3;
        var image = BitmapSource.Create(8 * u, 8 * u, 96, 96, PixelFormats.Bgra32, null, pixels, 32 * u);
        image.Freeze();
        var brush = new ImageBrush(image) { TileMode = TileMode.Tile, Viewport = new Rect(0, 0, 8 * u, 8 * u), ViewportUnits = BrushMappingMode.Absolute, Stretch = Stretch.None };
        RenderOptions.SetBitmapScalingMode(brush, BitmapScalingMode.NearestNeighbor);
        brush.Freeze();
        return brush;
    });

    private static void Gradient(DrawingContext dc, GradientFill g, Rect r, Palette palette, SheetInk ink)
    {
        var stops = new GradientStopCollection();
        foreach (var s in g.Stops) stops.Add(new System.Windows.Media.GradientStop(Ink.ToColor(palette.Resolve(s.Color) is { } c ? ink.Map(c) : ink.Paper), s.Position));
        stops.Freeze();
        if (!g.Path)
        {
            // the angle is meant for a square and squeezed with the cell, so 45° always runs from corner to corner
            var a = g.Degree * Math.PI / 180;
            double x = Math.Cos(a), y = Math.Sin(a), reach = (Math.Abs(x) + Math.Abs(y)) / 2;
            var brush = new LinearGradientBrush(stops, new Point(0.5 - x * reach, 0.5 - y * reach), new Point(0.5 + x * reach, 0.5 + y * reach));
            brush.Freeze();
            dc.DrawRectangle(brush, null, r);
            return;
        }
        // from an inner rectangle (often a point or a corner) out to the four sides
        Rect inner = new(new Point(r.X + r.Width * g.Left, r.Y + r.Height * g.Top), new Point(Math.Max(r.X + r.Width * g.Left, r.Right - r.Width * (1 - g.Right)),
            Math.Max(r.Y + r.Height * g.Top, r.Bottom - r.Height * (1 - g.Bottom))));
        if (stops.Count > 0) dc.DrawRectangle(Ink.Brush(Ink.ToRgba(stops[0].Color)), null, r);
        Side(new Point(inner.Left, 0), new Point(r.Left, 0), inner.TopLeft, r.TopLeft, r.BottomLeft, inner.BottomLeft);
        Side(new Point(inner.Right, 0), new Point(r.Right, 0), inner.TopRight, r.TopRight, r.BottomRight, inner.BottomRight);
        Side(new Point(0, inner.Top), new Point(0, r.Top), inner.TopLeft, r.TopLeft, r.TopRight, inner.TopRight);
        Side(new Point(0, inner.Bottom), new Point(0, r.Bottom), inner.BottomLeft, r.BottomLeft, r.BottomRight, inner.BottomRight);

        void Side(Point from, Point to, params Point[] shape)
        {
            if ((to - from).Length < 0.5) return;
            var brush = new LinearGradientBrush(stops, from, to) { MappingMode = BrushMappingMode.Absolute };
            brush.Freeze();
            var geo = new StreamGeometry();
            using (var c = geo.Open())
            {
                c.BeginFigure(shape[0], true, true);
                c.PolyLineTo(shape[1..], false, false);
            }
            geo.Freeze();
            dc.DrawGeometry(brush, null, geo);
        }
    }
}
