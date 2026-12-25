using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace BetterNotepad.Office.Wpf.Printing;

using Drawing = System.Windows.Media.Drawing;

/// <summary>Gradients (PDF shadings) and tiled brushes, painted into the area that is clipped already.</summary>
internal sealed partial class PdfPainter
{
    /// <summary>Paints <paramref name="bounds"/> with any brush; the caller has saved the state and set the clip.</summary>
    private void Paint(PdfStreamBuilder to, Brush brush, Rect bounds, Matrix ctm, double alpha)
    {
        alpha *= Math.Clamp(brush.Opacity, 0, 1);
        if (alpha <= 0 || bounds.IsEmpty) return;
        switch (brush)
        {
            case SolidColorBrush solid:
                Solid(to, solid.Color, bounds, alpha);
                break;
            case GradientBrush gradient:
                Gradient(to, gradient, bounds, alpha);
                break;
            case TileBrush tile and (ImageBrush or DrawingBrush):
                if (!Tiles(to, tile, bounds, ctm, alpha)) RasterBrush(to, brush, bounds, ctm, alpha);
                break;
            default:
                RasterBrush(to, brush, bounds, ctm, alpha);
                break;
        }
    }

    private void Solid(PdfStreamBuilder to, Color color, Rect bounds, double alpha)
    {
        Alpha(to, alpha * color.A / 255);
        to.Op($"{Rgb(color)} rg");
        to.Rect(bounds);
        to.Op("f");
    }

    private void RasterBrush(PdfStreamBuilder to, Brush brush, Rect bounds, Matrix ctm, double alpha)
    {
        var copy = brush.CloneCurrentValue();
        copy.Opacity = 1;
        Raster(to, new GeometryDrawing(copy, null, new RectangleGeometry(bounds)), ctm, alpha);
    }

    /// <summary>Brush coordinates → drawing coordinates.</summary>
    private static Matrix BrushSpace(Brush brush, BrushMappingMode mode, Rect bounds)
    {
        var unit = new Matrix(bounds.Width, 0, 0, bounds.Height, bounds.X, bounds.Y);
        var relative = brush.RelativeTransform?.Value ?? Matrix.Identity;
        var m = relative * unit;
        if (mode == BrushMappingMode.Absolute && unit.HasInverse)
        {
            var back = unit;
            back.Invert();
            m = back * m;
        }
        else if (mode == BrushMappingMode.Absolute) m = Matrix.Identity;
        return m * (brush.Transform?.Value ?? Matrix.Identity);
    }

    private void Gradient(PdfStreamBuilder to, GradientBrush brush, Rect bounds, double alpha)
    {
        var stops = Stops(brush);
        if (stops.Count == 0) return;
        // a linear gradient's points are placed in the box first and its stripes are square to them there (not sheared with the box)
        var space = BrushSpace(brush, brush is LinearGradientBrush ? BrushMappingMode.Absolute : brush.MappingMode, bounds);
        Point start = default, end = default;
        var radial = brush is RadialGradientBrush;
        double fx = 0, fy = 0;
        if (brush is RadialGradientBrush r)
        {
            space = new Matrix(Math.Abs(r.RadiusX), 0, 0, Math.Abs(r.RadiusY), r.Center.X, r.Center.Y) * space;
            fx = r.RadiusX != 0 ? (r.GradientOrigin.X - r.Center.X) / Math.Abs(r.RadiusX) : 0;
            fy = r.RadiusY != 0 ? (r.GradientOrigin.Y - r.Center.Y) / Math.Abs(r.RadiusY) : 0;
            var length = Math.Sqrt(fx * fx + fy * fy);
            if (length > 0.99) (fx, fy) = (fx * 0.99 / length, fy * 0.99 / length);
        }
        else if (brush is LinearGradientBrush l)
        {
            (start, end) = (l.StartPoint, l.EndPoint);
            if (l.MappingMode == BrushMappingMode.RelativeToBoundingBox)
            {
                Point InBox(Point p) => new(bounds.X + p.X * bounds.Width, bounds.Y + p.Y * bounds.Height);
                (start, end) = (InBox(start), InBox(end));
            }
        }
        var direction = end - start;
        if (stops.Count == 1 || !space.HasInverse || !radial && direction.LengthSquared < 1e-12)
        {
            Solid(to, stops[^1].Color, bounds, alpha);
            return;
        }

        // the part of the gradient the area needs, for the repeating kinds
        double low = 0, high = 1;
        if (brush.SpreadMethod != GradientSpreadMethod.Pad)
        {
            var inverse = space;
            inverse.Invert();
            Point[] corners = [bounds.TopLeft, bounds.TopRight, bounds.BottomLeft, bounds.BottomRight];
            var ts = corners.Select(inverse.Transform).Select(p => radial
                ? (p - new Point(fx, fy)).Length / (1 - Math.Sqrt(fx * fx + fy * fy))
                : Vector.Multiply(p - start, direction) / direction.LengthSquared).ToList();
            low = radial ? 0 : Math.Clamp(Math.Floor(ts.Min()), -100, 0);
            high = Math.Clamp(Math.Ceiling(ts.Max()), 1, 100);
        }
        var segments = Segments(stops, brush.SpreadMethod, (int)low, (int)high);

        string coords;
        if (radial) coords = $"{PdfFile.N6(fx)} {PdfFile.N6(fy)} 0 {PdfFile.N6(fx * (1 - high))} {PdfFile.N6(fy * (1 - high))} {PdfFile.N6(high)}";
        else
        {
            var a = start + direction * low;
            var b = start + direction * high;
            coords = $"{PdfFile.N6(a.X)} {PdfFile.N6(a.Y)} {PdfFile.N6(b.X)} {PdfFile.N6(b.Y)}";
        }
        var type = radial ? 3 : 2;
        int Shading(string colorSpace, Func<Color, string> components) =>
            file.Object($"<</ShadingType {type}/ColorSpace/{colorSpace}/Coords[{coords}]/Function {Function(segments, low, high, components)} 0 R/Extend[true true]>>");

        if (stops.Any(s => s.Color.A != 255))
        {
            var mask = new PdfStreamBuilder();
            mask.Concat(space);
            mask.Shade(Shading("DeviceGray", c => PdfFile.N(c.A / 255.0)));
            var area = bounds;
            area.Inflate(1, 1);
            var form = Form(mask, area, "/Group<</S/Transparency/CS/DeviceGray>>");
            to.State(file.Object($"<</Type/ExtGState/SMask<</Type/Mask/S/Luminosity/G {form} 0 R>>>>"));
        }
        Alpha(to, alpha);
        to.Concat(space);
        to.Shade(Shading("DeviceRGB", Rgb));
    }

    /// <summary>The stops from 0 to 1, in order, with one at each end.</summary>
    private static List<(double At, Color Color)> Stops(GradientBrush brush)
    {
        var all = brush.GradientStops.OrderBy(s => s.Offset).Select(s => (At: s.Offset, s.Color)).ToList();
        if (all.Count < 2) return all;
        Color At(double t)
        {
            if (t <= all[0].At) return all[0].Color;
            for (var i = 1; i < all.Count; i++)
                if (t <= all[i].At) return Mix(all[i - 1].Color, all[i].Color, (t - all[i - 1].At) / Math.Max(1e-12, all[i].At - all[i - 1].At), false);
            return all[^1].Color;
        }
        var result = new List<(double, Color)> { (0, At(0)) };
        result.AddRange(all.Where(s => s.At is > 0 and < 1));
        result.Add((1, At(1)));
        if (brush.ColorInterpolationMode != ColorInterpolationMode.ScRgbLinearInterpolation) return result;
        var fine = new List<(double, Color)> { result[0] };
        for (var i = 1; i < result.Count; i++)
            for (var k = 1; k <= 8; k++)
                fine.Add((result[i - 1].Item1 + (result[i].Item1 - result[i - 1].Item1) * k / 8, Mix(result[i - 1].Item2, result[i].Item2, k / 8.0, true)));
        return fine;
    }

    private static Color Mix(Color a, Color b, double t, bool linear)
    {
        byte Part(byte x, byte y)
        {
            if (!linear) return (byte)Math.Round(x + (y - x) * t);
            static double In(byte v) => v <= 10 ? v / 255.0 / 12.92 : Math.Pow((v / 255.0 + 0.055) / 1.055, 2.4);
            var value = In(x) + (In(y) - In(x)) * t;
            return (byte)Math.Round(255 * (value <= 0.0031308 ? value * 12.92 : 1.055 * Math.Pow(value, 1 / 2.4) - 0.055));
        }
        return Color.FromArgb((byte)Math.Round(a.A + (b.A - a.A) * t), Part(a.R, b.R), Part(a.G, b.G), Part(a.B, b.B));
    }

    private static List<(double From, Color A, double To, Color B)> Segments(List<(double At, Color Color)> stops, GradientSpreadMethod spread, int low, int high)
    {
        var result = new List<(double, Color, double, Color)>();
        for (var period = low; period < high; period++)
        {
            var mirrored = spread == GradientSpreadMethod.Reflect && (period & 1) != 0;
            for (var i = 1; i < stops.Count; i++)
            {
                var (a, b) = mirrored ? (stops[stops.Count - i], stops[stops.Count - i - 1]) : (stops[i - 1], stops[i]);
                double from = mirrored ? 1 - a.At : a.At, until = mirrored ? 1 - b.At : b.At;
                result.Add((period + from, a.Color, period + until, b.Color));
            }
        }
        return result;
    }

    /// <summary>The colors along [low, high] as a PDF function over 0…1.</summary>
    private int Function(List<(double From, Color A, double To, Color B)> segments, double low, double high, Func<Color, string> components)
    {
        string Piece((double From, Color A, double To, Color B) s) => $"<</FunctionType 2/Domain[0 1]/N 1/C0[{components(s.A)}]/C1[{components(s.B)}]>>";
        if (segments.Count == 1) return file.Object(Piece(segments[0]));
        var bounds = string.Join(' ', segments.Skip(1).Select(s => PdfFile.N6((s.From - low) / (high - low))));
        var encode = string.Join(' ', Enumerable.Repeat("0 1", segments.Count));
        return file.Object($"<</FunctionType 3/Domain[0 1]/Functions[{string.Concat(segments.Select(Piece))}]/Bounds[{bounds}]/Encode[{encode}]>>");
    }

    private bool Tiles(PdfStreamBuilder to, TileBrush brush, Rect bounds, Matrix ctm, double alpha)
    {
        Drawing content;
        Rect natural;
        if (brush is ImageBrush { ImageSource: { } source } && source.Width > 0 && source.Height > 0)
        {
            natural = new Rect(0, 0, source.Width, source.Height);
            content = new ImageDrawing(source, natural);
        }
        else if (brush is DrawingBrush { Drawing: { } drawing } && !drawing.Bounds.IsEmpty)
        {
            content = drawing;
            natural = drawing.Bounds;
        }
        else return true; // nothing to paint

        var view = brush.Viewbox;
        if (view.IsEmpty || view.Width <= 0 || view.Height <= 0) return true;
        if (brush.ViewboxUnits == BrushMappingMode.RelativeToBoundingBox)
            view = new Rect(natural.X + view.X * natural.Width, natural.Y + view.Y * natural.Height, view.Width * natural.Width, view.Height * natural.Height);
        var port = brush.Viewport;
        if (brush.ViewportUnits == BrushMappingMode.RelativeToBoundingBox)
            port = new Rect(bounds.X + port.X * bounds.Width, bounds.Y + port.Y * bounds.Height, port.Width * bounds.Width, port.Height * bounds.Height);
        if (port.IsEmpty || port.Width <= 0 || port.Height <= 0 || view.Width <= 0 || view.Height <= 0) return true;

        double sx = port.Width / view.Width, sy = port.Height / view.Height;
        if (brush.Stretch == Stretch.None) sx = sy = 1;
        else if (brush.Stretch == Stretch.Uniform) sx = sy = Math.Min(sx, sy);
        else if (brush.Stretch == Stretch.UniformToFill) sx = sy = Math.Max(sx, sy);
        var ax = brush.AlignmentX switch { AlignmentX.Left => 0, AlignmentX.Right => 1, _ => 0.5 };
        var ay = brush.AlignmentY switch { AlignmentY.Top => 0, AlignmentY.Bottom => 1, _ => 0.5 };
        var fit = new Matrix(sx, 0, 0, sy, port.X + (port.Width - view.Width * sx) * ax - view.X * sx, port.Y + (port.Height - view.Height * sy) * ay - view.Y * sy);

        var space = BrushSpace(brush, BrushMappingMode.Absolute, bounds);
        if (!space.HasInverse) return true;
        int left = 0, right = 0, top = 0, bottom = 0;
        if (brush.TileMode != TileMode.None)
        {
            var inverse = space;
            inverse.Invert();
            var area = bounds;
            area.Transform(inverse);
            double l = Math.Floor((area.Left - port.X) / port.Width), r = Math.Ceiling((area.Right - port.X) / port.Width) - 1;
            double t = Math.Floor((area.Top - port.Y) / port.Height), b = Math.Ceiling((area.Bottom - port.Y) / port.Height) - 1;
            if ((r - l + 1) * (b - t + 1) > 4000) return false;
            (left, right, top, bottom) = ((int)l, (int)r, (int)t, (int)b);
        }

        var tile = new PdfStreamBuilder();
        tile.Save();
        tile.Rect(port);
        tile.Op("W n");
        tile.Concat(fit);
        Draw(tile, content, fit * space * ctm);
        tile.Restore();
        var id = Form(tile, port, alpha < 0.9995 ? "/Group<</S/Transparency>>" : "");

        to.Concat(space);
        Alpha(to, alpha);
        var flipX = brush.TileMode is TileMode.FlipX or TileMode.FlipXY;
        var flipY = brush.TileMode is TileMode.FlipY or TileMode.FlipXY;
        for (var j = top; j <= bottom; j++)
        for (var i = left; i <= right; i++)
        {
            bool mx = flipX && (i & 1) != 0, my = flipY && (j & 1) != 0;
            to.Save();
            to.Concat(new Matrix(mx ? -1 : 1, 0, 0, my ? -1 : 1,
                mx ? 2 * port.X + (i + 1) * port.Width : i * port.Width,
                my ? 2 * port.Y + (j + 1) * port.Height : j * port.Height));
            to.Do(id);
            to.Restore();
        }
        return true;
    }
}
