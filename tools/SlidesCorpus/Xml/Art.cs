using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace SlidesCorpus.Xml;

/// <summary>Invented pictures: landscapes made of noise, drawings, logos with transparency, plus the odd binary part.</summary>
public static class Art
{
    private static readonly CultureInfo En = CultureInfo.InvariantCulture;

    private static BitmapSource Render(int w, int h, Action<DrawingContext> draw)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) draw(dc);
        var bmp = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
        bmp.Render(visual);
        return bmp;
    }

    private static byte[] Encode(BitmapEncoder encoder, BitmapSource bmp)
    {
        encoder.Frames.Add(BitmapFrame.Create(bmp));
        using var s = new MemoryStream();
        encoder.Save(s);
        return s.ToArray();
    }

    private static byte[] Png(BitmapSource bmp) => Encode(new PngBitmapEncoder(), bmp);

    private static byte[] Jpeg(BitmapSource bmp, int quality) => Encode(new JpegBitmapEncoder { QualityLevel = quality }, new FormatConvertedBitmap(bmp, PixelFormats.Bgr24, null, 0));

    private static Color Hex(string hex) => (Color)ColorConverter.ConvertFromString("#" + hex);

    private static SolidColorBrush Brush(string hex) => new(Hex(hex));

    private static FormattedText Words(string text, double size, string color, string font = "Segoe UI", bool bold = false, bool italic = false) =>
        new(text, En, FlowDirection.LeftToRight, new Typeface(new FontFamily(font), italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal), size, Brush(color), 1);

    /// <summary>
    /// A photo-like view: sky, sun, mountain ranges and a lake, different for every seed. <paramref name="grain"/> adds noise, which makes
    /// the file as heavy as that of a real camera.
    /// </summary>
    public static byte[] Landscape(int w, int h, int seed, int grain = 0, int quality = 88)
    {
        var random = new Random(seed);
        var phase = Enumerable.Range(0, 60).Select(_ => random.NextDouble() * 6.283).ToArray();
        // Morning, noon, evening or night colors of the sky, and the tint of the land.
        var (top, low, land) = (seed % 4) switch
        {
            0 => (Hex("2B5C9E"), Hex("CFE3F2"), Hex("2F4F3A")), 1 => (Hex("35244F"), Hex("F3A05E"), Hex("2A1F33")), 2 => (Hex("5B8FB9"), Hex("F6E7C8"), Hex("4A5D3A")), _ => (Hex("0E1A33"), Hex("4E6A8F"), Hex("0B141F")),
        };
        var ranges = new double[5][];
        for (var k = 0; k < 5; k++)
        {
            ranges[k] = new double[w];
            for (var x = 0; x < w; x++)
            {
                double u = (double)x / w, y = 0;
                for (var o = 0; o < 9; o++) y += Math.Sin(u * (2.2 + k) * Math.Pow(1.93, o) * 3 + phase[k * 9 + o]) / Math.Pow(1.85, o);
                ranges[k][x] = h * (0.36 + k * 0.075 - y * (0.055 - k * 0.006));
            }
        }
        double water = h * 0.74, sunX = w * (0.2 + 0.6 * phase[50] / 6.283), sunY = h * 0.22, sunR = h * 0.05;
        var stride = w * 3;
        var data = new byte[stride * h];
        Parallel.For(0, h, new ParallelOptions { MaxDegreeOfParallelism = 3 }, y =>
        {
            var noise = new Random(seed * 7919 + y);
            for (var x = 0; x < w; x++)
            {
                double yy = y, dim = 1;
                var xx = x;
                if (y > water)
                {
                    // The lake mirrors what is above it, rippled.
                    yy = water - (y - water) * 1.6;
                    dim = 0.72;
                    xx = Math.Clamp(x + (int)(Math.Sin(y * 90.0 / h + phase[51]) * (y - water) * 0.05), 0, w - 1);
                    if (yy < 0) yy = 0;
                }
                var t = Math.Clamp(yy / (h * 0.6), 0, 1);
                double r = top.R + (low.R - top.R) * t, g = top.G + (low.G - top.G) * t, b = top.B + (low.B - top.B) * t;
                var d = Math.Sqrt((xx - sunX) * (xx - sunX) + (yy - sunY) * (yy - sunY));
                var glow = d < sunR ? 1 : 0.55 * Math.Exp(-(d - sunR) / (h * 0.12));
                r += (255 - r) * glow; g += (246 - g) * glow; b += (214 - b) * glow;
                for (var k = 0; k < 5; k++)
                {
                    if (yy < ranges[k][xx]) continue;
                    // Far ranges take the color of the air.
                    var near = 0.35 + k * 0.16;
                    var shade = 1 - 0.25 * Math.Min(1, (yy - ranges[k][xx]) / (h * 0.12));
                    r = (land.R * near + low.R * (1 - near)) * shade; g = (land.G * near + low.G * (1 - near)) * shade; b = (land.B * near + low.B * (1 - near)) * shade;
                }
                var n = grain == 0 ? 0 : noise.Next(-grain, grain + 1);
                var at = y * stride + x * 3;
                data[at] = (byte)Math.Clamp(b * dim + n, 0, 255);
                data[at + 1] = (byte)Math.Clamp(g * dim + n * 0.8, 0, 255);
                data[at + 2] = (byte)Math.Clamp(r * dim + n, 0, 255);
            }
        });
        return Encode(new JpegBitmapEncoder { QualityLevel = quality }, BitmapSource.Create(w, h, 300, 300, PixelFormats.Bgr24, null, data, stride));
    }

    /// <summary>A round badge with letters on a transparent ground.</summary>
    public static byte[] Logo(string letters, string color, int size = 400) => Png(Render(size, size, dc =>
    {
        var c = new Point(size / 2.0, size / 2.0);
        dc.DrawEllipse(new LinearGradientBrush(Hex(color), Color.Multiply(Hex(color), 0.6f) with { A = 255 }, 60), null, c, size * 0.48, size * 0.48);
        dc.DrawEllipse(null, new Pen(Brushes.White, size * 0.025), c, size * 0.41, size * 0.41);
        dc.DrawEllipse(new SolidColorBrush(Color.FromArgb(60, 255, 255, 255)), null, new Point(size * 0.38, size * 0.3), size * 0.2, size * 0.12);
        var t = Words(letters, size * (letters.Length > 2 ? 0.27 : 0.36), "FFFFFF", bold: true);
        dc.DrawText(t, new Point(c.X - t.Width / 2, c.Y - t.Height / 2));
    }));

    /// <summary>A glow fading out to nothing, to see whether partial transparency survives.</summary>
    public static byte[] Glow(int w, int h, string color) => Png(Render(w, h, dc =>
    {
        dc.DrawRectangle(new RadialGradientBrush(Hex(color), Hex(color) with { A = 0 }), null, new Rect(0, 0, w, h));
        for (var i = 0; i < 6; i++) dc.DrawEllipse(null, new Pen(new SolidColorBrush(Hex(color) with { A = (byte)(200 - i * 32) }), 3), new Point(w / 2.0, h / 2.0), w * 0.06 * (i + 1), h * 0.06 * (i + 1));
    }));

    /// <summary>A drawn city at dusk.</summary>
    public static byte[] City(int w, int h, int seed) => Png(Render(w, h, dc =>
    {
        var random = new Random(seed);
        dc.DrawRectangle(new LinearGradientBrush(Hex("1F3B63"), Hex("F2B488"), 90), null, new Rect(0, 0, w, h));
        for (var layer = 0; layer < 3; layer++)
        {
            var color = new[] { "6B6F8F", "3E4568", "1B2140" }[layer];
            for (var x = -20.0; x < w;)
            {
                double bw = w * (0.04 + random.NextDouble() * 0.05), bh = h * (0.3 + 0.12 * (2 - layer) + random.NextDouble() * 0.22);
                dc.DrawRectangle(Brush(color), null, new Rect(x, h - bh, bw, bh));
                if (layer == 2)
                    for (var wy = h - bh + 10; wy < h - 12; wy += 14)
                        for (var wx = x + 6; wx < x + bw - 8; wx += 11)
                            if (random.NextDouble() < 0.45) dc.DrawRectangle(Brush("FFD98A"), null, new Rect(wx, wy, 5, 7));
                x += bw + w * 0.004 * random.Next(0, 4);
            }
        }
    }));

    /// <summary>A sketch of a measuring device: board, sensors and wires, labelled.</summary>
    public static byte[] Device(int w, int h, bool pl) => Png(Render(w, h, dc =>
    {
        dc.DrawRectangle(Brush("F4F6F8"), null, new Rect(0, 0, w, h));
        dc.PushTransform(new ScaleTransform(w / 800.0, h / 500.0));
        dc.DrawRoundedRectangle(Brush("1D6B4F"), new Pen(Brush("0F3D2D"), 4), new Rect(230, 120, 340, 250), 14, 14);
        dc.DrawRectangle(Brush("22262B"), null, new Rect(340, 190, 120, 110));
        for (var i = 0; i < 9; i++) { dc.DrawRectangle(Brush("C9CED3"), null, new Rect(346 + i * 12, 180, 6, 10)); dc.DrawRectangle(Brush("C9CED3"), null, new Rect(346 + i * 12, 300, 6, 10)); }
        dc.DrawText(Words("MCU", 26, "FFFFFF", bold: true), new Point(370, 226));
        string[] colors = ["C0392B", "2471A3", "D4AC0D"], names = pl ? ["czujnik temperatury", "czujnik drgań", "zasilanie"] : ["temperature sensor", "vibration sensor", "power supply"];
        for (var i = 0; i < 3; i++)
        {
            var y = 90 + i * 140;
            dc.DrawRoundedRectangle(Brush("FFFFFF"), new Pen(Brush(colors[i]), 4), new Rect(30, y, 130, 70), 10, 10);
            var t = Words(names[i], 13, "22262B");
            dc.DrawText(t, new Point(95 - t.Width / 2, y + 26));
            var g = new StreamGeometry();
            using (var c = g.Open()) { c.BeginFigure(new Point(160, y + 35), false, false); c.BezierTo(new Point(210, y + 35), new Point(190, 170 + i * 60), new Point(232, 170 + i * 60), true, true); }
            dc.DrawGeometry(null, new Pen(Brush(colors[i]), 5), g);
        }
        dc.DrawLine(new Pen(Brush("22262B"), 6), new Point(620, 150), new Point(620, 330));
        dc.DrawLine(new Pen(Brush("22262B"), 6), new Point(570, 330), new Point(622, 330));
        for (var i = 0; i < 3; i++) dc.DrawEllipse(null, new Pen(Brush("7F8C8D"), 3), new Point(620, 150), 22 + i * 18, 22 + i * 18);
        dc.DrawText(Words("2.4 GHz", 18, "22262B"), new Point(660, 220));
        dc.Pop();
    }));

    /// <summary>A small pattern for tiled fills.</summary>
    public static byte[] Tile(string a, string b, int size = 64) => Png(Render(size, size, dc =>
    {
        dc.DrawRectangle(Brush(a), null, new Rect(0, 0, size, size));
        dc.DrawRectangle(Brush(b), null, new Rect(0, 0, size / 2.0, size / 2.0));
        dc.DrawEllipse(Brush(b), null, new Point(size * 0.75, size * 0.75), size * 0.18, size * 0.18);
    }));

    /// <summary>A photo-like portrait stand-in: a figure on a soft ground.</summary>
    public static byte[] Person(string ground, string clothes, int size = 600) => Jpeg(Render(size, size * 5 / 4, dc =>
    {
        double h = size * 1.25;
        dc.DrawRectangle(new RadialGradientBrush(Colors.White, Hex(ground)), null, new Rect(0, 0, size, h));
        dc.DrawEllipse(Brush(clothes), null, new Point(size * 0.5, h * 1.02), size * 0.4, h * 0.36);
        dc.DrawEllipse(Brush("5A4030"), null, new Point(size * 0.5, h * 0.36), size * 0.2, h * 0.2);
        dc.DrawEllipse(Brush("E8C4A2"), null, new Point(size * 0.5, h * 0.4), size * 0.17, h * 0.18);
    }), 90);

    /// <summary>What programs without equations show in place of one.</summary>
    public static byte[] FormulaPicture(string text, double w, double h, double size) => Png(Render((int)(w * 2), (int)(h * 2), dc =>
    {
        var t = Words(text, size * 2 * 96 / 72 * 0.75, "000000", "Cambria Math", italic: true);
        dc.DrawText(t, new Point(Math.Max(0, w - t.Width / 2), Math.Max(0, h - t.Height / 2)));
    }));

    public static byte[] Svg(string kind, string color) => Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 96 96\">" + kind switch
    {
        "leaf" => $"<path fill=\"#{color}\" d=\"M80 12C40 12 14 32 14 62c0 8 3 14 6 18 8-24 22-38 42-46-16 12-28 28-32 50 34 6 54-20 50-72z\"/>",
        "chart" => $"<g fill=\"#{color}\"><rect x=\"12\" y=\"52\" width=\"16\" height=\"32\" rx=\"2\"/><rect x=\"40\" y=\"32\" width=\"16\" height=\"52\" rx=\"2\"/><rect x=\"68\" y=\"12\" width=\"16\" height=\"72\" rx=\"2\"/></g>",
        _ => $"<circle cx=\"48\" cy=\"48\" r=\"36\" fill=\"none\" stroke=\"#{color}\" stroke-width=\"8\"/><path d=\"M48 26v24l16 10\" fill=\"none\" stroke=\"#{color}\" stroke-width=\"8\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/>",
    } + "</svg>");

    /// <summary>The picture that stands in for <see cref="Svg"/> in older programs.</summary>
    public static byte[] SvgStandIn(string kind, string color) => Png(Render(384, 384, dc =>
    {
        dc.PushTransform(new ScaleTransform(4, 4));
        switch (kind)
        {
            case "leaf": dc.DrawGeometry(Brush(color), null, Geometry.Parse("M80,12 C40,12 14,32 14,62 c0,8 3,14 6,18 8,-24 22,-38 42,-46 -16,12 -28,28 -32,50 34,6 54,-20 50,-72 z")); break;
            case "chart": foreach (var (x, y) in new[] { (12, 52), (40, 32), (68, 12) }) dc.DrawRoundedRectangle(Brush(color), null, new Rect(x, y, 16, 84 - y), 2, 2); break;
            default:
                var pen = new Pen(Brush(color), 8) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round, LineJoin = PenLineJoin.Round };
                dc.DrawEllipse(null, pen, new Point(48, 48), 36, 36);
                dc.DrawGeometry(null, pen, Geometry.Parse("M48,26 v24 l16,10"));
                break;
        }
        dc.Pop();
    }));

    /// <summary>The still picture of a film or sound.</summary>
    public static byte[] Poster(string text, string color, int w = 640, int h = 360) => Png(Render(w, h, dc =>
    {
        dc.DrawRectangle(new LinearGradientBrush(Hex(color), Colors.Black, 45), null, new Rect(0, 0, w, h));
        dc.DrawEllipse(new SolidColorBrush(Color.FromArgb(200, 255, 255, 255)), null, new Point(w / 2.0, h / 2.0), h * 0.14, h * 0.14);
        dc.DrawGeometry(Brush("202020"), null, Geometry.Parse(string.Create(En, $"M{w / 2.0 - h * 0.04},{h / 2.0 - h * 0.07} L{w / 2.0 + h * 0.08},{h / 2.0} L{w / 2.0 - h * 0.04},{h / 2.0 + h * 0.07} Z")));
        dc.DrawText(Words(text, h * 0.07, "FFFFFF"), new Point(16, h * 0.86));
    }));

    /// <summary>Stands for a macro project: it is only carried along, never run.</summary>
    public static byte[] DummyVba() => Vba.Empty();
}
