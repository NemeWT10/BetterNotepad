using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Invented pages that use everything a drawing can hold.</summary>
internal static class SamplePages
{
    public static FormattedText Line(string text, string font, double size, Brush? brush = null, bool bold = false, bool italic = false, FlowDirection flow = FlowDirection.LeftToRight) =>
        new(text, CultureInfo.GetCultureInfo("pl-PL"), flow,
            new Typeface(new FontFamily(font), italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal),
            size, brush ?? Brushes.Black, 1);

    public static GlyphRun Run(string font, string text, double size, Point origin, StyleSimulations simulations = StyleSimulations.None, bool withText = true)
    {
        Assert.True(new Typeface(font).TryGetGlyphTypeface(out var face));
        if (simulations != StyleSimulations.None) face = new GlyphTypeface(face.FontUri, simulations);
        var glyphs = text.Select(c => face.CharacterToGlyphMap[c]).ToList();
        var advances = glyphs.Select(g => face.AdvanceWidths[g] * size).ToList();
        return new GlyphRun(face, 0, false, size, 1f, glyphs, origin, advances, null, withText ? [.. text] : null, null, null, null, null);
    }

    public static PrintPage Text() => new(420, 330, dc =>
    {
        double y = 8;
        void Add(FormattedText t, double x = 12)
        {
            dc.DrawText(t, new Point(x, y));
            y += t.Height + 2;
        }
        Add(Line("Zażółć gęślą jaźń — ZAŻÓŁĆ GĘŚLĄ JAŹŃ, „cudzysłów” 0123456789", "Calibri", 12));
        Add(Line("Office fi fl ffi ffl waffle affinity: ligatures and kerning AVAV To.", "Calibri", 14));
        Add(Line("Times New Roman: the quick brown fox; pchnąć w tę łódź jeża", "Times New Roman", 13, Brushes.DarkBlue));
        Add(Line("Bold, italic and both: Łódź, Kraków, Gdańsk", "Arial", 13, bold: true));
        Add(Line("Italic Cambria: źródło świeżości, 3½ kg, 20 °C, €5", "Cambria", 13, italic: true));
        Add(Line("Bold italic Consolas: if (x != y) { return; }", "Consolas", 11, Brushes.DarkRed, true, true));
        var decorated = Line("Underline, strikethrough and a big 36 pt word", "Segoe UI", 13);
        decorated.SetTextDecorations(TextDecorations.Underline, 0, 9);
        decorated.SetTextDecorations(TextDecorations.Strikethrough, 11, 13);
        Add(decorated);
        Add(Line("Gradient Heading", "Calibri", 34, new LinearGradientBrush(Colors.Crimson, Colors.RoyalBlue, 0), bold: true));
        dc.DrawGlyphRun(Brushes.Black, Run("Calibri", "Simulated bold: Ala ma kota", 16, new Point(12, y + 14), StyleSimulations.BoldSimulation));
        dc.DrawGlyphRun(Brushes.DarkGreen, Run("Calibri", "Simulated italic", 16, new Point(230, y + 14), StyleSimulations.ItalicSimulation));
        y += 22;
        dc.DrawGlyphRun(Brushes.Black, Run("Arial", "Simulated both, no characters", 15, new Point(12, y + 14), StyleSimulations.BoldItalicSimulation, withText: false));
        y += 22;
        Add(Line("שלום עולם — مرحبا بالعالم", "Arial", 15, flow: FlowDirection.RightToLeft), 300);
        Add(Line("Ω ≤ ≥ ∑ ∫ √ → ½ ✓ ★", "Segoe UI Symbol", 14));
    });

    public static PrintPage Shapes() => new(420, 300, dc =>
    {
        var black = new Pen(Brushes.Black, 1);
        dc.DrawRectangle(Brushes.Gold, black, new Rect(10, 10, 80, 50));
        dc.DrawRoundedRectangle(Brushes.LightGreen, new Pen(Brushes.DarkGreen, 3), new Rect(100, 10, 80, 50), 14, 14);
        dc.DrawEllipse(Brushes.SkyBlue, black, new Point(230, 35), 40, 25);
        var arcs = Geometry.Parse("M 290,60 A 30,20 30 0 1 330,20 A 25,25 0 1 0 380,45 L 400,10 Q 410,40 390,70 C 370,90 320,50 290,60 Z");
        dc.DrawGeometry(Brushes.Plum, black, arcs);
        var star = "M 50,75 L 74,148 L 12,103 L 88,103 L 26,148 Z";
        dc.DrawGeometry(Brushes.Tomato, black, Geometry.Parse("F0 " + star));
        dc.PushTransform(new TranslateTransform(90, 0));
        dc.DrawGeometry(Brushes.Tomato, black, Geometry.Parse("F1 " + star));
        dc.Pop();
        double y = 80;
        foreach (var (dash, cap) in new[] { (DashStyles.Dash, PenLineCap.Flat), (DashStyles.Dot, PenLineCap.Flat), (DashStyles.DashDot, PenLineCap.Square), (DashStyles.DashDotDot, PenLineCap.Round) })
        {
            var pen = new Pen(Brushes.Black, 3) { DashStyle = dash, StartLineCap = cap, EndLineCap = cap, DashCap = cap == PenLineCap.Flat ? PenLineCap.Square : cap };
            dc.DrawLine(pen, new Point(200, y), new Point(400, y));
            y += 10;
        }
        dc.DrawLine(new Pen(Brushes.Navy, 6) { DashStyle = DashStyles.Dash, DashCap = PenLineCap.Flat }, new Point(200, y), new Point(400, y));
        dc.DrawLine(new Pen(Brushes.Navy, 8) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Triangle }, new Point(200, y + 14), new Point(400, y + 14));
        var join = "M 0,40 L 25,0 L 50,40";
        var x = 200.0;
        foreach (var j in new[] { PenLineJoin.Miter, PenLineJoin.Bevel, PenLineJoin.Round })
        {
            dc.PushTransform(new TranslateTransform(x, 145));
            dc.DrawGeometry(null, new Pen(Brushes.DarkOrange, 9) { LineJoin = j }, Geometry.Parse(join));
            dc.Pop();
            x += 70;
        }
        // figures with parts that are not stroked, an unfilled figure, a group and a combined geometry
        var figure = new PathFigure { StartPoint = new Point(15, 170), IsClosed = true };
        figure.Segments.Add(new LineSegment(new Point(75, 170), true));
        figure.Segments.Add(new LineSegment(new Point(75, 220), false));
        figure.Segments.Add(new LineSegment(new Point(15, 220), true));
        dc.DrawGeometry(Brushes.Wheat, new Pen(Brushes.Black, 2), new PathGeometry([figure]));
        dc.DrawGeometry(Brushes.Teal, null, new CombinedGeometry(GeometryCombineMode.Xor, new EllipseGeometry(new Point(120, 195), 30, 25), new EllipseGeometry(new Point(150, 195), 30, 25)));
        var group = new GeometryGroup { Transform = new RotateTransform(15, 230, 200) };
        group.Children.Add(new RectangleGeometry(new Rect(200, 205, 60, 40)));
        group.Children.Add(new EllipseGeometry(new Point(230, 225), 15, 12));
        dc.DrawGeometry(Brushes.SlateBlue, black, group);
        dc.DrawRectangle(null, new Pen(new LinearGradientBrush(Colors.Red, Colors.Blue, 0), 7), new Rect(290, 200, 100, 40));
        // hairlines of a table
        var hair = new Pen(Brushes.Gray, 0.5);
        for (var i = 0; i <= 4; i++) dc.DrawLine(hair, new Point(15, 250 + i * 10), new Point(405, 250 + i * 10));
        for (var i = 0; i <= 6; i++) dc.DrawLine(hair, new Point(15 + i * 65, 250), new Point(15 + i * 65, 290));
    });

    public static PrintPage Gradients() => new(420, 300, dc =>
    {
        GradientStopCollection Three() => [new GradientStop(Colors.Red, 0), new GradientStop(Colors.Yellow, 0.5), new GradientStop(Colors.Blue, 1)];
        dc.DrawRectangle(new LinearGradientBrush(Three(), new Point(0, 0), new Point(1, 1)), null, new Rect(10, 10, 120, 70));
        dc.DrawRectangle(new LinearGradientBrush(Three(), new Point(140, 10), new Point(200, 40)) { MappingMode = BrushMappingMode.Absolute }, null, new Rect(140, 10, 120, 70));
        dc.DrawRectangle(new LinearGradientBrush(Colors.Black, Colors.White, new Point(0, 0), new Point(0.3, 0)) { SpreadMethod = GradientSpreadMethod.Reflect }, null, new Rect(270, 10, 140, 30));
        dc.DrawRectangle(new LinearGradientBrush(Colors.Black, Colors.White, new Point(0, 0), new Point(0.3, 0.2)) { SpreadMethod = GradientSpreadMethod.Repeat }, null, new Rect(270, 50, 140, 30));
        dc.DrawEllipse(new RadialGradientBrush(Three()), null, new Point(70, 140), 60, 45);
        dc.DrawRectangle(new RadialGradientBrush(Three()) { GradientOrigin = new Point(0.3, 0.3), Center = new Point(0.5, 0.5), RadiusX = 0.3, RadiusY = 0.3 }, null, new Rect(140, 95, 120, 90));
        dc.DrawRectangle(new RadialGradientBrush(Colors.White, Colors.DarkGreen) { RadiusX = 0.2, RadiusY = 0.3, SpreadMethod = GradientSpreadMethod.Reflect }, null, new Rect(270, 95, 140, 90));
        // transparency in the stops and in the brush
        dc.DrawRectangle(Brushes.Black, null, new Rect(10, 215, 400, 12));
        dc.DrawRectangle(new LinearGradientBrush(Color.FromArgb(0, 255, 0, 0), Color.FromArgb(255, 255, 0, 0), 0), null, new Rect(10, 200, 190, 45));
        dc.DrawRectangle(new LinearGradientBrush(Three(), new Point(0, 0), new Point(1, 0)) { Opacity = 0.5 }, null, new Rect(220, 200, 190, 45));
        dc.DrawRectangle(new LinearGradientBrush(Colors.Orange, Colors.Purple, 0) { RelativeTransform = new RotateTransform(45, 0.5, 0.5) }, null, new Rect(10, 250, 190, 40));
        dc.DrawText(Line("transparent gradient text", "Calibri", 22, new LinearGradientBrush(Colors.Navy, Color.FromArgb(40, 0, 0, 128), 0), bold: true), new Point(220, 255));
    });

    public static PrintPage Effects() => new(420, 300, dc =>
    {
        dc.DrawRectangle(Brushes.Khaki, null, new Rect(0, 0, 420, 60));
        dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(128, 255, 0, 0)), null, new Rect(20, 20, 80, 80));
        dc.DrawRectangle(new SolidColorBrush(Colors.Blue) { Opacity = 0.4 }, new Pen(new SolidColorBrush(Color.FromArgb(160, 0, 0, 0)), 8), new Rect(60, 50, 80, 80));
        dc.PushOpacity(0.5); // overlapping shapes faded together
        dc.DrawEllipse(Brushes.Green, null, new Point(200, 70), 40, 40);
        dc.DrawEllipse(Brushes.Green, null, new Point(240, 70), 40, 40);
        dc.DrawText(Line("faded text", "Calibri", 24), new Point(180, 100));
        dc.Pop();
        dc.PushClip(new EllipseGeometry(new Point(360, 70), 45, 55));
        for (var i = 0; i < 12; i++) dc.DrawRectangle(i % 2 == 0 ? Brushes.DarkSlateGray : Brushes.Silver, null, new Rect(300, 10 + i * 12, 120, 12));
        dc.Pop();
        dc.PushTransform(new RotateTransform(-20, 90, 200));
        dc.DrawRectangle(Brushes.Beige, new Pen(Brushes.Sienna, 2), new Rect(30, 170, 130, 50));
        dc.DrawText(Line("Rotated: łąka", "Calibri", 20), new Point(40, 182));
        dc.Pop();
        dc.PushTransform(new MatrixTransform(1.4, 0, -0.4, 1, 260, 140));
        dc.DrawText(Line("Skewed and stretched", "Arial", 14), new Point(0, 0));
        dc.Pop();
        dc.PushOpacityMask(new LinearGradientBrush(Colors.Black, Colors.Transparent, 0));
        dc.DrawRectangle(Brushes.Indigo, null, new Rect(190, 180, 200, 60));
        dc.DrawText(Line("Masked words", "Calibri", 26, Brushes.White, bold: true), new Point(196, 195));
        dc.Pop();
        dc.PushTransform(new ScaleTransform(2, 2));
        dc.PushOpacity(0.7);
        dc.PushClip(new RectangleGeometry(new Rect(5, 125, 200, 20)));
        dc.DrawText(Line("nested: scale, opacity, clip", "Times New Roman", 14, Brushes.Maroon), new Point(8, 126));
        dc.Pop();
        dc.Pop();
        dc.Pop();
    });

    /// <summary>A picture with color steps and, when asked, a transparent corner.</summary>
    public static BitmapSource Picture(int width, int height, bool alpha)
    {
        var data = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++)
        {
            var i = 4 * (y * width + x);
            data[i] = (byte)(x * 255 / width);
            data[i + 1] = (byte)(y * 255 / height);
            data[i + 2] = (byte)((x / 8 + y / 8) % 2 == 0 ? 220 : 60);
            data[i + 3] = alpha ? (byte)Math.Min(255, (x + y) * 510 / (width + height)) : (byte)255;
        }
        var bitmap = BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, data, width * 4);
        bitmap.Freeze();
        return bitmap;
    }

    public static (BitmapSource Picture, byte[] File) Jpeg(int width, int height)
    {
        var encoder = new JpegBitmapEncoder { QualityLevel = 90 };
        encoder.Frames.Add(BitmapFrame.Create(Picture(width, height, false)));
        var stream = new MemoryStream();
        encoder.Save(stream);
        var bytes = stream.ToArray();
        var picture = BitmapFrame.Create(new MemoryStream(bytes), BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
        picture.Freeze();
        return (picture, bytes);
    }

    public static PrintPage Pictures(BitmapSource jpeg) => new(420, 300, dc =>
    {
        dc.DrawRectangle(Brushes.DarkSeaGreen, null, new Rect(0, 0, 420, 150));
        dc.DrawImage(Picture(120, 80, true), new Rect(10, 10, 180, 120));
        dc.DrawImage(jpeg, new Rect(200, 10, 100, 66));
        dc.DrawImage(jpeg, new Rect(310, 10, 100, 66));
        dc.DrawImage(new DrawingImage(new GeometryDrawing(Brushes.Firebrick, new Pen(Brushes.White, 2), new EllipseGeometry(new Point(50, 50), 40, 30))), new Rect(210, 80, 90, 60));
        var tile = Picture(32, 32, false);
        dc.DrawRectangle(new ImageBrush(tile) { TileMode = TileMode.Tile, Viewport = new Rect(10, 160, 30, 30), ViewportUnits = BrushMappingMode.Absolute }, null, new Rect(10, 160, 120, 90));
        dc.DrawRectangle(new ImageBrush(tile) { TileMode = TileMode.FlipXY, Viewport = new Rect(0, 0, 0.34, 0.5) }, null, new Rect(140, 160, 120, 90));
        dc.DrawEllipse(new ImageBrush(tile) { Stretch = Stretch.UniformToFill }, new Pen(Brushes.Black, 1), new Point(345, 205), 65, 45);
        var hatch = new DrawingBrush(new GeometryDrawing(null, new Pen(Brushes.Black, 1), Geometry.Parse("M 0,8 L 8,0")))
        {
            TileMode = TileMode.Tile, Viewport = new Rect(0, 0, 8, 8), ViewportUnits = BrushMappingMode.Absolute, Viewbox = new Rect(0, 0, 8, 8), ViewboxUnits = BrushMappingMode.Absolute,
        };
        dc.DrawRectangle(hatch, new Pen(Brushes.Black, 1), new Rect(10, 260, 390, 30));
    });
}
