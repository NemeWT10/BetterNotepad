using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>One of the ribbon's own little drawings as the picture of a choice.</summary>
internal sealed record ArtLook(string Art, double Room = 0) : ChoiceLook
{
    public override double RowWidth => Room;

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale) => Glances.Draw(dc, Art, box, skin, scale);
}

/// <summary>A slide, layout or master as the view draws it, shrunk to the cell: the best picture for "slides.new.layout" and "slides.theme".</summary>
/// <param name="Slide">The whole page in points; frozen content, so it costs only its painting.</param>
public sealed record SlideLook(IPiece Slide) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        if (Slide.Width <= 0 || Slide.Height <= 0) return;
        var page = SlidePaint.Page(box, Slide.Width / Slide.Height, scale);
        dc.PushClip(new RectangleGeometry(page));
        dc.PushTransform(new MatrixTransform(page.Width / Slide.Width, 0, 0, page.Height / Slide.Height, page.X, page.Y));
        Slide.Draw(dc);
        dc.Pop();
        dc.Pop();
        SlidePaint.Edge(dc, page, skin);
    }
}

public enum LayoutBoxKind : byte { Title, Text, Content, Picture, Table, Chart, Media, Footer }

/// <summary>A placeholder of a layout; <see cref="Box"/> in shares of the page (0…1).</summary>
public readonly record struct LayoutBox(LayoutBoxKind Kind, Rect Box);

/// <summary>A layout drawn from its placeholders alone: for when there is no picture of it (yet).</summary>
/// <param name="Ratio">Width of the page divided by its height.</param>
public sealed record LayoutLook(double Ratio, IReadOnlyList<LayoutBox> Boxes) : ChoiceLook
{
    /// <summary>The page's color; the lines are dark or light to match.</summary>
    public Rgba Ground { get; init; } = Rgba.White;

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var page = SlidePaint.Page(box, Ratio, scale);
        dc.DrawRectangle(Skin.Solid(Rgb(Ground)), null, page);
        var ink = Skin.Solid(Ground.Luma > 0.5 ? Color.FromRgb(0x59, 0x59, 0x5E) : Color.FromRgb(0xE6, 0xE6, 0xEA));
        var pale = Skin.Solid(TextLook.Mix(Rgb(Ground), ink.Color, 0.45));
        var frame = new Pen(pale, 1 / scale.Dpi) { DashStyle = new DashStyle([3, 2], 0) };
        frame.Freeze();
        foreach (var (kind, share) in Boxes)
        {
            double l = scale.Snap(page.X + share.X * page.Width), t = scale.Snap(page.Y + share.Y * page.Height), r = scale.Snap(page.X + share.Right * page.Width), b = scale.Snap(page.Y + share.Bottom * page.Height);
            if (r - l < 3 || b - t < 2) continue;
            var half = 0.5 / scale.Dpi;
            if (kind != LayoutBoxKind.Footer) dc.DrawRectangle(null, frame, new Rect(l + half, t + half, r - l - 2 * half, b - t - 2 * half));
            double w = r - l - 6, mid = scale.Snap((t + b) / 2);
            switch (kind)
            {
                case LayoutBoxKind.Title: dc.DrawRectangle(ink, null, new Rect(l + 3, mid - 1, Math.Max(2, w * 0.7), 2)); break;
                case LayoutBoxKind.Footer: dc.DrawRectangle(pale, null, new Rect(l, mid, r - l, 1)); break;
                case LayoutBoxKind.Text or LayoutBoxKind.Content:
                    var lines = Math.Clamp((int)((b - t - 4) / 5), 1, 4);
                    for (var i = 0; i < lines; i++)
                    {
                        var y = scale.Snap(t + 4 + i * 5);
                        var dot = kind == LayoutBoxKind.Content ? 4 : 0;
                        if (dot > 0) dc.DrawRectangle(ink, null, new Rect(l + 3, y, 1.5, 1.5));
                        dc.DrawRectangle(pale, null, new Rect(l + 3 + dot, y, Math.Max(2, (w - dot) * (i % 2 == 0 ? 0.9 : 0.65)), 1));
                    }
                    break;
                default:
                    var size = Math.Min(16, Math.Min(r - l, b - t) - 2);
                    if (size >= 8) Icons.IconArt.Draw(dc, kind switch { LayoutBoxKind.Picture => "picture", LayoutBoxKind.Table => "table", LayoutBoxKind.Chart => "chart", _ => "video" }, new Point(scale.Snap((l + r - size) / 2), scale.Snap((t + b - size) / 2)), size, skin, scale.Dpi, ink);
                    break;
            }
        }
        SlidePaint.Edge(dc, page, skin);
    }
}

/// <summary>A theme as PowerPoint shows it: its background, "Aa" in its heading font, its six accents.</summary>
/// <param name="Background">Made with <see cref="ShapeLook"/> from the theme's background fill, or a plain color.</param>
/// <param name="Ink">Color of the titles.</param>
public sealed record SlideThemeLook(Fill Background, Rgba Ink, string HeadingFont, IReadOnlyList<Rgba> Accents, double Ratio = 16.0 / 9) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var page = SlidePaint.Page(box, Ratio, scale);
        dc.DrawRectangle(Paint.Brush(Background, page) ?? Brushes.White, null, page);
        var t = Txt.Make("Aa", new Typeface(new FontFamily(HeadingFont + ", Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal), Math.Max(10, page.Height * 0.46), Skin.Solid(Rgb(Ink)), scale);
        Txt.Line(dc, t, page.X + page.Width * 0.09, page.Y + page.Height * 0.4, scale);
        var n = Accents.Count;
        double step = Math.Floor(page.Width * 0.82 / Math.Max(1, n)), h = Math.Max(3, scale.Snap(page.Height * 0.12)), x = scale.Snap(page.X + page.Width * 0.09), y = scale.Snap(page.Bottom - h - page.Height * 0.12);
        for (var i = 0; i < n; i++) dc.DrawRectangle(Skin.Solid(Rgb(Accents[i])), null, new Rect(x + i * step, y, step - 1, h));
        SlidePaint.Edge(dc, page, skin);
    }
}

/// <summary>A background or any fill, as a small page.</summary>
public sealed record FillLook(Fill Fill, double Ratio = 16.0 / 9) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var page = Ratio > 0 ? SlidePaint.Page(box, Ratio, scale) : box;
        dc.DrawRectangle(Paint.Brush(Fill, page) ?? Brushes.White, null, page);
        SlidePaint.Edge(dc, page, skin);
    }
}

/// <summary>A ready look for shapes, worn by a small box with letters.</summary>
public sealed record ShapeStyleLook(ShapeLook Look) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        if (box.Width < 24 || box.Height < 22) return; // no room for a frame and what is in it
        // a piece of the white slide around it: a white shape with a colored line would vanish on a dark ribbon
        var paper = new Rect(scale.Snap(box.X), scale.Snap(box.Y), scale.Snap(box.Width), scale.Snap(box.Height));
        dc.DrawRoundedRectangle(Brushes.White, null, paper, 3, 3);
        paper.Inflate(-4.5, -5);
        if (paper.Height > 30) paper.Inflate(0, (30 - paper.Height) / 2);
        var shape = new RectangleGeometry(paper, 3.5, 3.5);
        shape.Freeze();
        if (Look.Shadow is { } s) SlidePaint.Shadow(dc, shape, s with { Blur = Math.Min(s.Blur, 4), Distance = Math.Min(s.Distance, 2) }, paper);
        dc.DrawGeometry(Paint.Brush(Look.Fill, paper), Paint.Pen(Look.Line, paper), shape);
        var t = Txt.Make("Abc", Txt.Small, Skin.Solid(Rgb(Look.TextColor ?? Rgba.Black)), scale);
        Txt.Line(dc, t, paper.X + (paper.Width - t.Width) / 2, paper.Y + paper.Height / 2, scale);
    }
}

/// <summary>A letter in one of the WordArt looks.</summary>
public sealed record WordArtLook(Fill Fill, LineLook Line, ShadowLook? Shadow) : ChoiceLook
{
    /// <summary>Under letters that would not be seen on white.</summary>
    private static readonly Brush Slate = Skin.Solid(System.Windows.Media.Color.FromRgb(0x7A, 0x80, 0x8C));

    private static bool IsPale(Fill fill) => fill switch
    {
        SolidFill { Color: var c } => c.Luma > 0.85 || c.A < 40,
        GradientFill g => g.Stops.All(static s => s.Color.Luma > 0.85),
        _ => true,
    };

    private static readonly Typeface Face = new(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var paper = new Rect(scale.Snap(box.X), scale.Snap(box.Y), scale.Snap(box.Width), scale.Snap(box.Height));
        dc.DrawRoundedRectangle(IsPale(Fill) && IsPale(Line.Fill) ? Slate : Brushes.White, null, paper, 3, 3);
        var t = Txt.Make("A", Face, Math.Min(30, box.Height * 0.8), Brushes.Black, scale);
        var g = t.BuildGeometry(new Point(box.X + (box.Width - t.Width) / 2, box.Y + (box.Height - t.Height) / 2));
        g.Freeze();
        // the values are made for large letters: here all of it is smaller
        if (Shadow is { } s) SlidePaint.Shadow(dc, g, s with { Blur = Math.Min(s.Blur, 2.5), Distance = Math.Min(s.Distance, 1.8) }, box);
        var pen = Paint.Pen(Line with { Width = Math.Min(Line.Width * 1.2, 1.6), Compound = null }, g.Bounds);
        dc.DrawGeometry(Paint.Brush(Fill, g.Bounds), pen, g);
    }
}

/// <summary>A small picture in one of the frames of the picture styles.</summary>
public sealed record PictureStyleLook(PictureFrame Frame) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        if (box.Width < 24 || box.Height < 22) return; // no room for a frame and what is in it
        dc.DrawRoundedRectangle(Brushes.White, null, box, 3, 3);
        var room = SlidePaint.Page(new Rect(box.X + 7, box.Y + (Frame.Reflection ? 4 : 6), box.Width - 14, box.Height - (Frame.Reflection ? 16 : 12)), 1.45, scale);
        var outline = (PresetShapes.Get(Frame.Preset) ?? PresetShapes.Get("rect")!).Compute(room.Width, room.Height).Paths[0].ToGeometry().Clone();
        outline.Transform = new TranslateTransform(room.X, room.Y);
        outline.Freeze();
        if (Frame.Shadow) SlidePaint.Shadow(dc, outline, new ShadowLook(new Rgba(0x73000000), 4, 2, 45), room);
        if (Frame.SoftEdge > 0)
        {
            // paper laid over the edge in thinning rings
            dc.PushClip(outline);
            SlidePaint.Sample(dc, room);
            dc.Pop();
            for (var i = 0; i < 4; i++)
            {
                var pen = new Pen(Skin.Solid(Color.FromArgb((byte)(0x60 + i * 0x10), 255, 255, 255)), 9 - i * 2.2);
                pen.Freeze();
                dc.DrawGeometry(null, pen, outline);
            }
            return;
        }
        dc.PushClip(outline);
        SlidePaint.Sample(dc, room);
        dc.Pop();
        if (Frame.LineWidth > 0)
        {
            var pen = new Pen(Skin.Solid(Rgb(Frame.Line)), Math.Clamp(Frame.LineWidth * 0.45, 1, 3.2)) { LineJoin = PenLineJoin.Miter };
            pen.Freeze();
            dc.DrawGeometry(null, pen, outline);
        }
        if (!Frame.Reflection) return;
        dc.PushOpacityMask(SlidePaint.Fading);
        dc.PushClip(new RectangleGeometry(new Rect(room.X, room.Bottom + 1, room.Width, 10)));
        dc.PushTransform(new MatrixTransform(1, 0, 0, -1, 0, 2 * room.Bottom + 1));
        dc.PushClip(outline);
        SlidePaint.Sample(dc, room);
        dc.Pop();
        dc.Pop();
        dc.Pop();
        dc.Pop();
    }
}

/// <summary>A set of theme colors as chips at the start of a row.</summary>
public sealed record ColorSetLook(ColorSet Set) : ChoiceLook
{
    public override double RowWidth => 104;

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        string[] shown = [Set.Dark2, Set.Light2, Set.Accent1, Set.Accent2, Set.Accent3, Set.Accent4, Set.Accent5, Set.Accent6];
        var w = Math.Floor(box.Width / shown.Length);
        double y = scale.Snap(box.Y + (box.Height - 13) / 2);
        for (var i = 0; i < shown.Length; i++) dc.DrawRectangle(Skin.Solid(Rgb(Rgba.Parse(shown[i]) ?? Rgba.Black)), null, new Rect(box.X + i * w, y, w, 13));
        dc.DrawRectangle(null, skin.Pen(skin.PanelBorder, 1), new Rect(box.X - 0.5, y - 0.5, w * shown.Length + 1, 14));
    }
}

/// <summary>"Aa" in the heading font and the body font of a set.</summary>
public sealed record FontSetLook(FontSet Set) : ChoiceLook
{
    public override double RowWidth => 52;

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        Txt.Line(dc, Letters(Set.Heading, 17), box.X, box.Y + box.Height / 2, scale);
        Txt.Line(dc, Letters(Set.Body, 12), box.X + 29, box.Y + box.Height / 2 + 1, scale);

        FormattedText Letters(string font, double size) => Txt.Make("Aa", new Typeface(new FontFamily(font + ", Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal), size, skin.Text, scale, maxWidth: 28);
    }
}

/// <summary>What the looks of slides have in common.</summary>
internal static class SlidePaint
{
    /// <summary>Hides what is painted from the top to the bottom.</summary>
    public static readonly Brush Fading = Fade();

    /// <summary>The largest page of a shape in the middle of a box, on whole pixels.</summary>
    public static Rect Page(Rect box, double ratio, TextScale scale)
    {
        double w = Math.Min(box.Width, box.Height * ratio), h = w / ratio;
        w = Math.Max(2, scale.Snap(w));
        h = Math.Max(2, scale.Snap(h));
        return new Rect(scale.Snap(box.X + (box.Width - w) / 2), scale.Snap(box.Y + (box.Height - h) / 2), w, h);
    }

    /// <summary>The shadow of a shape that stands somewhere in the picture; the drawing code of slides expects shapes at their own corner.</summary>
    public static void Shadow(DrawingContext dc, Geometry shape, ShadowLook s, Rect box) => Paint.DrawShadow(dc, shape, s, new Rect(box.X * (1 - s.ScaleX), box.Y * (1 - s.ScaleY), box.Width, box.Height), 0);

    /// <summary>A hairline around a page, so that it ends also where its color is the ground's.</summary>
    public static void Edge(DrawingContext dc, Rect page, Skin skin) => dc.DrawRectangle(null, skin.Pen(skin.BorderStrong, 1), new Rect(page.X - 0.5, page.Y - 0.5, page.Width + 1, page.Height + 1));

    /// <summary>A small landscape that stands for the user's picture; <paramref name="tone"/> changes its colors.</summary>
    public static void Sample(DrawingContext dc, Rect r, Func<Color, Color>? tone = null)
    {
        Brush B(uint c) => Skin.Solid(tone is null ? Of(c) : tone(Of(c)));
        dc.PushClip(new RectangleGeometry(r));
        dc.DrawRectangle(B(0x8EC5F0), null, r);
        dc.DrawEllipse(B(0xFFE08A), null, new Point(r.X + r.Width * 0.76, r.Y + r.Height * 0.27), r.Height * 0.13, r.Height * 0.13);
        Hill(0x5E8F8B, (0, 0.62), (0.3, 0.28), (0.62, 0.7), (1, 0.44));
        Hill(0x3F7A4C, (0, 0.86), (0.34, 0.6), (0.68, 0.84), (1, 0.68));
        dc.Pop();

        void Hill(uint color, params (double X, double Y)[] tops)
        {
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(new Point(r.X, r.Bottom), true, true);
                foreach (var (x, y) in tops) c.LineTo(new Point(r.X + x * r.Width, r.Y + y * r.Height), false, true);
                c.LineTo(new Point(r.Right, r.Bottom), false, false);
            }
            g.Freeze();
            dc.DrawGeometry(B(color), null, g);
        }

        static Color Of(uint c) => Color.FromRgb((byte)(c >> 16), (byte)(c >> 8), (byte)c);
    }

    private static LinearGradientBrush Fade()
    {
        var b = new LinearGradientBrush(Color.FromArgb(0x80, 0, 0, 0), Color.FromArgb(0, 0, 0, 0), 90);
        b.Freeze();
        return b;
    }
}

/// <summary>A single color of the theme.</summary>
internal sealed record SwatchLook(Rgba Color) : ChoiceLook
{
    public override double RowWidth => 20;

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var chip = new Rect(scale.Snap(box.X), scale.Snap(box.Y + (box.Height - 16) / 2), 16, 16);
        dc.DrawRoundedRectangle(Skin.Solid(Rgb(Color)), null, chip, 3, 3);
        dc.DrawRoundedRectangle(null, skin.Pen(skin.PanelBorder, 1), new Rect(chip.X + 0.5, chip.Y + 0.5, 15, 15), 2.5, 2.5);
    }
}

/// <summary>A box that glows in a color of the theme.</summary>
internal sealed record GlowLook(Rgba Color, double Points) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        box.Inflate(5, 4);
        dc.DrawRoundedRectangle(Brushes.White, null, box, 4, 4);
        double w = 14, h = 11, reach = 2 + Points / 3;
        var shape = new Rect(scale.Snap(box.X + (box.Width - w) / 2), scale.Snap(box.Y + (box.Height - h) / 2), w, h);
        var geometry = new RectangleGeometry(shape, 2, 2);
        geometry.Freeze();
        SlidePaint.Shadow(dc, geometry, new ShadowLook(Rgba.From(0xD0, Color.R, Color.G, Color.B), reach * 1.6, 0, 0, 1 + reach / w * 0.7, 1 + reach / h * 0.7), shape);
        dc.DrawGeometry(Skin.Solid(Rgb(Color)), new Pen(Brushes.White, 0.8), geometry);
    }
}

/// <summary>The sample picture in one color, gray, or pale.</summary>
internal sealed record RecolorLook(string Kind, Rgba? Color) : ChoiceLook
{
    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        static double Luma(Color c) => (0.299 * c.R + 0.587 * c.G + 0.114 * c.B) / 255;
        var tint = Color is { } t ? Rgb(t) : Colors.Black;
        var page = SlidePaint.Page(box, 1.45, scale);
        SlidePaint.Sample(dc, page, Kind switch
        {
            "grayscale" => static c => Gray(Luma(c)),
            "washout" => static c => TextLook.Mix(c, Colors.White, 0.65),
            "blackwhite" => static c => Luma(c) < 0.5 ? Colors.Black : Colors.White,
            "none" => null,
            _ => c => TextLook.Mix(tint, Colors.White, Math.Clamp(Luma(c) * 1.1 - 0.15, 0, 1)),
        });
        SlidePaint.Edge(dc, page, skin);

        static Color Gray(double v) => System.Windows.Media.Color.FromRgb((byte)(v * 255), (byte)(v * 255), (byte)(v * 255));
    }
}
