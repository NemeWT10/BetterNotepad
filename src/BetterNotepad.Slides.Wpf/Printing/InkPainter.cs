using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Slides.Wpf.Printing;

using Drawing = System.Windows.Media.Drawing;

/// <summary>
/// Draws a slide in the colors of the print: as it is, in grays, or in black and white; and on white paper when its background is left
/// out. The slide's drawing is gone through with everything in it, so shapes stay lines and areas and text stays text. Writing and lines
/// that would be lost without the background behind them become dark; those on a shape or picture of their own stay as they are.
/// </summary>
internal sealed class InkPainter
{
    /// <summary>What a drawing is a part of, for black and white: areas are white there, but heads of arrows are not areas, charts stay gray, and pictures are no shadows.</summary>
    private enum Role { Any, Lines, WithPicture, Chart }

    /// <summary>Clips around a drawing, from the inside out.</summary>
    private sealed record Within(Geometry Area, Matrix FromPage, Within? Outer);

    /// <summary>Something painted that writing can stand on.</summary>
    private readonly record struct Ground(Geometry? Area, ImageDrawing? Image, Matrix FromPage, Rect Bounds, Within? Clip);

    private static readonly ConditionalWeakTable<BitmapSource, BitmapSource> Grays = [];

    private readonly PrintInk _ink;
    private readonly bool _lost;
    private readonly List<Ground> _grounds = [];
    private readonly Dictionary<Color, SolidColorBrush> _brushes = [];

    /// <param name="lost">A dark background was behind all this and is not printed.</param>
    private InkPainter(PrintInk ink, bool lost) => (_ink, _lost) = (ink, lost);

    /// <summary>The slide in its own measures, with its upper left corner at (0, 0).</summary>
    public static void Draw(DrawingContext dc, ISlideScene scene, PrintInk ink, bool white, bool dark, Action<object> hold)
    {
        white |= ink == PrintInk.BlackAndWhite;
        if (scene is not SlideScene s || ink == PrintInk.Color && !white)
        {
            var whole = Record(scene.Draw);
            hold(whole);
            dc.DrawDrawing(whole);
            return;
        }
        var painter = new InkPainter(ink, white && dark);
        var backdrop = (BackdropPiece)s.Backdrop;
        var left = white ? PrintSource.CoveringOf(s) : [];
        dc.PushClip(new RectangleGeometry(new Rect(0, 0, s.Width, s.Height)).Frozen());
        if (!white) Put(Record(backdrop.DrawPaint), Role.Any);
        foreach (var p in backdrop.Shapes.Concat(s.Shapes.Cast<Piece>()))
            if (!left.Contains(p)) Put(Record(d => SlideScene.Draw(d, [p])), RoleOf(p));
        dc.Pop();

        void Put(DrawingGroup drawing, Role role)
        {
            var made = painter.Group(drawing, Matrix.Identity, role, null);
            hold(made);
            dc.DrawDrawing(made);
        }
    }

    /// <summary>Text of a page that may have been written for a dark one.</summary>
    public static DrawingGroup OnWhite(Action<DrawingContext> draw, PrintInk ink) => new InkPainter(ink == PrintInk.Color ? PrintInk.Color : PrintInk.Gray, true).Group(Record(draw), Matrix.Identity, Role.Any, null);

    private static DrawingGroup Record(Action<DrawingContext> draw)
    {
        var group = new DrawingGroup();
        using (var dc = group.Open()) draw(dc);
        return group;
    }

    private static Role RoleOf(Piece piece) => piece switch
    {
        GroupPiece g when g.Members.All(static m => RoleOf(m) == Role.Lines) => Role.Lines,
        FramePiece { Shape: ChartShape } => Role.Chart,
        _ when piece.Pictures.Any() => Role.WithPicture,
        SolidPiece { Shape: ConnectorShape } => Role.Lines,
        SolidPiece { Shape: AutoShape } when piece.Key.Look.LookOf(piece.Shape, piece.Key.Group?.Fill).Fill is NoFill => Role.Lines,
        _ => Role.Any,
    };

    // ───────────── going through ─────────────

    private DrawingGroup Group(DrawingGroup group, Matrix toPage, Role role, Within? clip)
    {
        var made = new DrawingGroup { Transform = group.Transform, Opacity = group.Opacity, OpacityMask = group.OpacityMask, ClipGeometry = group.ClipGeometry, GuidelineSet = group.GuidelineSet };
        if (RenderOptions.GetBitmapScalingMode(group) is var mode and not BitmapScalingMode.Unspecified) RenderOptions.SetBitmapScalingMode(made, mode);
        if (group.Transform is { } t) toPage = t.Value * toPage;
        if (group.ClipGeometry is { } area) clip = new Within(area, Back(toPage), clip);
        var children = group.Children;
        for (var i = 0; i < children.Count; i++)
        {
            Drawing? next = children[i] switch
            {
                DrawingGroup g => Group(g, toPage, role, clip),
                GlyphRunDrawing g => Letters(g, toPage, clip),
                GeometryDrawing g => Shape(g, toPage, role, clip, AreLetters(children, i)),
                ImageDrawing p => Picture(p, toPage, role, clip),
                var other => other,
            };
            if (next is not null) made.Children.Add(next);
        }
        return made;
    }

    private static Matrix Back(Matrix m)
    {
        if (!m.HasInverse) return Matrix.Identity;
        m.Invert();
        return m;
    }

    /// <summary>Letters painted as shapes: their text follows unseen.</summary>
    private static bool AreLetters(DrawingCollection all, int i)
    {
        for (var k = i + 1; k < all.Count && k < i + 6; k++)
            if (all[k] is GlyphRunDrawing g)
                return ReferenceEquals(g.ForegroundBrush, PrintScope.Unseen) && !g.Bounds.IsEmpty && !all[i].Bounds.IsEmpty && Rect.Inflate(g.Bounds, g.Bounds.Height * 0.3, g.Bounds.Height * 0.3).Contains(all[i].Bounds);
        return false;
    }

    private GlyphRunDrawing Letters(GlyphRunDrawing g, Matrix toPage, Within? clip)
    {
        if (ReferenceEquals(g.ForegroundBrush, PrintScope.Unseen) || g.ForegroundBrush is null) return g;
        if (_ink == PrintInk.BlackAndWhite) return new GlyphRunDrawing(Brushes.Black, g.GlyphRun);
        var brush = g.ForegroundBrush;
        if (_lost && Alone(brush, g.Bounds, toPage, 3)) brush = Painted(brush, static c => Light.Darkened(c));
        return new GlyphRunDrawing(Gray(brush), g.GlyphRun);
    }

    private Drawing? Shape(GeometryDrawing g, Matrix toPage, Role role, Within? clip, bool letters)
    {
        if (g.Geometry is null || g.Geometry.Bounds.IsEmpty) return g;
        var scale = Math.Sqrt(Math.Abs(toPage.Determinant));
        var bounds = g.Geometry.Bounds;
        var thin = Math.Min(bounds.Width, bounds.Height) * scale < 4;
        Brush? fill = g.Brush;
        var pen = g.Pen;
        if (_ink == PrintInk.BlackAndWhite && role != Role.Chart)
        {
            if (pen is not null) pen = With(pen, Black(pen.Brush));
            if (fill is not null && Shown(fill) > 0.02)
            {
                if (letters || thin || role == Role.Lines) fill = Black(fill);
                else
                {
                    // an area without a line would be gone: its edge stays
                    fill = Brushes.White;
                    pen ??= new Pen(Brushes.Black, 0.5 / Math.Max(scale, 0.01)).Frozen();
                }
            }
            return new GeometryDrawing(fill, pen, g.Geometry);
        }
        if (_lost)
        {
            if (fill is not null && Shown(fill) > 0.02 && Alone(fill, bounds, toPage, letters || thin ? 3 : 1.25))
            {
                if (letters || thin || role == Role.Lines) fill = Painted(fill, static c => Light.Darkened(c));
                else pen ??= new Pen(Solid(Color.FromRgb(0x8C, 0x8C, 0x8C)), 0.5 / Math.Max(scale, 0.01)).Frozen();
            }
            if (g.Brush is not null && Shown(g.Brush) > 0.4 && !letters) _grounds.Add(new Ground(g.Geometry, null, Back(toPage), Rect.Transform(bounds, toPage), clip));
            if (g.Pen is { Brush: { } line } && Alone(line, bounds, toPage, 1.6)) pen = With(g.Pen, Painted(line, static c => Light.Darkened(c, 3)));
        }
        if (_ink == PrintInk.Color) return new GeometryDrawing(fill, pen, g.Geometry);
        // areas of a chart stay light enough for the black numbers on them
        if (_ink == PrintInk.BlackAndWhite && fill is not null && !thin) return new GeometryDrawing(Painted(Gray(fill)!, static c => (byte)(128 + c.R / 2) is var v ? Color.FromArgb(c.A, v, v, v) : c), pen is null ? null : With(pen, Gray(pen.Brush)), g.Geometry);
        return new GeometryDrawing(Gray(fill), pen is null ? null : With(pen, Gray(pen.Brush)), g.Geometry);
    }

    private ImageDrawing? Picture(ImageDrawing p, Matrix toPage, Role role, Within? clip)
    {
        if (_ink == PrintInk.BlackAndWhite && role is (Role.Any or Role.Lines) && p.ImageSource is BitmapSource soft && IsShadow(soft)) return null;
        if (_lost) _grounds.Add(new Ground(null, p, Back(toPage), Rect.Transform(p.Rect, toPage), clip));
        return _ink == PrintInk.Color || p.ImageSource is not BitmapSource b ? p : new ImageDrawing(Gray(b), p.Rect);
    }

    /// <summary>Soft shadows and glows are made here, with nothing known about a file they come from.</summary>
    private static bool IsShadow(BitmapSource b) => b is not BitmapImage && b.Format == PixelFormats.Pbgra32 && PictureBytes.Get(b) is null;

    // ───────────── what stands on what ─────────────

    /// <summary>Is this too light for white paper, and is there nothing else behind it?</summary>
    private bool Alone(Brush brush, Rect bounds, Matrix toPage, double contrast)
    {
        if (bounds.IsEmpty || ColorOf(brush) is not { } c || Light.Contrast(Light.Of(c), 1) >= contrast) return false;
        var at = toPage.Transform(new Point(bounds.X + bounds.Width / 2, bounds.Y + bounds.Height / 2));
        for (var i = _grounds.Count - 1; i >= 0; i--)
        {
            var g = _grounds[i];
            if (!g.Bounds.Contains(at)) continue;
            var inside = g.FromPage.Transform(at);
            if (g.Area is not null ? !g.Area.FillContains(inside) : !Covers(g.Image!, inside)) continue;
            var seen = true;
            for (var w = g.Clip; w is not null && seen; w = w.Outer) seen = w.Area.FillContains(w.FromPage.Transform(at));
            if (seen) return false;
        }
        return true;
    }

    private static bool Covers(ImageDrawing image, Point at)
    {
        if (!image.Rect.Contains(at)) return false;
        if (image.ImageSource is not BitmapSource b || b.Format.BitsPerPixel != 32 || b.Format == PixelFormats.Bgr32) return true;
        int x = Math.Clamp((int)((at.X - image.Rect.X) / image.Rect.Width * b.PixelWidth), 0, b.PixelWidth - 1), y = Math.Clamp((int)((at.Y - image.Rect.Y) / image.Rect.Height * b.PixelHeight), 0, b.PixelHeight - 1);
        var pixel = new byte[4];
        b.CopyPixels(new Int32Rect(x, y, 1, 1), pixel, 4, 0);
        return pixel[3] > 110;
    }

    // ───────────── colors ─────────────

    private SolidColorBrush Solid(Color c) => _brushes.TryGetValue(c, out var b) ? b : _brushes[c] = new SolidColorBrush(c).Frozen();

    /// <summary>One color for all of a brush; null when it is a picture.</summary>
    private static Color? ColorOf(Brush brush)
    {
        switch (brush)
        {
            case SolidColorBrush s: return s.Color;
            case GradientBrush { GradientStops: { Count: > 0 } stops }: return Mean([.. stops.Select(static s => s.Color)]);
            case DrawingBrush { Drawing: DrawingGroup g }: return Mean([.. g.Children.OfType<GeometryDrawing>().Select(static d => d.Brush).OfType<SolidColorBrush>().Select(static b => b.Color)]);
            default: return null;
        }

        static Color? Mean(List<Color> all) => all.Count == 0 ? null : Color.FromArgb((byte)all.Average(static c => c.A), (byte)all.Average(static c => c.R), (byte)all.Average(static c => c.G), (byte)all.Average(static c => c.B));
    }

    /// <summary>How much of what lies below it a brush hides, 0 … 1.</summary>
    private static double Shown(Brush brush) => brush.Opacity * (ColorOf(brush) is { } c ? c.A / 255.0 : 1);

    private SolidColorBrush Black(Brush? brush) => brush is null ? Brushes.Black : Solid(Color.FromArgb((byte)Math.Round(255 * Math.Clamp(Shown(brush) * 1.5, 0, 1)), 0, 0, 0));

    private static Pen With(Pen pen, Brush? brush)
    {
        var p = pen.Clone();
        p.Brush = brush;
        return p.Frozen();
    }

    private Brush? Gray(Brush? brush) => _ink == PrintInk.Color || brush is null ? brush : Painted(brush, static c => Light.Gray(c) is var g ? Color.FromArgb(c.A, g, g, g) : c);

    /// <summary>The brush with every color changed.</summary>
    private Brush Painted(Brush brush, Func<Color, Color> change)
    {
        switch (brush)
        {
            case SolidColorBrush s when s.Opacity >= 1: return Solid(change(s.Color));
            case SolidColorBrush s:
                var plain = s.Clone();
                plain.Color = change(s.Color);
                return plain.Frozen();
            case GradientBrush g:
                var fading = g.Clone();
                foreach (var stop in fading.GradientStops) stop.Color = change(stop.Color);
                return fading.Frozen();
            case ImageBrush { ImageSource: BitmapSource b } i when _ink != PrintInk.Color:
                var picture = i.Clone();
                picture.ImageSource = Gray(b);
                return picture.Frozen();
            case DrawingBrush { Drawing: { } inside } d:
                var pattern = d.Clone();
                pattern.Drawing = Painted(inside, change);
                return pattern.Frozen();
            default: return brush;
        }
    }

    private Drawing Painted(Drawing drawing, Func<Color, Color> change)
    {
        switch (drawing)
        {
            case GeometryDrawing g: return new GeometryDrawing(g.Brush is null ? null : Painted(g.Brush, change), g.Pen is null ? null : With(g.Pen, Painted(g.Pen.Brush, change)), g.Geometry);
            case ImageDrawing { ImageSource: BitmapSource b } i when _ink != PrintInk.Color: return new ImageDrawing(Gray(b), i.Rect);
            case DrawingGroup g:
                var made = new DrawingGroup { Transform = g.Transform, Opacity = g.Opacity, OpacityMask = g.OpacityMask, ClipGeometry = g.ClipGeometry };
                foreach (var c in g.Children) made.Children.Add(Painted(c, change));
                return made;
            default: return drawing;
        }
    }

    /// <summary>The picture in grays, with its transparency; made once per picture.</summary>
    private static BitmapSource Gray(BitmapSource picture) => Grays.GetValue(picture, static p =>
    {
        BitmapSource gray;
        var file = PictureBytes.Get(p);
        var photo = file is [0xFF, 0xD8, ..];
        if (photo || p.Format == PixelFormats.Bgr32 || p.Format == PixelFormats.Bgr24 || p.Format == PixelFormats.Gray8) gray = new FormatConvertedBitmap(p, PixelFormats.Gray8, null, 0);
        else
        {
            var source = p.Format == PixelFormats.Bgra32 ? p : new FormatConvertedBitmap(p, PixelFormats.Bgra32, null, 0);
            int w = source.PixelWidth, h = source.PixelHeight;
            var d = new byte[w * h * 4];
            source.CopyPixels(d, w * 4, 0);
            for (var i = 0; i < d.Length; i += 4) d[i] = d[i + 1] = d[i + 2] = (byte)((114 * d[i] + 587 * d[i + 1] + 299 * d[i + 2] + 500) / 1000);
            gray = BitmapSource.Create(w, h, p.DpiX, p.DpiY, PixelFormats.Bgra32, null, d, w * 4);
        }
        gray = gray.IsFrozen ? gray : gray.Frozen();
        if (photo)
            PictureBytes.Set(gray, () =>
            {
                // photos stay as small in a PDF as they were
                var encoder = new JpegBitmapEncoder { QualityLevel = 88 };
                encoder.Frames.Add(BitmapFrame.Create(gray));
                var packed = new System.IO.MemoryStream();
                encoder.Save(packed);
                return packed.ToArray();
            });
        return gray;
    });
}
