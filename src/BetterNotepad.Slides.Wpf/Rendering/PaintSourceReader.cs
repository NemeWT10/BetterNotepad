using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>Turns fills into brushes: pictures from their parts, and fills that stretch over more than the shape (the group, the page) put into its measures.</summary>
internal sealed class PaintSourceReader(SceneHost host, Theme theme)
{
    /// <summary>A brush for a piece.</summary>
    /// <param name="shape">The outline that is filled: some colors run along it.</param>
    public Brush? Brush(PaintSource source, Rect box, Piece piece, PathShade shade = PathShade.Normal, Geometry? shape = null)
    {
        var to = Matrix.Identity;
        if (source.Fill is PatternFill)
        {
            // patterns lie on the page like wallpaper: shapes side by side show one, and turning a shape does not turn it
            to = piece.ToPage;
            to.Invert();
            box = new Rect(0, 0, 1, 1);
        }
        else if (source.Space is var (area, toPage))
        {
            var back = piece.ToPage;
            back.Invert();
            (box, to, shape) = (area, toPage * back, null);
        }
        else if (!TurnsWithShape(source.Fill) && piece.Key.Standing is { Angle: var angle, FlipH: var h, FlipV: var v } && (angle != 0 || h || v))
        {
            // the box around the turned shape, with the page's axes
            var upright = Matrix.Identity;
            upright.ScaleAt(h ? -1 : 1, v ? -1 : 1, piece.Width / 2, piece.Height / 2);
            upright.RotateAt(angle, piece.Width / 2, piece.Height / 2);
            box = Rect.Transform(box, upright);
            upright.Invert();
            (to, shape) = (upright, null);
        }
        return Brush(source, box, to, shade, shape);
    }

    public Brush? Brush(PaintSource source, Rect box, Matrix to, PathShade shade = PathShade.Normal, Geometry? shape = null)
    {
        var fill = source.Fill;
        if (fill is GradientFill g)
        {
            if (g.Tile is { Width: > 0, Height: > 0 } t) box = new Rect(box.X + t.Left * box.Width, box.Y + t.Top * box.Height, box.Width * t.Width, box.Height * t.Height);
            fill = g = Gradients.AsShown(g);
            if (g.FollowsShape && shape is not null) return Moved(Gradients.Along(g, box, shape, shade), to);
            if (g.Kind == GradientKind.Circle) return Moved(Gradients.Round(g, box, shade), to);
        }
        var brush = Paint.Brush(fill, box, shade, (f, b) => Picture(f, source.Part, b));
        if (brush is null or SolidColorBrush) return brush;
        // colors running from a rectangle fill the box of whatever is painted unless told where they belong
        if (fill is GradientFill && brush is DrawingBrush d)
        {
            d = d.Clone();
            (d.Viewport, d.ViewportUnits) = (box, BrushMappingMode.Absolute);
            brush = d.Frozen();
        }
        return Moved(brush, to);
    }

    private static Brush Moved(Brush brush, Matrix to)
    {
        if (to.IsIdentity) return brush;
        var moved = brush.Clone();
        moved.Transform = new MatrixTransform(brush.Transform is { } own ? own.Value * to : to);
        return moved.Frozen();
    }

    /// <summary>The picture a fill shows.</summary>
    public (string Part, PictureEffects Effects)? PictureOf(PaintSource source) =>
        source.Fill is PictureFill { Element: var e } && e.Child("a:blip") is { } blip && PicturePaint.PartOf(blip, host.Package, source.Part).Part is { } part ? (part, PictureEffects.Read(blip, theme)) : null;

    private Brush? Picture(PictureFill fill, string part, Rect box) =>
        PictureOf(new PaintSource(fill, part)) is var (image, effects) ? PicturePaint.Brush(fill.Element, box, (w, h) => host.Picture(image, effects, w, h, out _), () => host.PointsOf(image, effects), host.PixelGrid) : null;

    private static bool TurnsWithShape(Fill fill) => fill switch { GradientFill g => g.TurnsWithShape, PictureFill p => p.Element.Bool("rotWithShape") ?? true, _ => true };
}
