using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>
/// Paints letters that are more than one color: gradients, patterns and pictures in them, a line around them, outer and inner shadow,
/// glow, reflection, and the edges of a bevel. Soft edges are a few translucent layers: sharp at every zoom, also on paper.
/// </summary>
internal sealed class LetterEffects(DrawingContext dc, TextRequest request)
{
    /// <summary>The letters can be drawn as plain glyphs.</summary>
    public static bool AreNone(RunLook look, TextRequest request) => !look.Outline.Visible && look.Shadow is null && BevelOf(request) is null && (look.Effects is null || !look.Effects.Children.Any(static c => c.Name is "a:glow" or "a:reflection" or "a:innerShdw"));

    private static XElem? BevelOf(TextRequest request) => request.Look.Has3D ? request.Body.Properties?.Child("a:sp3d")?.Child("a:bevelT") : null;

    /// <param name="letters">Their outlines.</param>
    /// <param name="look">Fill, line and effects.</param>
    /// <param name="box">What a gradient stretches over: the run on its line.</param>
    /// <param name="baseline">Of the letters.</param>
    public void Draw(Geometry letters, RunLook look, Rect box, double baseline)
    {
        if (letters.IsEmpty()) return;
        if (letters.CanFreeze) letters.Freeze();
        var painted = request.PaintBox ?? box;
        var fill = Paint.Brush(look.Fill is GradientFill g ? Rendering.Gradients.AsShown(g) : look.Fill, painted, PathShade.Normal, Picture);
        var pen = Paint.Pen(look.Outline, painted, Picture);
        if (look.Effects?.Child("a:glow") is { } glow && ColorIn(glow) is { } shine) Glow(letters, shine, Units.EmuToPt(glow.Double("rad") ?? 0));
        if (look.Shadow is { } shadow) Paint.DrawShadow(dc, letters, shadow, new Rect(box.X * (1 - shadow.ScaleX), box.Y * (1 - shadow.ScaleY), box.Width, box.Height), 0);
        if (look.Effects?.Child("a:reflection") is { } mirror) Reflection(letters, fill, pen, mirror, baseline - box.Top);
        dc.DrawGeometry(fill, pen, letters);
        if (look.Effects?.Child("a:innerShdw") is { } inner && ColorIn(inner) is { } dark)
            Inside(letters, dark, Units.EmuToPt(inner.Double("blurRad") ?? 0), Units.EmuToPt(inner.Double("dist") ?? 0), (inner.Double("dir") ?? 0) / 60000);
        if (BevelOf(request) is { } bevel)
        {
            // the light comes from above on the left
            var width = Math.Min(Units.EmuToPt(bevel.Double("w") ?? 76200), box.Height / 12) / 2;
            Inside(letters, Rgba.From(120, 255, 255, 255), width, width, 225);
            Inside(letters, Rgba.From(120, 0, 0, 0), width, width, 45);
            dc.PushClip(letters);
            dc.DrawGeometry(null, new Pen(Paint.Solid(Rgba.From(110, 0, 0, 0)), Math.Max(0.6, width * 0.6)).Frozen(), letters);
            dc.Pop();
        }
    }

    /// <summary>A light around the letters; what is seen of it reaches about half as far as the file says.</summary>
    private void Glow(Geometry letters, Rgba color, double radius)
    {
        const int layers = 6;
        double reach = radius * 0.55, done = 0, target = color.A / 255.0;
        if (reach <= 0) return;
        for (var i = 0; i < layers; i++)
        {
            // full strength is reached on the way in
            var goal = target * Math.Min(1, (i + 1) / (layers * 0.65));
            var alpha = (goal - done) / (1 - done);
            done = goal;
            var edge = letters.GetWidenedPathGeometry(new Pen(Brushes.Black, 2 * reach * (layers - i) / layers) { LineJoin = PenLineJoin.Round }, 0.1, ToleranceType.Absolute);
            dc.DrawGeometry(Paint.Solid(Rgba.From((byte)Math.Round(255 * alpha), color.R, color.G, color.B)), null, Geometry.Combine(letters, edge, GeometryCombineMode.Union, null, 0.1, ToleranceType.Absolute).Frozen());
        }
    }

    /// <summary>The letters once more, upside down under their lower edge and fading out.</summary>
    /// <param name="tall">The height of the text above its baseline: how far a reflection of the whole would reach.</param>
    private void Reflection(Geometry letters, Brush? fill, Pen? pen, XElem mirror, double tall)
    {
        var bounds = letters.GetRenderBounds(pen);
        double from = (mirror.Double("stA") ?? 100000) / 100000, to = (mirror.Double("endA") ?? 0) / 100000, end = (mirror.Double("endPos") ?? 100000) / 100000, scale = Math.Abs((mirror.Double("sy") ?? 100000) / 100000);
        double top = bounds.Bottom + Units.EmuToPt(mirror.Double("dist") ?? 0), height = Math.Max(bounds.Height, tall) * scale;
        if (from <= 0 || height <= 0) return;
        var fade = new LinearGradientBrush { MappingMode = BrushMappingMode.Absolute, StartPoint = new Point(0, top), EndPoint = new Point(0, top + height * Math.Max(end, 0.01)) };
        fade.GradientStops.Add(new GradientStop(Color.FromArgb((byte)(255 * Math.Clamp(from, 0, 1)), 0, 0, 0), 0));
        fade.GradientStops.Add(new GradientStop(Color.FromArgb((byte)(255 * Math.Clamp(to, 0, 1)), 0, 0, 0), 1));
        dc.PushClip(new RectangleGeometry(new Rect(bounds.X, top, bounds.Width, height * end)).Frozen());
        dc.PushOpacityMask(fade.Frozen());
        dc.PushTransform(new MatrixTransform(1, 0, 0, -scale, 0, top + bounds.Bottom * scale).Frozen());
        dc.DrawGeometry(fill, pen, letters);
        dc.Pop();
        dc.Pop();
        dc.Pop();
    }

    /// <summary>A shadow that falls into the letters from their edge.</summary>
    /// <param name="direction">On which side of the letters it lies, in degrees clockwise from the right.</param>
    private void Inside(Geometry letters, Rgba color, double blur, double distance, double direction)
    {
        var a = direction * Math.PI / 180;
        var moved = letters.Clone();
        var by = new Matrix(1, 0, 0, 1, -Math.Cos(a) * distance * 0.6, -Math.Sin(a) * distance * 0.6);
        moved.Transform = new MatrixTransform(moved.Transform.Value * by);
        var around = letters.Bounds;
        around.Inflate(distance + blur + 1, distance + blur + 1);
        var outside = Geometry.Combine(new RectangleGeometry(around), moved, GeometryCombineMode.Exclude, null, 0.05, ToleranceType.Absolute).Frozen();
        moved.Freeze();
        dc.PushClip(letters);
        var soft = blur > 0.3;
        dc.DrawGeometry(Paint.Solid(color with { Value = color.Value & 0xFFFFFF | (uint)(color.A * (soft ? 0.5 : 1)) << 24 }), null, outside);
        if (soft)
        {
            var faint = Paint.Solid(color with { Value = color.Value & 0xFFFFFF | (uint)(color.A * 0.16) << 24 });
            for (var i = 1; i <= 3; i++) dc.DrawGeometry(null, new Pen(faint, blur * i / 3) { LineJoin = PenLineJoin.Round }.Frozen(), moved);
        }
        dc.Pop();
    }

    private Rgba? ColorIn(XElem e) => request.Styles.ColorIn(e);

    private Brush? Picture(PictureFill fill, Rect box)
    {
        if (BulletPictures.Load(request.Package, request.Part, fill.Element.Child("a:blip")?["r:embed"], box.Width * 2) is not { } image) return null;
        return new ImageBrush(image) { Stretch = Stretch.Fill, Viewport = box, ViewportUnits = BrushMappingMode.Absolute }.Frozen();
    }
}
