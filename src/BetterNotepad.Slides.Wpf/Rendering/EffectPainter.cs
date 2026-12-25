using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// Shadows, glow, soft edges and the mirror image of one piece. What is soft is a small picture made once for a sharpness (it says little
/// that a finer one would show); what is sharp is drawn as lines and areas.
/// </summary>
internal sealed class EffectPainter(Piece piece, EffectLook look, ReliefLook? relief = null)
{
    /// <summary>The deviation of the softening as a part of the blur radius the file names.</summary>
    private const double Softness = 0.33;

    private sealed record Layer(BitmapSource Image, Rect Place, Matrix ToPiece);

    private sealed record Layers(double Sharpness, bool Complete, Layer? Shadow, Layer? Glow, Layer? Inner, Layer? Soft, Layer? Relief);

    private readonly Lock _lock = new();
    private Layers? _layers;

    public EffectLook Look => look;

    /// <summary>The space a direction counts in: the page's axes, or the piece's own, mirrored and turned like itself. Both have the piece's middle in common.</summary>
    private Matrix Upright(bool turnsWithShape)
    {
        if (turnsWithShape) return Matrix.Identity;
        var s = piece.Key.Standing;
        var m = Matrix.Identity;
        double x = piece.Width / 2, y = piece.Height / 2;
        m.ScaleAt(s.FlipH ? -1 : 1, s.FlipV ? -1 : 1, x, y);
        if (s.Angle != 0) m.RotateAt(s.Angle, x, y);
        return m;
    }

    private static Matrix Back(Matrix m)
    {
        m.Invert();
        return m;
    }

    /// <summary>Moves, scales and slants from the corner the effect is tied to.</summary>
    private static Matrix Cast(Rect box, string align, double sx, double sy, double kx, double ky, double distance, double direction)
    {
        double x = align.EndsWith('l') ? box.Left : align.EndsWith('r') && align != "ctr" ? box.Right : box.X + box.Width / 2, y = align.StartsWith('t') ? box.Top : align.StartsWith('b') ? box.Bottom : box.Y + box.Height / 2;
        double a = direction * Math.PI / 180, rad = Math.PI / 180;
        var m = new Matrix(1, 0, 0, 1, -x, -y);
        m.Append(new Matrix(sx, Math.Tan(ky * rad), Math.Tan(kx * rad), sy, 0, 0));
        m.Translate(x + distance * Math.Cos(a), y + distance * Math.Sin(a));
        return m;
    }

    private static bool IsHard(DropShadow s) => s.Blur < 0.3;

    /// <summary>How far effects reach beyond what is painted, in the piece's measures (generous).</summary>
    public Rect Extent(Rect painted)
    {
        var all = painted;
        if (look.Outer is { } s)
        {
            var to = Upright(s.TurnsWithShape);
            var r = Rect.Transform(Rect.Transform(painted, to), Cast(piece.BoxIn(to), s.Align, s.ScaleX, s.ScaleY, s.SkewX, s.SkewY, s.Distance, s.Direction));
            r.Inflate(s.Blur, s.Blur);
            all.Union(Rect.Transform(r, Back(to)));
        }
        if (look.Glow is var (_, radius)) all.Union(Rect.Inflate(painted, radius, radius));
        if (look.Mirror is { } m)
        {
            var to = Upright(m.TurnsWithShape);
            all.Union(Rect.Transform(Rect.Transform(Rect.Transform(painted, to), Cast(piece.BoxIn(to), m.Align, m.ScaleX, m.ScaleY, m.SkewX, m.SkewY, m.Distance, m.Direction)), Back(to)));
        }
        return all;
    }

    public void Prepare()
    {
        if (look.Outer is { } s && !IsHard(s) || look.Glow is not null || look.Inner is not null || look.SoftEdge > 0 || HasEdge) _ = Now();
    }

    private Layers Now()
    {
        // a finer picture only when the old one would show its pixels
        var want = piece.HostSharpness;
        lock (_lock)
        {
            if (_layers is { } l && l.Complete && want <= l.Sharpness * 1.5) return l;
            return _layers = Make(want);
        }
    }

    private Layers Make(double sharpness)
    {
        var complete = true;
        Layer? shadow = null, glow = null, inner = null, soft = null, edge = null;
        if (look.Outer is { } s && !IsHard(s))
        {
            var to = Upright(s.TurnsWithShape);
            var box = piece.BoxIn(to);
            var cast = Cast(box, s.Align, s.ScaleX, s.ScaleY, s.SkewX, s.SkewY, s.Distance, s.Direction);
            var area = Rect.Transform(box, cast);
            var reach = s.Blur * 1.1;
            area.Inflate(reach, reach);
            var map = AlphaMap.Of(area, Fine(s.Blur * Softness, sharpness));
            complete &= piece.Cover(map, to * cast);
            piece.CoverWords(map, to * cast);
            shadow = new Layer(map.Blurred(s.Blur * Softness).ToImage(s.Color), map.Area, Back(to));
        }
        if (look.Glow is var (color, radius))
        {
            var area = Rect.Inflate(piece.PaintedBox, radius * 1.15, radius * 1.15);
            var map = AlphaMap.Of(area, Fine(radius * 0.165, sharpness));
            complete &= piece.Cover(map, Matrix.Identity);
            glow = new Layer(Spread(map, radius).ToImage(color), map.Area, Matrix.Identity);
        }
        if (look.Inner is { } i)
        {
            var to = Upright(i.TurnsWithShape);
            var box = Rect.Transform(piece.FaceBox, to);
            // the shadow is thrown by what lies around the shape; it is seen on the side the direction names
            var reach = i.Blur + Math.Abs(i.Distance) + 1;
            var map = AlphaMap.Of(Rect.Inflate(box, reach, reach), Fine(i.Blur * Softness, sharpness));
            var a = i.Direction * Math.PI / 180;
            complete &= piece.CoverFace(map, to * new Matrix(1, 0, 0, 1, -i.Distance * Math.Cos(a), -i.Distance * Math.Sin(a)));
            inner = new Layer(map.Select(static v => 1 - v).Blurred(i.Blur * Softness).ToImage(i.Color), map.Area, Back(to));
        }
        if (look.SoftEdge > 0)
        {
            var map = AlphaMap.Of(Rect.Inflate(piece.FaceBox, 1, 1), Fine(look.SoftEdge * 0.25, sharpness));
            complete &= piece.CoverFace(map, Matrix.Identity);
            soft = new Layer(Shrunk(map, look.SoftEdge).ToImage(Rgba.Black), map.Area, Matrix.Identity);
        }
        if (HasEdge)
        {
            // the edge is only a few points wide: it wants every pixel
            var map = AlphaMap.Of(Rect.Inflate(piece.FaceBox, 1, 1), Math.Max(sharpness, 1));
            complete &= piece.CoverFace(map, Matrix.Identity);
            edge = new Layer(relief!.Shade(map, piece.ToPage, new Rect(piece.Key.Size)), map.Area, Matrix.Identity);
        }
        return new Layers(sharpness, complete, shadow, glow, inner, soft, edge);

        // four pixels for a deviation are more than the eye can tell
        static double Fine(double deviation, double sharpness) => Math.Clamp(4 / Math.Max(deviation, 0.01), 0.5, Math.Max(sharpness, 0.5));
    }

    /// <summary>A glow: full at the edge, gone at its radius.</summary>
    private static AlphaMap Spread(AlphaMap map, double radius)
    {
        var d = map.Distances();
        var grown = map.Select(static v => v);
        for (var i = 0; i < d.Length; i++) grown.Values[i] = Math.Clamp((float)(0.5 - (d[i] - radius * 0.485) * map.Scale), 0, 1);
        return grown.Blurred(radius * 0.165);
    }

    /// <summary>Soft edges: nothing at the edge, half a little before the radius inside.</summary>
    private static AlphaMap Shrunk(AlphaMap map, double radius)
    {
        var d = map.Distances();
        var less = map.Select(static v => v);
        for (var i = 0; i < d.Length; i++) less.Values[i] = Math.Clamp((float)(0.5 - (d[i] + radius * 0.88) * map.Scale), 0, 1);
        return less.Blurred(radius * Softness);
    }

    // ───────────── drawing ─────────────

    /// <summary>Shadow and glow, under the shape.</summary>
    public void DrawBehind(DrawingContext dc)
    {
        if (look.Outer is { } s && IsHard(s))
        {
            var to = Upright(s.TurnsWithShape);
            var m = to * Cast(piece.BoxIn(to), s.Align, s.ScaleX, s.ScaleY, s.SkewX, s.SkewY, s.Distance, s.Direction) * Back(to);
            if (s.Color.A < 255) dc.PushOpacity(s.Color.A / 255.0);
            dc.PushTransform(new MatrixTransform(m).Frozen());
            piece.DrawFlat(dc, Paint.Solid(new Rgba(s.Color.Value | 0xFF000000)));
            dc.Pop();
            if (s.Color.A < 255) dc.Pop();
        }
        if (look.Outer is null && look.Glow is null) return;
        var l = look.Glow is null && IsHard(look.Outer!) ? null : Now();
        Put(dc, l?.Shadow);
        Put(dc, l?.Glow);
    }

    /// <summary>The shadow that falls into the shape; the caller has set the clip to it.</summary>
    public void DrawInner(DrawingContext dc)
    {
        if (look.Inner is not null) Put(dc, Now().Inner);
    }

    private bool HasEdge => relief is { Width: > 0.1, Height: > 0.1 };

    /// <summary>Light and shade of a beveled edge, over everything but the text.</summary>
    public void DrawRelief(DrawingContext dc)
    {
        if (HasEdge) Put(dc, Now().Relief);
    }

    /// <summary>What the piece paints is seen through this; null = without soft edges.</summary>
    public Brush? SoftMask => look.SoftEdge > 0 && Now().Soft is { } s ? new ImageBrush(s.Image) { ViewportUnits = BrushMappingMode.Absolute, Viewport = s.Place, Stretch = Stretch.Fill }.Frozen() : null;

    private static void Put(DrawingContext dc, Layer? layer)
    {
        if (layer is null) return;
        if (!layer.ToPiece.IsIdentity) dc.PushTransform(new MatrixTransform(layer.ToPiece).Frozen());
        dc.DrawImage(layer.Image, layer.Place);
        if (!layer.ToPiece.IsIdentity) dc.Pop();
    }

    /// <summary>The mirror image below the shape.</summary>
    /// <param name="content">Paints the shape as it is, in its own measures.</param>
    public void DrawMirror(DrawingContext dc, Action<DrawingContext> content)
    {
        if (look.Mirror is not { } m || m is { StartOpacity: <= 0, EndOpacity: <= 0 }) return;
        var to = Upright(m.TurnsWithShape);
        var box = piece.BoxIn(to);
        var cast = Cast(box, m.Align, m.ScaleX, m.ScaleY, m.SkewX, m.SkewY, m.Distance, m.Direction);
        var place = Rect.Transform(box, cast);
        if (place.Height <= 0.1 || place.Width <= 0.1) return;
        // the fading runs over the mirror image, away from the shape
        double a = m.FadeDirection * Math.PI / 180, dx = Math.Cos(a), dy = Math.Sin(a), half = (Math.Abs(place.Width * dx) + Math.Abs(place.Height * dy)) / 2;
        var middle = new Point(place.X + place.Width / 2, place.Y + place.Height / 2);
        var fade = new LinearGradientBrush { MappingMode = BrushMappingMode.Absolute, StartPoint = middle - new Vector(dx, dy) * half, EndPoint = middle + new Vector(dx, dy) * half };
        fade.GradientStops.Add(new GradientStop(Shade(m.StartOpacity), Math.Clamp(m.StartAt, 0, 1)));
        fade.GradientStops.Add(new GradientStop(Shade(m.EndOpacity), Math.Clamp(Math.Max(m.EndAt, m.StartAt + 0.001), 0, 1)));
        dc.PushTransform(new MatrixTransform(Back(to)).Frozen());
        dc.PushClip(new RectangleGeometry(place).Frozen());
        dc.PushOpacityMask(fade.Frozen());
        dc.PushTransform(new MatrixTransform(to * cast).Frozen());
        content(dc);
        dc.Pop();
        dc.Pop();
        dc.Pop();
        dc.Pop();

        static Color Shade(double opacity) => Color.FromArgb((byte)Math.Round(255 * Math.Clamp(opacity, 0, 1)), 0, 0, 0);
    }
}
